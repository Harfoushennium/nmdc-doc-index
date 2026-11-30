"""Conservative, preservation-first OOXML managed-table update.

Only supported table layouts are edited. Existing cells stay at their original
addresses; no sheet, style, formula, or unrelated package part is reconstructed.
Append-only growth is supported for uncomplicated managed tables. Unsupported
structural changes return an explicit reason and leave the original unchanged.
"""
from __future__ import annotations

import copy
import hashlib
import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile

from xlsxwriter.utility import xl_col_to_name

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
M = "{" + MAIN + "}"
R = "{" + REL + "}"
P = "{" + PKG + "}"
XML = "http://www.w3.org/XML/1998/namespace"


class UnsupportedUpdate(ValueError):
    """The target must remain unchanged; a separate export is required."""


def _xml(z, name):
    return ET.fromstring(z.read(name))


def _emit(root, namespace=MAIN):
    ET.register_namespace("", namespace)
    ET.register_namespace("r", REL)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _assert_plain_xml(root):
    # Unknown extension attributes (especially mc:Ignorable prefix references)
    # cannot safely survive stdlib namespace reserialization.
    for node in root.iter():
        for name in (node.tag, *node.attrib):
            if name.startswith("{") and name.split("}")[0][1:] not in (MAIN, REL, PKG, XML):
                raise UnsupportedUpdate("Managed table contains unsupported XML extensions.")


def _related(part, target):
    if target.startswith("/"):
        result = target.lstrip("/")
    else:
        result = posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
    if not result.startswith("xl/") or "/../" in result:
        raise UnsupportedUpdate("Invalid workbook package relationship.")
    return result


def _rels_name(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _rels(z, part):
    name = _rels_name(part)
    return _xml(z, name) if name in z.namelist() else ET.Element(P+"Relationships")


def _sheet_parts(z):
    rels = {r.get("Id"): r for r in _rels(z, "xl/workbook.xml")}
    parts = {}
    for sheet in _xml(z, "xl/workbook.xml").findall(".//"+M+"sheet"):
        rel = rels[sheet.get(R+"id")]
        if rel.get("Type", "").endswith("/worksheet"):
            parts[sheet.get("name")] = _related("xl/workbook.xml", rel.get("Target", ""))
    return parts


def _strings(z):
    return list(_xml(z, "xl/sharedStrings.xml").findall(M+"si")) if "xl/sharedStrings.xml" in z.namelist() else []


def _value(cell, strings):
    if cell is None:
        return ("", "")
    kind = cell.get("t", "n")
    v = cell.findtext(M+"v", "")
    if kind == "s":
        return ("text", "".join(t.text or "" for t in strings[int(v)].iter(M+"t")))
    if kind == "inlineStr":
        return ("text", "".join(t.text or "" for t in cell.iter(M+"t")))
    if not v:
        return ("", "")
    if kind == "str":
        return ("text", v)
    return (kind, v)


def _replace_value(target, source, strings):
    # Keep destination style, address and existing cell metadata. Never copy
    # a shared-string index from another package or write a formula.
    if target.find(M+"f") is not None:
        raise UnsupportedUpdate("An approved-data cell contains a user formula.")
    for child in list(target):
        if child.tag in (M+"v", M+"is", M+"f"):
            target.remove(child)
        else:
            raise UnsupportedUpdate("Managed cell has unsupported child elements.")
    target.attrib.pop("t", None)
    if source is None or _value(source, strings) == ("", ""):
        return
    kind = source.get("t", "n")
    if kind == "s":
        target.set("t", "inlineStr")
        inline = ET.SubElement(target, M+"is")
        inline.extend(copy.deepcopy(list(strings[int(source.findtext(M+"v"))])))
    elif kind == "inlineStr":
        target.set("t", "inlineStr")
        target.append(copy.deepcopy(source.find(M+"is")))
    else:
        if kind != "n":
            target.set("t", kind)
        v = source.find(M+"v")
        if v is not None:
            target.append(copy.deepcopy(v))


def _cells(row):
    return {re.match(r"^([A-Z]+)[0-9]+$", c.get("r", "")).group(1): c
            for c in row.findall(M+"c")}


def _row_dict(row, headers, strings):
    cells = _cells(row)
    return {h: _value(cells.get(xl_col_to_name(i)), strings)[1] for i,h in enumerate(headers)}


def _managed_table(z, sheet_part, sheet, expected):
    relations = _rels(z, sheet_part)
    by_id = {r.get("Id"): r for r in relations}
    tables = sheet.find(M+"tableParts")
    if tables is None or len(tables) != 1:
        raise UnsupportedUpdate("Managed worksheet must have exactly one native table.")
    rel = by_id.get(tables[0].get(R+"id"))
    if rel is None or not rel.get("Type", "").endswith("/table"):
        raise UnsupportedUpdate("Managed table relationship is missing.")
    part = _related(sheet_part, rel.get("Target", ""))
    table = _xml(z, part)
    _assert_plain_xml(table)
    if table.get("name", "").casefold() != expected.casefold():
        raise UnsupportedUpdate("Managed table name differs from the expected name.")
    match = re.fullmatch(r"A1:([A-Z]+)([0-9]+)", table.get("ref", ""))
    if not match or table.get("totalsRowCount", "0") != "0":
        raise UnsupportedUpdate("Managed table must start at A1 without a totals row.")
    headers = [x.get("name","") for x in table.find(M+"tableColumns")]
    if not headers or len(set(h.casefold() for h in headers)) != len(headers) or match.group(1)!=xl_col_to_name(len(headers)-1):
        raise UnsupportedUpdate("Invalid or duplicate table headers.")
    return part, table, headers, int(match.group(2)), relations


def _indexed(sheet, headers, key, strings, last):
    data = sheet.find(M+"sheetData")
    if data is None or key not in headers:
        raise UnsupportedUpdate("Missing managed table data or canonical key.")
    rows = {int(row.get("r")): row for row in data.findall(M+"row")}
    if 1 not in rows:
        raise UnsupportedUpdate("Missing managed header row.")
    values = _row_dict(rows[1], headers, strings)
    if any(values[h]!=h for h in headers):
        raise UnsupportedUpdate("Worksheet headers disagree with the native table.")
    indexed = {}
    for n in range(2,last+1):
        row = rows.get(n)
        if row is None:
            raise UnsupportedUpdate("Sparse managed table rows require separate export.")
        vals = _row_dict(row, headers, strings)
        identity = vals[key]
        if not identity or identity in indexed:
            raise UnsupportedUpdate("Blank or duplicate canonical identity in managed table.")
        indexed[identity] = (n,row,vals)
    return data, rows, indexed


def _links(sheet, relations):
    by_id = {r.get("Id"): r for r in relations}
    out = {}
    group = sheet.find(M+"hyperlinks")
    for link in list(group) if group is not None else []:
        rid = link.get(R+"id")
        relation = by_id.get(rid)
        if rid and relation is None:
            raise UnsupportedUpdate("Broken existing hyperlink relationship.")
        out[link.get("ref")] = (link, relation)
    return group, out


def _link_signature(item):
    if item is None:
        return None
    link, relation = item
    attrs = {k:v for k,v in link.attrib.items() if k not in ("ref",R+"id")}
    target = dict(relation.attrib) if relation is not None else {}
    target.pop("Id",None)
    return attrs,target


def _link_update(sheet, rels, group, existing, address, desired):
    old = existing.get(address)
    if _link_signature(old)==_link_signature(desired):
        return group
    if old is not None:
        group.remove(old[0])
    if desired is not None:
        if group is None:
            group=ET.Element(M+"hyperlinks")
            # SpreadsheetML requires hyperlinks after conditional formatting
            # and validations but before print/drawing/table elements.
            after={"printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst"}
            idx=next((i for i,n in enumerate(sheet) if n.tag.split("}")[-1] in after),len(sheet))
            sheet.insert(idx,group)
        link=copy.deepcopy(desired[0]);link.set("ref",address)
        if desired[1] is not None:
            ids={r.get("Id") for r in rels}
            i=1
            while "rIdNMDC"+str(i) in ids:i+=1
            rid="rIdNMDC"+str(i)
            relation=copy.deepcopy(desired[1]);relation.set("Id",rid);rels.append(relation)
            link.set(R+"id",rid)
        group.append(link)
    return group


def prepare_patch(target_bytes, generated_bytes, managed_sheets):
    """Return exact proposed package bytes and review evidence; no disk writes."""
    changes = {}
    summary = {}
    conflicts = []
    shared_removed = 0
    with zipfile.ZipFile(io.BytesIO(target_bytes)) as old, zipfile.ZipFile(io.BytesIO(generated_bytes)) as new:
        names=old.namelist()
        if len(set(names))!=len(names) or any(n.startswith(("_xmlsignatures/","xl/activeX/","xl/pivot","xl/slicers/","xl/slicerCaches/")) or "vbaProject" in n or n=="xl/calcChain.xml" for n in names):
            raise UnsupportedUpdate("Signed, macro, ActiveX, PivotTable, slicer or calculation-chain packages require separate verified handling.")
        if _xml(old,"xl/workbook.xml").find(M+"workbookPr") is not None and _xml(old,"xl/workbook.xml").find(M+"workbookPr").get("date1904","0") in ("1","true"):
            raise UnsupportedUpdate("1904-date-system workbook is not compatible.")
        calc=_xml(old,"xl/workbook.xml").find(M+"calcPr")
        if calc is not None and calc.get("calcMode","auto")!="auto":
            raise UnsupportedUpdate("Manual-calculation workbook requires separate handling.")
        old_parts,new_parts=_sheet_parts(old),_sheet_parts(new)
        old_sst,new_sst=_strings(old),_strings(new)
        for name,(table_name,key,_,_) in managed_sheets.items():
            if name not in old_parts or name not in new_parts:
                raise UnsupportedUpdate("All three managed native tables are required.")
            part,newpart=old_parts[name],new_parts[name]
            ws,nws=_xml(old,part),_xml(new,newpart)
            _assert_plain_xml(ws)
            if ws.find(M+"sheetProtection") is not None:
                raise UnsupportedUpdate("Protected managed sheet cannot be updated.")
            tablepart,table,headers,last,rels=_managed_table(old,part,ws,table_name)
            _,_,newheaders,newlast,nrels=_managed_table(new,newpart,nws,table_name)
            if not set(newheaders)<=set(headers):
                raise UnsupportedUpdate("New approved columns require a separate workbook/schema migration.")
            data,rows,existing=_indexed(ws,headers,key,old_sst,last)
            _,_,desired=_indexed(nws,newheaders,key,new_sst,newlast)
            removed=set(existing)-set(desired)
            if removed:
                raise UnsupportedUpdate("Removed canonical rows require a separate copy to avoid shifting formulas or losing notes.")
            added=[k for k in desired if k not in existing]
            if added:
                forbidden={"mergeCells","conditionalFormatting","dataValidations","drawing","legacyDrawing","oleObjects","controls","autoFilter"}
                if any(c.tag.split("}")[-1] in forbidden for c in ws) or any(c.tag in (M+"calculatedColumnFormula",M+"totalsRowFormula") for c in table.iter()) or any(c.find(M+"f") is not None for n,row in rows.items() if n>1 for c in row.findall(M+"c")):
                    raise UnsupportedUpdate("Appending rows to a managed sheet with formulas or range-dependent features is not yet verified.")
                if any(c.tag in (M+"sortState",M+"filterColumn") for c in table.iter()):
                    raise UnsupportedUpdate("Active table sort/filter criteria require a separate update strategy for appended rows.")
                allowed={xl_col_to_name(i) for i in range(len(headers))}
                if max(rows)!=last or any(set(_cells(row))-allowed for row in rows.values()):
                    raise UnsupportedUpdate("Content outside the managed table prevents safe append.")
            group,oldlinks=_links(ws,rels)
            _,newlinks=_links(nws,nrels)
            before_shared=sum(c.get("t")=="s" for c in ws.iter(M+"c"))
            header_pos={h:xl_col_to_name(i) for i,h in enumerate(headers)}
            new_pos={h:xl_col_to_name(i) for i,h in enumerate(newheaders)}
            changed=0
            next_row=last
            template=_cells(rows[last]) if last>1 else {}
            for identity,(newnum,newrow,newvalues) in desired.items():
                if identity in existing:
                    rownum,row,oldvalues=existing[identity]
                else:
                    next_row+=1;rownum=next_row
                    row=ET.SubElement(data,M+"row",{"r":str(rownum)})
                    oldvalues={}
                cellmap=_cells(row);newcells=_cells(newrow)
                for heading in newheaders:
                    col=header_pos[heading]
                    address=col+str(rownum)
                    src=newcells.get(new_pos[heading])
                    dst=cellmap.get(col)
                    if dst is not None and dst.find(M+"f") is not None:
                        raise UnsupportedUpdate("Managed approved field contains a user formula; preserve it in a separate copy.")
                    want_link=newlinks.get(new_pos[heading]+str(newnum))
                    old_link=oldlinks.get(address)
                    if _value(dst,old_sst)==_value(src,new_sst) and _link_signature(old_link)==_link_signature(want_link):
                        continue
                    if dst is None:
                        dst=ET.Element(M+"c",{"r":address})
                        style=template.get(col)
                        if style is not None and "s" in style.attrib:dst.set("s",style.get("s"))
                        row.append(dst);cellmap[col]=dst
                    if identity in existing:
                        if len(conflicts)<200:
                            conflicts.append({"sheet":name,"key":identity,"field":heading,"existing_value":_value(dst,old_sst)[1],"approved_value":_value(src,new_sst)[1]})
                        changed+=1
                    _replace_value(dst,src,new_sst)
                    group=_link_update(ws,rels,group,oldlinks,address,want_link)
                # Reinsert cells in increasing column order. Existing row attributes
                # (height, style, outline, hidden state) remain intact.
                cells=list(row.findall(M+"c"))
                for c in cells:row.remove(c)
                def column_index(c):
                    num=0
                    for letter in re.match(r"[A-Z]+",c.get("r")).group():num=num*26+ord(letter)-64
                    return num
                for i,c in enumerate(sorted(cells,key=column_index)):row.insert(i,c)
            if group is not None and not len(group):ws.remove(group)
            if next_row!=last:
                newref="A1:"+xl_col_to_name(len(headers)-1)+str(next_row)
                table.set("ref",newref)
                auto=table.find(M+"autoFilter")
                if auto is not None:auto.set("ref",newref)
                dim=ws.find(M+"dimension")
                if dim is not None:dim.set("ref",newref)
                changes[tablepart]=_emit(table)
            shared_removed+=before_shared-sum(c.get("t")=="s" for c in ws.iter(M+"c"))
            if changed or added:
                changes[part]=_emit(ws)
                # Only rewrite relationships when actual link relationships changed.
                original_rels=_rels(old,part)
                if ET.tostring(original_rels)!=ET.tostring(rels):
                    changes[_rels_name(part)]=_emit(rels,PKG)
            summary[name]={"existing":len(existing),"added":len(added),"removed":0,"changed_cells":changed,"preserved_user_columns":[h for h in headers if h not in newheaders]}
        if shared_removed and "xl/sharedStrings.xml" in names:
            # The optional count describes reference occurrences, not string
            # storage. Adjust it without reserializing rich-text shared strings.
            original=old.read("xl/sharedStrings.xml")
            root=_xml(old,"xl/sharedStrings.xml")
            if "count" in root.attrib:
                count=int(root.get("count"))-shared_removed
                if count<0:raise UnsupportedUpdate("Invalid shared-string reference count.")
                changes["xl/sharedStrings.xml"]=re.sub(rb'(<(?:[A-Za-z0-9_]+:)?sst\b[^>]*?\bcount=")[0-9]+(")',lambda m:m.group(1)+str(count).encode()+m.group(2),original,count=1)
        # Recalculate cached formulas on Excel open without changing formulas.
        if changes and calc is not None and calc.get("fullCalcOnLoad","0") not in ("1","true"):
            original=old.read("xl/workbook.xml")
            updated,n=re.subn(rb'(<(?:[A-Za-z0-9_]+:)?calcPr\b)([^>]*?)(/?>)',lambda m:m.group(1)+re.sub(rb'\sfullCalcOnLoad="[^"]*"',''.encode(),m.group(2))+b' fullCalcOnLoad="1"'+m.group(3),original,count=1)
            if n!=1:raise UnsupportedUpdate("Could not request Excel recalculation safely.")
            changes["xl/workbook.xml"]=updated
        out=io.BytesIO()
        with zipfile.ZipFile(out,"w") as result:
            for info in old.infolist():result.writestr(info,changes.pop(info.filename,old.read(info.filename)))
            for part,payload in changes.items():result.writestr(part,payload,compress_type=zipfile.ZIP_DEFLATED)
    payload=out.getvalue()
    with zipfile.ZipFile(io.BytesIO(payload)) as result:
        if result.testzip() is not None:raise OSError("Updated workbook ZIP integrity failed.")
    return payload,{"sheets":summary,"changes":conflicts,"changed_cells":sum(x["changed_cells"] for x in summary.values()),"sha256":hashlib.sha256(target_bytes).hexdigest()}
