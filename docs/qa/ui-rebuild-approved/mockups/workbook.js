'use strict';
// Small, uncompressed ZIP writer for the synthetic Office Open XML workbooks.
function zipEntries(entries){
  const encoder=new TextEncoder();
  const chunks=[], directory=[];
  let offset=0, directorySize=0;
  const crcTable=Uint32Array.from({length:256},(_,i)=>{
    for(let j=0;j<8;j++)i=(i>>>1)^((i&1)?0xedb88320:0);
    return i>>>0;
  });
  function block(size){
    const bytes=new Uint8Array(size), view=new DataView(bytes.buffer);
    return {bytes,u16:(pos,v)=>view.setUint16(pos,v,true),u32:(pos,v)=>view.setUint32(pos,v,true)};
  }
  for(const [path,source] of entries){
    const name=encoder.encode(path), data=encoder.encode(source);
    let crc=0xffffffff;
    for(const byte of data)crc=(crc>>>8)^crcTable[(crc^byte)&255];
    crc=(crc^0xffffffff)>>>0;
    const local=block(30);
    local.u32(0,0x04034b50);local.u16(4,20);local.u16(12,33);local.u32(14,crc);local.u32(18,data.length);local.u32(22,data.length);local.u16(26,name.length);
    const central=block(46);
    central.u32(0,0x02014b50);central.u16(4,20);central.u16(6,20);central.u16(14,33);central.u32(16,crc);central.u32(20,data.length);central.u32(24,data.length);central.u16(28,name.length);central.u32(42,offset);
    chunks.push(local.bytes,name,data);directory.push(central.bytes,name);
    offset+=30+name.length+data.length;
    directorySize+=46+name.length;
  }
  const end=block(22);
  end.u32(0,0x06054b50);end.u16(8,entries.length);end.u16(10,entries.length);end.u32(12,directorySize);end.u32(16,offset);
  const result=new Uint8Array(offset+directorySize+22);
  let cursor=0;
  for(const bytes of [...chunks,...directory,end.bytes]){result.set(bytes,cursor);cursor+=bytes.length;}
  return result;
}
const sheetNs='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const docNs='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageNs='http://schemas.openxmlformats.org/package/2006/relationships';
const declaration='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const xml=value=>String(value??'').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'})[c]);
function letters(i){
  let name='';
  for(let n=i+1;n>0;n=Math.floor((n-1)/26))name=String.fromCharCode(65+(n-1)%26)+name;
  return name;
}
const relationships=items=>declaration+'<Relationships xmlns="'+packageNs+'">'+items.map(([id,type,target])=>'<Relationship Id="'+id+'" Type="'+docNs+'/'+type+'" Target="'+target+'"/>').join('')+'</Relationships>';
function makeWorkbook(sheets){
  const entries=[], overrides=[['/xl/workbook.xml','spreadsheetml.sheet.main']];
  const sheetRefs=[];
  sheets.forEach(({name,head,rows},i)=>{
    const id=i+1, sheet='worksheets/sheet'+id+'.xml', tablePath='tables/table'+id+'.xml';
    const rId='rId'+id, last=letters(head.length-1);
    const range='A1:'+last+Math.max(1,rows.length+1);
    sheetRefs.push([rId,'worksheet',sheet]);
    overrides.push(['/xl/'+sheet,'spreadsheetml.worksheet'],['/xl/'+tablePath,'spreadsheetml.table']);
    const data=[head,...rows].map((values,ri)=>'<row r="'+(ri+1)+'">'+values.map((v,ci)=>{
      const addr=letters(ci)+(ri+1);
      return typeof v==='number'?'<c r="'+addr+'"><v>'+v+'</v></c>':'<c r="'+addr+'" t="inlineStr"><is><t xml:space="preserve">'+xml(v)+'</t></is></c>';
    }).join('')+'</row>').join('');
    entries.push(['xl/'+sheet,declaration+'<worksheet xmlns="'+sheetNs+'" xmlns:r="'+docNs+'"><dimension ref="'+range+'"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+head.map((h,j)=>{
      const width=Math.min(48,Math.max(14,String(h).length+3,...rows.map(r=>String(r[j]??'').length+2)));
      return '<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+width+'" customWidth="1"/>';
    }).join('')+'</cols><sheetData>'+data+'</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>']);
    entries.push(['xl/worksheets/_rels/sheet'+id+'.xml.rels',relationships([['rId1','table','../'+tablePath]])]);
    const tableName='NMDC_'+name.replace(/[^A-Z0-9]+/g,'_');
    entries.push(['xl/'+tablePath,declaration+'<table xmlns="'+sheetNs+'" id="'+id+'" name="'+tableName+'" displayName="'+tableName+'" ref="'+range+'" totalsRowShown="0"><autoFilter ref="'+range+'"/><tableColumns count="'+head.length+'">'+head.map((h,j)=>'<tableColumn id="'+(j+1)+'" name="'+xml(h)+'"/>').join('')+'</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>']);
  });
  entries.push(['_rels/.rels',relationships([['rId1','officeDocument','xl/workbook.xml']])]);
  entries.push(['xl/_rels/workbook.xml.rels',relationships(sheetRefs)]);
  entries.push(['xl/workbook.xml',declaration+'<workbook xmlns="'+sheetNs+'" xmlns:r="'+docNs+'"><bookViews><workbookView/></bookViews><sheets>'+sheets.map((s,i)=>'<sheet name="'+xml(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>']);
  entries.push(['[Content_Types].xml',declaration+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+overrides.map(([part,type])=>'<Override PartName="'+part+'" ContentType="application/vnd.openxmlformats-officedocument.'+type+'+xml"/>').join('')+'</Types>']);
  return zipEntries(entries);
}
