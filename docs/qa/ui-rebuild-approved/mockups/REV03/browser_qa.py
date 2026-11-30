import json, pathlib, zipfile, traceback
from playwright.sync_api import sync_playwright
from openpyxl import Workbook, load_workbook
from io import BytesIO
root=pathlib.Path(__file__).parent
out=root/"qa";out.mkdir(exist_ok=True)
results=[]
def check(name,fn):
    try:
        fn()
        results.append({"test":name,"status":"PASS"})
    except Exception as ex:
        results.append({"test":name,"status":"FAIL","details":str(ex)})
        print(name,traceback.format_exc())
def req(x,msg="assertion failed"):
    assert x,msg
with sync_playwright() as p:
    browser=p.chromium.launch(headless=True,args=["--no-sandbox"])
    ctx=browser.new_context(viewport={"width":1440,"height":1000},accept_downloads=True)
    page=ctx.new_page()
    errors=[]
    page.on("pageerror",lambda e:errors.append(str(e)))
    page.goto((root/"NMDC_Interactive_Mockup_REV03.html").resolve().as_uri())
    page.wait_for_function("!!window.NMDC_REV03_QA")
    def act(a,v=None):
        sel=f'[data-act="{a}"]'+(f'[data-val="{v}"]' if v is not None else '')
        page.locator(sel).first.click()
    def nav(name):
        act("nav",name)
    def s(js):
        return page.evaluate(js)
    def heading(name):
        req(page.locator("h1").first.inner_text().startswith(name),page.locator("h1").first.inner_text())
    def snap(name):
        page.screenshot(path=str(out/(name+".png")),full_page=True)
    check("A01 initial light mode",lambda:req(s("document.documentElement.dataset.theme")=="light"))
    def dark():
        page.locator("#appearance-toggle").click()
        req(s("document.documentElement.dataset.theme")=="dark")
        for name in ["Dashboard","Files","Classification","Review","Results","History","Settings"]:
            nav(name);req(s("document.documentElement.dataset.theme")=="dark")
            snap("dark-"+name.lower())
        act("settings-group","General")
        req(page.locator('[name="rev-appearance"]').input_value()=="Dark")
        page.reload();page.wait_for_function("!!window.NMDC_REV03_QA")
        req(s("document.documentElement.dataset.theme")=="dark")
        page.locator("#appearance-toggle").click()
    check("A01 dark mode across seven workspaces and reload",dark)
    def dashboard():
        nav("Dashboard");heading("Dashboard");snap("light-dashboard")
        act("discover");heading("Files")
        req(page.locator('[data-grid="files"]').count()>1)
    check("D01 Dashboard to Files discovery",dashboard)
    def grid():
        nav("Files");rows=page.locator('[data-grid="files"]')
        req(rows.count()>=4)
        before=s("NMDC_REV03_QA.getState().files.map(f=>f.on)")
        rows.nth(0).click();rows.nth(2).click(modifiers=["Shift"])
        req(s("NMDC_REV03_QA.getState().focus.files.size")==3)
        req(s("NMDC_REV03_QA.getState().files.map(f=>f.on)")==before)
        rows.nth(1).click(modifiers=["Control"]);req(s("NMDC_REV03_QA.getState().focus.files.size")==2)
        rows.nth(1).focus();page.keyboard.press("Control+a")
        req(s("NMDC_REV03_QA.getState().focus.files.size")==rows.count())
        rows.nth(0).focus();page.keyboard.press("Escape");req(s("NMDC_REV03_QA.getState().focus.files.size")==0)
        rows.nth(0).click();page.keyboard.press("Shift+ArrowDown");req(s("NMDC_REV03_QA.getState().focus.files.size")==2)
        page.keyboard.press("Space");req(s("NMDC_REV03_QA.getState().files.map(f=>f.on)")!=before)
        act("undo","files");req(s("NMDC_REV03_QA.getState().files.map(f=>f.on)")==before)
        rows.nth(0).click();page.keyboard.press("Delete");req(s("NMDC_REV03_QA.getState().files[0].excluded") is True)
        act("undo","files");req(s("NMDC_REV03_QA.getState().files[0].excluded") is not True)
        rows.nth(0).click(button="right");req(page.locator(".rev-menu").is_visible());page.keyboard.press("Escape")
        req(page.get_by_text("File size",exact=True).is_visible())
        snap("light-files")
    check("F01/F02/F04/F05 Files selection, shortcuts, undo, context and details",grid)
    def cols():
        nav("Files");page.locator('[data-filter-box="files"] summary').click()
        box=page.locator('[name="rev-column-filter"][data-column="name"]')
        box.fill("Methods");box.press("Tab")
        req(page.locator('[data-grid="files"]').count()>0)
        req(all("Methods" in x for x in page.locator('[data-grid="files"] td:nth-child(2)').all_inner_texts()))
        act("rev-clear-filter","files")
        h=page.locator('[data-rev-grid="files"] th[data-column="name"]')
        old=h.bounding_box()["width"];b=h.locator(".col-resize").bounding_box()
        page.mouse.move(b["x"]+3,b["y"]+5);page.mouse.down();page.mouse.move(b["x"]+73,b["y"]+5,steps=8);page.mouse.up()
        req(h.bounding_box()["width"]>old,"Resize did not increase width")
        h.drag_to(page.locator('[data-rev-grid="files"] th[data-column="status"]'))
        order=page.locator('[data-rev-grid="files"] th[data-column]').evaluate_all("xs=>xs.map(x=>x.dataset.column)")
        req(order.index("name")>0,"Column reorder failed")
        act("rev-reset-columns","files")
    check("F03 Column filter, resize and reorder",cols)
    def processing():
        nav("Files");act("process");page.wait_for_function("NMDC_REV03_QA.getState().processed",timeout=10000)
        act("next","Classification");heading("Classification")
        snap("light-classification")
    check("F05 Process selected files and next action",processing)
    def classes():
        nav("Classification");req(page.get_by_role("tab",name="Explore").count()==1)
        for name in ["Customize","Completeness","Excel Preview","Explore"]:
            page.get_by_role("tab",name=name,exact=True).click()
        act("class-tab","Distribution")
        req(page.locator(".rev-chart button").count()>0)
        page.locator(".rev-chart button").first.click()
        req(page.get_by_text("Clear group filter",exact=True).is_visible())
        act("rev-class-clear")
        act("class-tab","Hierarchy")
        req(page.locator("[data-tree-target]").count()>2)
        rows=page.locator("[data-class-row]");rows.nth(0).click();rows.nth(2).click(modifiers=["Shift"])
        req(s("NMDC_REV03_QA.getState().classChoice.size")==3)
        rows.nth(0).drag_to(page.locator("[data-tree-target]").first)
        req(page.locator("#dialog-title").inner_text()=="Preview grouping change")
        page.locator('[name="rev-move-reason"]').fill("Demo QA move")
        act("rev-move-apply");req(not page.locator("dialog").is_visible())
        act("undo-class")
        snap("light-classification-hierarchy")
    check("C01/C02/C03 visual hierarchy, chart filtering, range selection and drag-drop",classes)
    def wizard():
        nav("Classification");act("wizard-new")
        page.locator('[name="wizard-name"]').fill("Engineering Package")
        act("wizard-next")
        req(page.locator('[name="wizard-method"] option').count()==7)
        req(page.locator('[data-act="wizard-stage"][data-val="5"]').is_disabled())
        page.locator('[name="wizard-method"]').select_option("Direct extracted field")
        act("wizard-next")
        page.locator('[name="wizard-source"]').select_option("Worksheet name")
        act("wizard-next");act("wizard-next");act("wizard-next")
        req(page.locator('[name="wizard-heading"]').count()==1)
        page.locator('[name="wizard-heading"]').fill("Engineering Package")
        act("wizard-next");req(not page.locator("dialog").is_visible())
        req(s("NMDC_REV03_QA.getState().fields.some(f=>f.name=='Engineering Package')"))
        page.get_by_role("tab",name="Excel Preview",exact=True).click()
        req(page.locator("th").filter(has_text="Engineering Package").count()>0)
        snap("light-excel-preview")
    check("C04/C09 six-stage wizard, custom field and Excel preview",wizard)
    def detection():
        results=s("""()=>{let q=NMDC_REV03_QA, st=q.getState(), d=documents.find(d=>d.id=='D01'), seed={id:'qa-test',required:'Optional'};let x={...d,title:'48 in pipeline SEP-750 / DLB1000',date:'2026-11-29'};let lists=[{id:'qa-list',values:[['SEP-750','SEP 750'],['DLB-1000','DLB1000']]}];let rule={value:'Pipeline',enabled:true,logic:'AND',conditions:[{field:'Title',op:'Contains ANY',terms:'pipeline; riser'},{field:'Title',op:'Contains NONE',terms:'cancelled'}]};let fields=[{method:'Search list',list:'qa-list',match:['Title']},{method:'Conditional rules',rules:[rule]},{method:'Pattern extraction',pattern:'Diameter',source:'Title'},{method:'Direct extracted field',source:'Worksheet name'},{method:'Derived value',derive:'Year',source:'Modified'},{method:'Manual verified values'},{method:'Combined methods',list:'qa-list',match:['Title'],rules:[rule]}];return fields.map((f,i)=>q.classify(x,{...seed,...f},lists,i==5?{'qa-test':{[x.id]:{value:'Checked',reason:'QA'}}}:{}).value)}""")
        req(results==["SEP-750; DLB-1000","Pipeline","48","Deliverables","2026","Checked","SEP-750; DLB-1000"],str(results))
    check("C05 all seven detection methods produce expected values",detection)
    def lists():
        nav("Classification");act("lists")
        f=root/"test-list.xlsx";wb=Workbook();ws=wb.active;ws.append(["Official name","Alias 1","Alias 2"]);ws.append(["SEP-750","SEP 750","SEP750"]);ws.append(["DLB-1000","DLB1000","DLB 1000"]);wb.save(f)
        page.locator('[name="list-import"]').set_input_files(str(f))
        page.wait_for_function("document.querySelector('[name=list-values]').value.includes('SEP-750')")
        req("DLB-1000" in page.locator('[name="list-values"]').input_value())
        snap("light-search-list-import");page.locator("dialog").get_by_role("button",name="Close",exact=True).click()
    check("C06 actual XLSX import and preview",lists)
    def rules():
        nav("Classification");act("wizard-new");page.locator('[name="wizard-name"]').fill("QA rule")
        act("wizard-next");page.locator('[name="wizard-method"]').select_option("Conditional rules");act("wizard-next")
        req(page.locator('[name="condition-op-0"] option').count()==6)
        snap("light-rule-editor")
        page.locator("dialog").get_by_role("button",name="Close",exact=True).click()
        vals=s("""()=>{let d=documents[0];return [['Contains ANY','Pipeline; xyz'],['Contains ALL','Pipeline; installation'],['Contains NONE','cancelled; superseded'],['Equals any',d.title],['Starts with any','Pipeline; riser'],['Ends with any','Atlas; Pioneer']].map(([op,terms])=>NMDC_REV03_QA.matches(d,{field:'Title',op,terms}))}""")
        req(all(vals),str(vals))
    check("C07 compact multi-keyword editor and six operators",rules)
    def rest():
        for name in ["Review","Results","History","Settings"]:
            nav(name);heading(name);snap("light-"+name.lower())
        nav("Settings");act("settings-group","General");req(page.locator('[name="rev-appearance"]').count()==1)
        act("report");req(page.locator("dialog").is_visible())
        page.locator("dialog").get_by_role("button",name="Close",exact=True).click()
    check("R/X/H/S retained workspace navigation, settings, support",rest)
    check("JS no uncaught browser exceptions",lambda:req(not errors,str(errors)))
    browser.close()
(out/"browser-qa.json").write_text(json.dumps(results,indent=2))
(root/"browser-qa.json").write_text(json.dumps(results,indent=2))
print(json.dumps(results,indent=2))
with zipfile.ZipFile(root/"NMDC_Interactive_Mockup_REV03.zip","w",zipfile.ZIP_DEFLATED) as z:
    z.write(root/"NMDC_Interactive_Mockup_REV03.html","NMDC_Interactive_Mockup_REV03.html")
    z.write(out/"browser-qa.json","QA/browser-qa.json")
    for x in out.glob("*.png"):z.write(x,"QA/"+x.name)
