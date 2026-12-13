'use strict';
const $=(selector)=>document.querySelector(selector);
const clone=structuredClone;
const esc=value=>String(value??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);
const fmt=value=>Number(value).toLocaleString('en-US');
const join=items=>items.join('');
const terms=value=>String(value??'').split(/[,;\n]+/).map(x=>x.trim()).filter(Boolean);
const file=id=>fileList.find(x=>x.id===id);
const project=id=>projectList.find(x=>x.id===id)?.name||id;
const count=(list,predicate)=>list.filter(predicate).length;
const opts=(list,selected)=>join(list.map(item=>{
  const [value,label]=Array.isArray(item)?item:[item,item];
  return '<option value="'+esc(value)+'"'+(value===selected?' selected':'')+'>'+esc(label)+'</option>';
}));
const button=(label,act,val='',cls='',off=false)=>'<button type="button" data-act="'+act+'" data-val="'+esc(val)+'" class="'+cls+'"'+(off?' disabled':'')+'>'+esc(label)+'</button>';
const badge=(label,tone='')=>'<span class="tag '+tone+'">'+esc(label)+'</span>';
const textInput=(key,value='',placeholder='',type='text')=>'<input name="'+key+'" value="'+esc(value)+'" placeholder="'+esc(placeholder)+'" type="'+type+'">';
const select=(key,list,selected)=>'<select name="'+key+'">'+opts(list,selected)+'</select>';
const field=(label,control)=>'<label class="field"><span>'+esc(label)+'</span>'+control+'</label>';
const check=(key,label,on,off=false)=>'<label><input type="checkbox" name="'+key+'" '+(on?'checked ':'')+(off?'disabled ':'')+'>'+esc(label)+'</label>';
const table=(header,rows,empty='No matching records.')=>'<div class="scroll"><table><thead><tr>'+join(header.map(h=>'<th scope="col">'+h+'</th>'))+'</tr></thead><tbody>'+ (rows.length?join(rows):'<tr><td colspan="'+header.length+'" class="muted">'+esc(empty)+'</td></tr>')+'</tbody></table></div>';
const row=(cells,attrs='')=>'<tr '+attrs+'>'+join(cells.map(cell=>'<td>'+cell+'</td>'))+'</tr>';
const details=entries=>'<dl class="detail">'+join(entries.map(([k,v])=>'<dt>'+esc(k)+'</dt><dd>'+esc(v)+'</dd>'))+'</dl>';
const tabs=(items,active,act)=>'<div class="tabs" role="tablist">'+join(items.map(x=>'<button role="tab" aria-selected="'+(x===active)+'" data-act="'+act+'" data-val="'+esc(x)+'">'+esc(x)+'</button>'))+'</div>';
const panel=(title,body,cls='')=>'<section class="panel '+cls+'">'+(title?'<h2>'+esc(title)+'</h2>':'')+body+'</section>';
const metrics=entries=>'<div class="metrics">'+join(entries.map(([n,l])=>'<span><strong>'+esc(n)+'</strong>'+esc(l)+'</span>'))+'</div>';
const heading=(name,description,actions='')=>'<div class="heading"><div><h1>'+esc(name)+'</h1><p class="muted">'+esc(description)+'</p></div>'+actions+'</div>';
const foot=(message,action)=>'<div class="foot"><span class="muted">'+esc(message)+'</span>'+action+'</div>';
const bar=items=>'<div class="toolbar">'+items+'</div>';
const note=(message,tone='')=>'<p class="notice '+tone+'">'+esc(message)+'</p>';
const steps=(names,pos,limit,act)=>'<div class="steps" aria-label="Workflow stages">'+join(names.map((name,i)=>'<button data-act="'+act+'" data-val="'+i+'" '+(i===pos?'aria-current="step" ':'')+(i>limit?'disabled title="Complete the preceding stage first"':'')+'>'+esc(name)+'</button>'))+'</div>';
const initial=()=>({
  mode:'Update',sources:clone(sampleSources.slice(0,4)),files:[],processed:false,processing:null,stage:0,portfolio:'Approved',showProjects:false,
  fields:clone(defaultFields),lists:clone(startLists),activeField:'vessel',manual:{},classTab:'Results',classProject:'All projects',classChoice:new Set(),
  issues:clone(examples),reviews:{},reviewFile:'F01',reviewTab:'Decisions',reviewFilter:'All',saved:false,approved:null,
  resultStep:0,resultMax:0,sheet:'INDEX',cols:[...coreColumns,...defaultFields.map(f=>f.id)],explorer:true,exportMode:'Create new workbook',
  cap:0,split:false,delivery:[],path:'D:\\Demo Output\\NMDC_Document_Index.xlsx',document:'D01',
  history:clone(startHistory),historyType:'All operations',historyStatus:'All statuses',historySort:'desc',historyId:'OP-104',historyDetail:false,historyDates:['',''],historyQuery:'',
  setting:'AI Support & Maintenance',prefs:{'Workspace name':'NMDC Document Index','Default workflow':'Update Existing Index','Remember draft':true,'Output folder':'D:\\Demo Output','Support reports':'D:\\Demo Reports','Backup folder':'D:\\Demo Backups','Parser reports':'D:\\Demo Parser Reports','Backup retention':5,'Compact tables':true,'Show technical details':false},
  support:[{id:'SUP-0001',type:'Extraction',area:'Review',status:'Reported',text:'Merged header needs a parser profile.',expected:'Both revision rows are extracted.',link:'#64'}],
  focus:{sources:new Set(),files:new Set()},anchor:{},checkAnchor:{},sort:{},filters:{},undo:null
});
let state=initial(), page='Dashboard', collapsed=false, dialog=null, toastTimer;
const activeField=()=>state.fields.find(f=>f.id===state.activeField)||state.fields[0];
const previewFiles=()=>state.files.filter(f=>f.on && !f.excluded);
const baselineDocIds=['D01','D02','D03','D04','D05','D08','D11'];
const workflowNames=['Setup','Files','Classification','Review','Results'];
const classificationDocs=()=>state.processed?documents.filter(d=>previewFiles().some(f=>f.id===d.file&&f.status!=='Unreadable')):documents.filter(d=>d.id!=='D11');
function announce(message){
  clearTimeout(toastTimer);
  $('#notice').textContent=message;
  toastTimer=setTimeout(()=>$('#notice').textContent='',3300);
}
function history(type,text,status='Completed',path='',snapshot=state.approved?.id||'IDX-028',counts){
  const id='OP-'+(Math.max(...state.history.map(x=>Number(x.id.split('-')[1])))+1);
  const time=new Date('2026-11-29T15:00:00Z').getTime()+state.history.length*60000;
  state.history.unshift({id,time:new Date(time).toISOString().slice(0,16).replace('T',' '),type,text,status,path,snapshot,counts:counts||state.approved?.counts||[7,13,20]});
  state.historyId=id;
}
function go(name,workflow=false){
  if(!pages.includes(name)) return;
  if(workflow) state.stage=Math.max(state.stage,pages.indexOf(name));
  if(page!==name){
    page=name;
    window.scrollTo(0,0);
    render();
    $('#main').focus({preventScroll:true});
  }else render();
}
function modal(kind,data={}){
  if(dialog && $('#dialog').open) $('#dialog').close();
  dialog={kind,...data};
  renderDialog();
  $('#dialog').showModal();
}
function closeModal(){
  $('#dialog').close();
  dialog=null;
}
function render(){
  document.body.classList.toggle('collapsed',collapsed);
  const nav=(name)=>{const i=pages.indexOf(name);return '<button data-act="nav" data-val="'+name+'" title="'+name+'" aria-label="'+name+'" '+(page===name?'aria-current="page"':'')+'><span class="icon" aria-hidden="true">'+icons[i]+'</span><span class="nav-label">'+name+'</span></button>';};
  $('#sidebar').innerHTML='<div class="brand"><span class="mark">N</span><div><strong>NMDC</strong><small>Document Index</small></div></div><nav class="nav" aria-label="Document index">'+join(pages.slice(0,5).map(nav))+'</nav><nav class="nav bottom" aria-label="Application">'+join(pages.slice(5).map(nav))+button(collapsed?'»':'«  Collapse sidebar','collapse')+'</nav>';
  $('#breadcrumb').textContent='NMDC Document Index / '+page;
  const surfaces={Dashboard:dashboard,Files:files,Classification:classification,Review:review,Results:results,History:historyPage,Settings:settings};
  $('#main').innerHTML=(pages.indexOf(page)<5?steps(workflowNames,pages.indexOf(page),state.stage,'workflow'):'')+surfaces[page]();
}
function sortHeader(key,fieldName,label){
  const entry=state.sort[key];
  const glyph=entry?.field===fieldName?(entry.dir===1?' ↑':' ↓'):' ↕';
  return button(label+glyph,'sort',key+'|'+fieldName);
}
function gridRows(key){
  const q=(state.filters[key]||'').toLowerCase();
  const entries=state[key].filter(r=>Object.values(r).some(v=>String(v).toLowerCase().includes(q)));
  const sort=state.sort[key];
  return sort?entries.sort((a,b)=>String(a[sort.field]).localeCompare(String(b[sort.field]),undefined,{numeric:true})*sort.dir):entries;
}
function grid(key,columns){
  const entries=gridRows(key);
  const canSet=r=>!r.excluded&&r.status!=='Superseded';
  const available=entries.filter(canSet);
  const included=available.length>0&&available.every(r=>r.on);
  const picked=state.focus[key];
  const name=key==='sources'?'folders':'files';
  const checkbox=(act,value,label,on,disabled=false)=>'<input type="checkbox" data-act="'+act+'" data-val="'+esc(value)+'" aria-label="'+esc(label)+'" '+(on?'checked ':'')+(disabled?'disabled ':'')+'>';
  const header=[checkbox('check-all',key,'Include all visible '+name,included,available.length===0),...columns.map(([k,l])=>sortHeader(key,k,l))];
  const rows=entries.map(r=>row([checkbox('grid-check',key+'|'+r.id,'Include '+(r.name||r.path),r.on,!canSet(r)),...columns.map(([k])=>{
    if(k==='status') return badge(r.excluded?'Excluded from draft':r.status,['Changed','New','Available'].includes(r.status)?'good':['Unreadable','Unavailable','Superseded'].includes(r.status)?'warn':'');
    if(k==='project')return esc(r.project||'Needs assignment');
    return esc(r[k]);
  })],'tabindex="0" data-grid="'+key+'" data-row="'+r.id+'" class="'+(picked.has(r.id)?'selected':'')+'" aria-selected="'+picked.has(r.id)+'"'));
  const operations=bar(field('Search '+name,textInput('filter-'+key,state.filters[key]||'','Search '+name))+ '<span class="muted push">'+picked.size+' highlighted · '+count(available,r=>r.on)+' included</span>'+button('Invert inclusion','invert',key)+button('Clear inclusion','clear',key)+button(key==='sources'?'Remove folders':'Exclude files','exclude',key,'danger',!picked.size)+button('Undo','undo',key,'',state.undo?.key!==key));
  return operations+table(header,rows,'No '+name+' match.');
}
function projectPortfolio(){
  const all=state.portfolio==='Approved'?baselineDocs():state.processed?classificationDocs():[];
  const grouped=[...new Set([...sampleSources.map(s=>s.group),...all.map(d=>d.group)])];
  const projects=projectList.filter(p=>all.some(d=>d.project===p.id));
  const query=(state.filters.projects||'').toLowerCase();
  const shown=projects.filter(p=>(p.id+' '+p.name).toLowerCase().includes(query));
  const rows=(state.showProjects?shown:shown.slice(0,2)).map(p=>{
    const docs=all.filter(d=>d.project===p.id);
    return row([esc(p.id),esc(p.name),...grouped.map(g=>'<span class="num">'+count(docs,d=>d.group===g)+'</span>'),fmt(docs.reduce((n,d)=>n+d.revs.length,0)),fmt(docs.reduce((n,d)=>n+d.revs.length+1,0))]);
  });
  const prior=state.mode==='New Search'&&state.portfolio==='Approved';
  return panel('Project portfolio',bar(tabs(['Approved','Proposed'],state.portfolio,'portfolio')+'<span class="push">'+button(state.showProjects?'Show fewer projects':'View all projects','projects')+'</span>')+
    (prior?note('Previous index for context. It sits outside this New Search.'): '')+
    metrics([[projects.length,'projects'],...grouped.map(g=>[count(all,d=>d.group===g),g])])+
    (state.showProjects?field('Find a project',textInput('filter-projects',state.filters.projects||'','Name or number')):'')+
    table(['Project','Project name',...grouped,'Revisions','Transactions'],rows,'No proposed records yet. Process selected files to populate this view.'),prior?'faded':'');
}
function dashboard(){
  const choices=[
    ['New Search','Start with a fresh set of source folders.'],
    ['Update','Continue from the approved index with its source folders and settings.']
  ];
  return heading('Dashboard','Choose how to build your document index.')+
    '<div class="pair">'+join(choices.map(([mode,desc])=>{const label=mode==='Update'?'Update Existing Index':mode;return panel('', '<div class="choice"><div><h2>'+label+'</h2><p class="muted">'+desc+'</p></div>'+button(state.mode===mode?'Selected':mode==='Update'?'Use existing index':'Start New Search','mode',mode,state.mode===mode?'primary':'',state.mode===mode)+'</div>',state.mode===mode?'choice-active active':'');}))+'</div>'+
    panel('Source folders',bar(button('Add folders…','folders','', 'primary')+'<span class="muted">Select the folders for this '+(state.mode==='Update'?'update.':'new search.')+'</span>')+
      grid('sources',[['path','Folder path'],['project','Project'],['group','Main group'],['status','Status']]))+
    '<div class="split">'+projectPortfolio()+panel('Existing index',bar(badge('Approved','good')+'<strong>IDX-028</strong>')+details([['Workbook','NMDC_Index_028.xlsx'],['Last delivery','28 November 2026'],['Source scope','4 folders']])+button('Open Excel preview','existing','', '',state.mode==='New Search'),state.mode==='New Search'?'faded':'')+'</div>'+
    foot('Next, discover files in the selected folders.',button('Discover Files','discover','','primary',!state.sources.some(s=>s.on)));
}
function files(){
  const included=previewFiles();
  const selected=state.files.find(x=>state.focus.files.has(x.id));
  const sampled=count(included,f=>f.records!==null);
  const affected=state.issues.filter(e=>included.some(f=>f.id===e.file)&&e.status!=='Recovered');
  const results=state.processing?'<progress max="'+Math.max(1,state.processing.total)+'" value="'+state.processing.done+'"></progress>'+note(state.processing.done+' of '+state.processing.total+' registers accounted for · '+state.processing.label):state.processed?note(count(included,f=>f.status==='Unchanged'&&state.mode==='Update')+' reused · '+count(included,f=>f.status!=='Unchanged'||state.mode==='New Search')+' checked · '+affected.length+' open extraction issues',affected.length?'warn':''):note('Discover files from Dashboard, then process the files included in this draft.');
  return heading('Files','Choose which registers contribute to this proposed index.',button('Source folders','nav','Dashboard'))+
    panel('Discovered registers',grid('files',[['name','File name'],['project','Project'],['group','Main group'],['date','Modified'],['status','Status']])+ (selected?details([['Selection',selected.name],['Source folder',sampleSources.find(s=>s.id===selected.source)?.path],['Contribution',selected.on&&!selected.excluded?'Included in draft':selected.old?'Prior approved contribution kept in an update':'Outside this draft'],['Version',selected.status==='Superseded'?'Older confirmed register version':'Current candidate']]):''))+
    '<div class="pair">'+panel('Incremental processing',results+bar(button('Process selected files','process','','primary',!included.length||!!state.processing)+button('Cancel processing','cancel-process','', '',!state.processing)))+
    panel('Extraction coverage',metrics([[included.length,'included'],[sampled,'with known counts'],[affected.length,'open issues']])+ (state.processed?table(['Source','Location','Coverage'],affected.map(e=>row([esc(file(e.file).name),esc(e.location),badge(e.impact,'warn')]))):'<p class="muted">Coverage becomes available after processing.</p>')+button('View extraction issues','review-issues','', '',!state.processed))+'</div>'+
    foot('Next, check classifications and resolve required blanks.',button('Continue to Classification','next','Classification','primary',!state.processed));
}
function valueOf(d,fieldName){
  const names={'Title':d.title,'Main group':d.group,'Document number':d.num,'Project':d.project,'Discipline':d.discipline,'Category':d.category,'Subcategory':d.subcategory,'Modified':d.date,'Status':d.status,'Source file':file(d.file).name};
  return names[fieldName]||'';
}
const lower=value=>String(value||'').toLowerCase().trim();
function matches(d,c){
  const values=terms(c.terms).map(lower), v=lower(valueOf(d,c.field));
  if(!values.length) return false;
  const tests={
    'Contains ANY':()=>values.some(x=>v.includes(x)),
    'Contains ALL':()=>values.every(x=>v.includes(x)),
    'Contains NONE':()=>values.every(x=>!v.includes(x)),
    'Equals any':()=>values.includes(v),
    'Starts with any':()=>values.some(x=>v.startsWith(x)),
    'Ends with any':()=>values.some(x=>v.endsWith(x))
  };
  return tests[c.op]?.()||false;
}
function ruleMatches(d,r){
  const test=r.conditions.map(c=>matches(d,c));
  return r.enabled&&test.length>0&&(r.logic==='OR'?test.some(Boolean):test.every(Boolean));
}
function listMatch(d,f,lists){
  const list=lists.find(l=>l.id===f.list);
  const values=(f.match||['Title']).map(name=>lower(valueOf(d,name)));
  const phrases=new Set();
  for(const [name,aliases] of list?.values||[]){
    for(const alias of [name,...terms(aliases)]){
      const normalized=lower(alias);
      if(!normalized) continue;
      const pattern=normalized.replace(/[^a-z0-9 -]/gi,c=>'\\'+c);
      const boundary=new RegExp('(^|[^a-z0-9])'+pattern+'($|[^a-z0-9])','i');
      if(values.some(v=>boundary.test(v)))phrases.add(name);
    }
  }
  return [...phrases].join('; ');
}
function detection(d,f,lists=state.lists){
  const v=valueOf(d,f.source||'Title');
  const evidence=(value,reason,conflict=false)=>({value,reason,conflict});
  switch(f.method){
    case 'Search list': return evidence(listMatch(d,f,lists),'Official names and aliases');
    case 'Combined methods': return evidence((f.rules||[]).some(r=>ruleMatches(d,r))?listMatch(d,f,lists):'','Alias match restricted by active conditions');
    case 'Conditional rules': {
      const hits=[...new Set((f.rules||[]).filter(r=>ruleMatches(d,r)).map(r=>r.value))];
      return evidence(hits[0]||'',hits.length?hits.join(' / '):'No rule matched',hits.length>1&&f.priority!=='First matching rule');
    }
    case 'Pattern extraction': {
      const patterns={'Diameter':/(\d+(?:\.\d+)?)\s*(?:in\b|")/i,'Numeric code':/\b\d{3,}\b/,'Revision code':/\bREV[ _-]?(\d{1,3})\b/i};
      const hit=v.match(patterns[f.pattern||'Numeric code']);
      return evidence(hit?.[1]||hit?.[0]||'','Saved pattern: '+(f.pattern||'Numeric code'));
    }
    case 'Direct extracted field': return evidence(v,'Extracted from '+(f.source||'Title'));
    case 'Derived value': {
      const transforms={Year:x=>x.match(/^\d{4}-\d{2}-\d{2}$/)?x.slice(0,4):'',Month:x=>x.match(/^\d{4}-\d{2}-\d{2}$/)?x.slice(5,7):'',Uppercase:x=>x.toUpperCase(),Prefix:x=>x.slice(0,4)};
      return evidence((transforms[f.derive]||transforms.Uppercase)(v),'Derived '+(f.derive||'Uppercase')+' from '+(f.source||'Title'));
    }
    default: return evidence('','Waiting for a verified value');
  }
}
function isRequired(d,f){
  return f.required==='Always required'||(f.required==='Conditional'&&matches(d,{field:f.appField,op:f.appOp,terms:f.appTerms}));
}
function classify(d,f,lists=state.lists,overrides=state.manual){
  const manual=overrides[f.id]?.[d.id];
  const required=isRequired(d,f);
  if(manual?.value) return {value:manual.value,reason:manual.reason,status:'Assigned'};
  if(manual?.blank&&!required) return {value:'',reason:manual.reason,status:'Valid blank'};
  const proposal=detection(d,f,lists);
  return {...proposal,status:proposal.conflict?'Conflict':proposal.value?'Found':required?'Required blank':'Optional blank'};
}
const needsDecision=result=>['Conflict','Required blank','Optional blank'].includes(result.status);
const blocking=result=>['Conflict','Required blank'].includes(result.status);
function classRows(f){
  return classificationDocs().filter(d=>state.classProject==='All projects'||d.project===state.classProject).map(d=>({...d,result:classify(d,f)}));
}
function classCounts(f){
  const rows=classRows(f);
  return [rows.length,count(rows,r=>!needsDecision(r.result)),count(rows,r=>needsDecision(r.result))];
}
function hierarchy(rows){
  const groupTree={};
  for(const d of rows){
    const name=key=>classify(d,state.fields.find(f=>f.id===key)).value||'Unclassified';
    const path=[name('group'),name('discipline'),name('category'),name('subcategory')];
    let branch=groupTree;
    path.forEach(label=>{branch[label]??={total:0,next:{}};branch[label].total++;branch=branch[label].next;});
  }
  const tree=(entries,depth=0)=>join(Object.entries(entries).map(([name,node])=>Object.keys(node.next).length
    ?'<details '+(depth===0?'open':'')+'><summary>'+esc(name)+' '+badge(node.total)+'</summary>'+tree(node.next,depth+1)+'</details>'
    :'<ul><li>'+esc(name)+' '+badge(node.total)+'</li></ul>'));
  return '<div class="tree">'+tree(groupTree)+'</div>';
}
function classification(){
  const f=activeField(), all=classRows(f), status=state.classTab;
  const [total,resolved,pending]=classCounts(f);
  const rows=status==='Blank review'?all.filter(d=>needsDecision(d.result)||d.result.status==='Valid blank'):all;
  const distribution=Object.entries(all.reduce((counts,d)=>{
    const label=d.result.value||d.result.status;
    counts[label]=(counts[label]||0)+1;
    return counts;
  },{})).sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0]));
  const selectable=d=>'<input type="checkbox" data-act="class-check" data-val="'+d.id+'" '+(state.classChoice.has(d.id)?'checked':'')+' aria-label="Select '+esc(d.title)+'">';
  const fieldList='<div class="stack">'+join(state.fields.map(fieldData=>'<button data-act="field" data-val="'+fieldData.id+'" aria-pressed="'+(fieldData.id===f.id)+'">'+esc(fieldData.name)+' <small>· '+classCounts(fieldData)[2]+' pending</small></button>'))+'</div>';
  const docsTable=table(['<input type="checkbox" data-act="class-all" aria-label="Select visible classification rows" '+(rows.length&&rows.every(x=>state.classChoice.has(x.id))?'checked':'')+'>','Project','Document','Title','Value / evidence','Decision'],rows.map(d=>row([selectable(d),esc(d.project),esc(d.num),esc(d.title),(d.result.value?'<strong>'+esc(d.result.value)+'</strong><br>':'')+'<small>'+esc(d.result.reason)+'</small>',badge(d.result.status,blocking(d.result)?'bad':needsDecision(d.result)?'warn':'good')])));
  const distributionTable=table(['Value or decision','Documents'],distribution.map(([k,v])=>row([esc(k),v])));
  const classActions=bar('<span class="muted">'+state.classChoice.size+' selected</span>'+button('Assign value…','bulk-class','assign','',!state.classChoice.size)+button('Accept blanks…','bulk-class','blank','',!state.classChoice.size)+button('Reopen','reopen-class','','',!state.classChoice.size)+button('Undo','undo-class','','',!state.classUndo));
  const body=status==='Hierarchy'?hierarchy(rows):status==='Distribution'?distributionTable:classActions+docsTable;
  return heading('Classification Studio','Check detected values, edit rules and complete missing classifications.',bar(button('Search lists…','lists')+button('Add classification','wizard-new','','primary')))+
    '<div class="studio">'+panel('Classifications',fieldList)+panel('', '<div class="section-heading"><h2>'+esc(f.name)+'</h2><div>'+button('Edit classification','wizard-edit')+(f.kind==='Independent'?button('Manage…','manage-field'):'')+'</div></div>'+bar(badge(f.method)+badge(f.required)+field('Project scope',select('classProject',['All projects',...projectList.map(p=>[p.id,p.id+' · '+p.name])],state.classProject)))+
    metrics([[total,'documents'],[resolved,'resolved'],[pending,'to review']])+
    tabs(['Results','Hierarchy','Distribution','Blank review'],status,'class-tab')+body)+'</div>'+
    foot('Next, check file contributions and save your review decisions.', button('Continue to Review','next','Review','primary',!state.processed));
}
function approvalEligible(f){
  if(state.issues.some(e=>e.file===f.id&&e.status!=='Recovered')) return false;
  return !classificationDocs().filter(d=>d.file===f.id).some(d=>state.fields.some(x=>blocking(classify(d,x))));
}
function reviewEntries(){
  const ids=new Set(previewFiles().map(f=>f.id));
  if(state.mode==='Update') for(const f of fileList) if(f.old) ids.add(f.id);
  return fileList.filter(f=>ids.has(f.id));
}
function reviewDecision(f){
  return state.reviews[f.id]?.decision||(previewFiles().some(x=>x.id===f.id)?'Pending':'Deferred');
}
function refFor(f){
  return state.issues.find(e=>e.file===f.id&&e.status!=='Recovered')?.type||
    (approvalEligible(f)?'Ready to review':'Required classification needs a decision');
}
function review(){
  const entries=state.processed?reviewEntries():[];
  const current=entries.find(f=>f.id===state.reviewFile)||entries[0];
  const visible=entries.filter(f=>{
    const mode=state.reviewFilter;
    if(mode==='All')return true;
    if(mode==='Exceptions')return !approvalEligible(f);
    if(mode==='Removals')return reviewDecision(f)==='Removed';
    if(mode==='Classification')return state.fields.some(c=>c.kind==='Independent')&&previewFiles().some(x=>x.id===f.id);
    return mode===f.status;
  });
  const decided=count(entries,f=>reviewDecision(f)!=='Pending');
  const rows=visible.map(f=>row([esc(f.name),esc(f.group),f.old,f.records??'Unknown',badge(reviewDecision(f),reviewDecision(f)==='Accepted'?'good':'warn'),esc(refFor(f))],'tabindex="0" data-pick="review-file" data-id="'+f.id+'" class="'+(f===current?'selected':'')+'"'));
  const beforeAfter=current?panel('Before and after',details([['Register',current.name],['Source',sampleSources.find(s=>s.id===current.source)?.path],['Decision',reviewDecision(current)],['Reason',state.reviews[current.id]?.reason||refFor(current)]])+
      table(['Field','Before','Proposed'],[
        row(['Contribution records',current.old,current.records??'Unknown']),
        row(['Latest revision',esc(documents.find(d=>d.file===current.id)?.revs[1]||'—'),esc(documents.find(d=>d.file===current.id)?.revs[0]||'—')]),
        row([esc(activeField().name),'—',esc(documents.find(d=>d.file===current.id)?classify(documents.find(d=>d.file===current.id),activeField()).value||'—':'—')])
      ])+bar(button('Accept','decision','Accepted','',!approvalEligible(current)||!previewFiles().some(f=>f.id===current.id))+button('Defer','decision','Deferred')+button('Remove…','remove-review','','danger',!current.old||state.mode==='New Search')+button('Reopen','decision','Pending','',!previewFiles().some(f=>f.id===current.id)||reviewDecision(current)==='Pending'))):panel('Before and after','<p class="muted">Process files to start the review.</p>');
  const impact=[...new Set(entries.map(f=>f.group))].map(g=>row([g,...['Accepted','Deferred','Removed','Pending'].map(d=>count(entries,f=>f.group===g&&reviewDecision(f)===d))]));
  return heading('Review','Review each register and check what will change in the index.')+
    tabs(['Decisions','Extraction issues'],state.reviewTab,'review-tab')+
    (state.reviewTab==='Extraction issues'?issuesPanel():panel('File decisions',bar(field('Show',select('reviewFilter',['All','New','Changed','Unchanged','Classification','Removals','Exceptions'],state.reviewFilter))+button('Accept eligible files','accept-bulk','', '',!entries.some(f=>reviewDecision(f)==='Pending'&&approvalEligible(f)))+button('Defer open exceptions','defer-exceptions','', '',!entries.some(f=>reviewDecision(f)==='Pending'&&!approvalEligible(f))))+table(['Register','Main group','Before','Proposed','Decision','Attention'],rows))+
      '<div class="split">'+beforeAfter+panel('Approval impact',metrics([[decided+' / '+entries.length,'decided']])+table(['Main group','Accept','Defer','Remove','Pending'],impact)+note(state.approved?'Demo snapshot '+state.approved.id+' ready':state.saved?'Decisions saved in this demo session':'Save decisions before demo approval.')+bar(button('Save decisions','save-decisions','', '',!entries.length||state.saved||!!state.approved)+button('Approve demo snapshot…','approve-dialog','', 'primary',!entries.length||decided!==entries.length||!state.saved||!!state.approved)))+'</div>')+
    foot('Next, choose the Excel output for the approved demonstration snapshot.',button('Continue to Results','next','Results','primary',!state.approved));
}
function issuesPanel(){
  return panel('Extraction issues',bar(button('Add issue…','manual-issue')+button('Retry After Fix','retry-issues','', '',!state.issues.some(e=>e.status==='Report prepared')))+
    table(['Issue','Source workbook','Worksheet / location','Expected / actual','Impact','Status','Action'],state.issues.map(e=>row([
      '<strong>'+esc(e.id)+'</strong><br>'+esc(e.type),esc(file(e.file).name),esc(e.sheet||'—')+'<br><small>'+esc(e.location)+'</small>',esc(e.expected)+'<br><small>'+esc(e.actual)+'</small>',esc(e.impact),badge(e.status,e.status==='Recovered'?'good':'warn'),button('Prepare parser report','parser-report',e.id,'',e.status!=='Open')
    ])))+bar(button('Go to blank-cell review','blank-review')+button('Support register','support')));
}
function exportDocs(){
  return state.approved?.docs||baselineDocs();
}
function baselineDocs(){
  return documents.filter(d=>baselineDocIds.includes(d.id)).map(d=>{
    if(['D01','D02','D05','D08'].includes(d.id))return {...d,revs:d.revs.slice(-1)};
    return d;
  });
}
function outputColumns(){
  return state.cols.flatMap(key=>{
    if(coreColumns.includes(key))return [[key,key]];
    const f=state.fields.find(x=>x.id===key&&x.output);
    return f?[[key,f.heading]]:[];
  });
}
function outputValue(d,key,revision){
  if(key==='Revision')return revision;
  if(key==='Worksheet')return d.worksheet;
  if(key==='Source row')return d.row;
  const configuration=state.approved||state;
  const f=configuration.fields.find(f=>f.id===key);
  if(!f)return valueOf(d,key);
  const result=classify(d,f,configuration.lists,configuration.manual);
  return result.value||({'N/A':'N/A','Dash':'—'}[f.blank]||'');
}
function workbookRows(sheet,docs,columns){
  const labels=columns.map(x=>x[1]);
  const cells=(d,rev)=>columns.map(([key])=>outputValue(d,key,rev));
  if(sheet==='INDEX')return [labels,docs.map(d=>cells(d,d.revs[0]))];
  if(sheet==='REVISION HISTORY')return [[...labels,'Revision date','Revision file'],docs.flatMap(d=>d.revs.map((rev,i)=>[...cells(d,rev),i?'2026-11-10':d.date,rev==='00'?'Unavailable':'Demo document '+d.num+' rev '+rev]))];
  if(sheet==='TRANSACTION HISTORY')return [[...labels,'Event','Transmittal','Event date'],docs.flatMap(d=>d.revs.flatMap((rev,i)=>[
    [...cells(d,rev),'Issued','DEMO-'+d.id+'-'+rev,i?'2026-11-10':d.date],
    ...(!i?[[...cells(d,rev),'Returned','DEMO-R-'+d.id,d.date]]:[])
  ]))];
  return [['Project','Document number','Title','Latest revision','Revision History','Transaction History'],docs.map(d=>[d.project,d.num,d.title,d.revs[0],d.revs.length,d.revs.length+1])];
}
function htmlWorkbook(sheet,docs,columns,allowExplorer=true){
  const [labels,rows]=workbookRows(sheet,docs,columns);
  return table(sheet==='INDEX'&&allowExplorer&&state.explorer?[...labels.map(esc),'Revision history']:labels.map(esc),rows.map((cells,i)=>row(sheet==='INDEX'&&allowExplorer&&state.explorer?[...cells.map(esc),button('View history','view-document',docs[i].id)]:cells.map(esc))));
}
function capacity(docs){
  const revisions=docs.reduce((a,d)=>a+d.revs.length,0);
  const events=revisions+docs.length;
  const links=revisions-count(docs.flatMap(d=>d.revs),rev=>rev==='00');
  const configured=state.cap;
  const sheets=[
    ['INDEX',configured?Math.round(configured*.44):docs.length,configured?Math.round(configured*.44):docs.length],
    ['REVISION HISTORY',configured?Math.round(configured*.72):revisions,configured?Math.round(configured*.60):links],
    ['TRANSACTION HISTORY',configured||events,0]
  ];
  const partCount=Math.max(1,...sheets.map(s=>Math.max(Math.ceil(s[1]/1048575),Math.ceil(s[2]/65530))));
  return {sheets,count:partCount};
}
function results(){
  const docs=exportDocs(), columns=outputColumns(), stage=state.resultStep;
  const cap=capacity(docs), sheetList=workbookSheets.filter(s=>s!=='DOCUMENT EXPLORER'||state.explorer);
  const selected=docs.find(d=>d.id===state.document)||docs[0];
  const chooseCols=table(['Include','Column','Position'],[...columns,...[...coreColumns.map(x=>[x,x]),...state.fields.filter(f=>f.output).map(f=>[f.id,f.heading])].filter(([key])=>!state.cols.includes(key))].map(([key,label])=>row([
    '<input type="checkbox" aria-label="Include column '+esc(label)+'" data-act="column-check" data-val="'+esc(key)+'" '+(state.cols.includes(key)?'checked ':'')+(requiredColumns.includes(key)?'disabled':'')+'>',esc(label)+(requiredColumns.includes(key)?' '+badge('Required'):''),
    button('↑','column-up',key,'',state.cols.indexOf(key)<1)+button('↓','column-down',key,'',state.cols.indexOf(key)<0||state.cols.indexOf(key)===state.cols.length-1)
  ])));
  const capacityPanel=panel('Capacity planning',field('Volume scenario',select('cap',[['0','Current demonstration snapshot'],['120000','120,000 transactions · hyperlink stress'],['1440000','1,440,000 transactions · partition stress']],String(state.cap)))+
    table(['Sheet','Data rows / 1,048,575','Link budget / 65,530'],cap.sheets.map(([name,rows,links])=>row([name,fmt(rows),fmt(links)])))+
    note((cap.count>1?'Proposed minimum '+cap.count+' parts plus a master directory. Partition by project and main group with document histories kept together.':'The demonstration snapshot fits in one workbook.')+' · '+columns.length+' selected columns.',cap.count>1?'warn':'')+
    (cap.count>1?check('split','Use this partition plan in the demo',state.split):''));
  const config='<div class="split">'+panel('Excel columns',chooseCols)+
    panel('Workbook sheets',table(['Sheet','Contents'],[
      row(['INDEX','Latest applicable revision per document']),
      row(['REVISION HISTORY','All document revisions']),
      row(['TRANSACTION HISTORY','All issue and return events']),
      row([check('explorer','DOCUMENT EXPLORER',state.explorer),'Optional document lookup'])
    ])+details([['Profile','Engineering issue register'],['Snapshot',state.approved?.id||'IDX-028 · reference data']]))+'</div>';
  const explorer=selected?bar(field('Find document',select('document',docs.map(d=>[d.id,d.project+' / '+d.num+' · '+d.title]),selected.id)))+
    details([['Latest revision',selected.revs[0]],['Source',file(selected.file).name],['Source location',selected.worksheet+' / row '+selected.row]])+
    panel('Revision History',htmlWorkbook('REVISION HISTORY',[selected],columns))+
    panel('Transaction History',htmlWorkbook('TRANSACTION HISTORY',[selected],columns)):'<p>No documents to explore.</p>';
  const preview=panel('Workbook preview',tabs(sheetList,state.sheet,'sheet')+(state.sheet==='DOCUMENT EXPLORER'?explorer:htmlWorkbook(state.sheet,docs,columns)));
  const update=state.exportMode!=='Create new workbook';
  const destination=panel('Workbook delivery',field('Delivery method',select('exportMode',['Create new workbook','Update existing workbook','Save versioned copy'],state.exportMode))+
    (update?bar(button('Choose demo workbook…','choose-workbook')+(state.chosenWorkbook?badge(state.chosenWorkbook):''))+note(state.chosenWorkbook==='Legacy.xlsm'?'Macro preservation requires Microsoft Excel verification. Choose a versioned XLSX copy for this demonstration.':'The demonstration stages a versioned copy. Remarks are matched by project and document identity. The input workbook stays available.'):'')+
    field('Output path',textInput('path',state.path))+
    bar(button('Generate demo workbook','generate','','primary',!state.approved||(cap.count>1&&!state.split)||(update&&!state.chosenWorkbook)||(state.exportMode==='Update existing workbook'&&state.chosenWorkbook==='Legacy.xlsm'))+
      button('Show delivery details','delivery-details','', '',!state.delivery.length))+
    (state.delivery.length?table(['File','Snapshot','Action'],state.delivery.map((item,i)=>row([esc(item.name),esc(item.snapshot),button('Download XLSX','download',String(i))]))):''));
  return heading('Results','Select the information to deliver and preview the Excel registers.')+
    (state.approved?'':note('Preview uses the previous demo index. Approve a demo snapshot in Review to generate a workbook.'))+
    steps(['Select info','Preview','Generate'],stage,state.resultMax,'result-stage')+
    (stage===0?config:stage===1?preview+capacityPanel:'<div class="pair">'+destination+capacityPanel+'</div>')+
    foot(stage===0?'Preview the selected columns and registers.':stage===1?'Confirm the capacity plan before delivery.':'Inspect the demonstration workbook or view delivery history.',
      stage<2?button(stage===0?'Preview workbook':'Continue to Generate','result-next',String(stage+1),'primary',stage===1&&cap.count>1&&!state.split):button('View History','nav','History','primary',!state.delivery.length));
}
function historyPage(){
  const operations=['All operations',...new Set(state.history.map(o=>o.type))];
  const historyRows=state.history.filter(o=>(state.historyType==='All operations'||o.type===state.historyType)&&
    (state.historyStatus==='All statuses'||o.status===state.historyStatus)&&
    (!state.historyDates[0]||o.time.slice(0,10)>=state.historyDates[0])&&(!state.historyDates[1]||o.time.slice(0,10)<=state.historyDates[1])&&
    lower(o.id+' '+o.type+' '+o.text+' '+o.snapshot).includes(lower(state.historyQuery)))
    .sort((a,b)=>a.time.localeCompare(b.time)*(state.historySort==='asc'?1:-1));
  const chosen=historyRows.find(o=>o.id===state.historyId)||historyRows[0];
  return heading('History','Find past operations and compare approved snapshots.')+
    panel('Operations',bar(field('Search history',textInput('historyQuery',state.historyQuery,'Reference or description'))+
      field('Operation',select('historyType',operations,state.historyType))+field('Status',select('historyStatus',['All statuses','Completed','Open','Cancelled'],state.historyStatus))+
      field('From',textInput('historyStart',state.historyDates[0],'','date'))+field('To',textInput('historyEnd',state.historyDates[1],'','date'))+button(state.historyDetail?'Hide details':'Details','history-detail','', '',!chosen))+
      table([button('Date / time '+(state.historySort==='asc'?'↑':'↓'),'history-sort'),'Operation','Reference','Description','Status'],
        historyRows.map(o=>row([esc(o.time),esc(o.type),esc(o.id),esc(o.text),badge(o.status,o.status==='Completed'?'good':'warn')],'tabindex="0" data-pick="history-id" data-id="'+o.id+'" class="'+(chosen===o?'selected':'')+'"'))))+
    (chosen&&state.historyDetail?panel('Selected operation',details([['Reference',chosen.id],['Snapshot',chosen.snapshot],['Parser / configuration','Demo Parser 2.4 / Rules 08'],['Original location',chosen.path||'—'],['Records',chosen.counts.map((n,i)=>n+' '+['documents','revisions','events'][i]).join(' / ')]])+
      bar(button('Compare snapshots…','compare',chosen.id)+button('Preview recovery…','recover',chosen.id)+button('Export operation detail','history-download',chosen.id))):'')+
    foot('Return to the workflow or review backup and recovery preferences.',button('Backup and recovery','settings-group','Backup and recovery','primary'));
}
function settings(){
  const group=state.setting;
  const inputsFor=names=>join(names.map(name=>{
    const value=state.prefs[name];
    const input=typeof value==='boolean'?check('pref-'+name,'Enabled',value):name==='Default workflow'?select('pref-'+name,['New Search','Update Existing Index'],value):textInput('pref-'+name,value,'',typeof value==='number'?'number':'text');
    return field(name,input);
  }));
  const support=bar(button('Report a problem…','report','','primary')+button('Run health checks','health')+button('Parser maintenance…','maintenance')+button('Track reported issues','support-register'))+
    table(['Report','Type','Area','Status','Linked ticket','Action'],state.support.map(s=>row([esc(s.id),esc(s.type),esc(s.area),badge(s.status,s.status==='Retry checked'?'good':'warn'),esc(s.link||'—'),button('Details','support-detail',s.id)])));
  const panels={
    'General':inputsFor(['Workspace name','Default workflow','Remember draft']),
    'File locations':inputsFor(['Output folder','Support reports','Parser reports','Backup folder'])+note('Source folders are configured in Dashboard. Demonstration paths are labels only.'),
    'AI Support & Maintenance':support,
    'Engine and updates':details([['Engine','Demo 2.4.0'],['Parser profiles','08'],['Last checked','29 November 2026']])+bar(button('Check demo update','maintenance')+button('Run health checks','health')),
    'Backup and recovery':inputsFor(['Backup retention'])+bar(button('Create demo backup','backup')+button('View snapshots','nav','History')+button('Preview recovery…','recover','OP-100')),
    'Advanced':inputsFor(['Compact tables','Show technical details'])+bar(button('Rebuild demo cache','cache')+button('Reset demo workspace…','reset'))
  };
  return heading('Settings','Manage preferences, diagnostics, maintenance and recovery.')+
    '<div class="settings">'+panel('', '<nav aria-label="Settings groups" class="stack">'+join(groups.map(g=>'<button data-act="settings-group" data-val="'+esc(g)+'" aria-pressed="'+(group===g)+'">'+esc(g)+'</button>'))+'</nav>')+panel(group,panels[group])+'</div>'+
    foot(group==='AI Support & Maintenance'?'Report and investigate a problem using demonstration evidence.':'Changes apply in this browser session.',button(group==='AI Support & Maintenance'?'Report a problem…':'Save preferences',group==='AI Support & Maintenance'?'report':'preferences','','primary'));
}
function dialogButtons(items){return '<div class="dialog-controls">'+button('Cancel','close')+items+'</div>';}
function dialogFrame(title,body,actions=''){
  return '<div class="heading"><h2 id="dialog-title">'+esc(title)+'</h2>'+button('Close','close')+'</div>'+body+(actions?dialogButtons(actions):'');
}
function renderDialog(){
  const d=dialog;
  const box=$('#dialog');
  if(d.kind==='wizard'){box.innerHTML=wizard(d);return;}
  const renderers={
    folders:()=>{
      const options=sampleSources.filter(s=>!state.sources.some(x=>x.id===s.id));
      return dialogFrame('Select source folders',note('Folder picker demonstration. Choose sample locations. No device files are opened.')+
        details([['Location','This PC / Demo Registers'],['Selection','Multiple folders']])+
        table(['Select','Folder','Project','Main group'],options.map(s=>row([check('folder-'+s.id,'Select',false),esc(s.path),esc(s.project),esc(s.group)])))+
        field('Demo custom path (optional)',textInput('customFolder','','D:\\Demo Registers\\New work'))+
        '<div class="pair">'+field('Project',select('folderProject',projectList.map(p=>[p.id,p.id+' · '+p.name]),'3291'))+field('Main group',select('folderGroup',['METHODS','TECH'],'METHODS'))+'</div>',button('Add selected folders','add-folders','','primary'));
    },
    existing:()=>dialogFrame('Approved index preview',note('Reference snapshot IDX-028 · demonstration data')+ htmlWorkbook('INDEX',baselineDocs(),outputColumns(),false)),
    'bulk-class':()=>dialogFrame(d.mode==='assign'?'Assign a verified value':'Accept selected blanks',note(state.classChoice.size+' selected rows in '+activeField().name)+
      (d.mode==='assign'?field('Verified value',textInput('assignedValue')):'')+field('Reason',textInput('decisionReason','','For example, verified against register')),button('Apply to selected rows','apply-class','','primary')),
    'manage-field':()=>dialogFrame('Manage classification',details([['Classification',activeField().name],['Excel heading',activeField().heading]])+note('Removing a field changes this demo draft and can be undone.'),button('Duplicate','duplicate-field')+button('Remove from draft','remove-field','','danger')),
    lists:()=>dialogFrame('Reusable search lists',listEditor(d),button('Save search list','save-list','','primary')),
    'remove-review':()=>dialogFrame('Remove prior contribution from demo',note(file(d.file).name+' will be left out of the next demo snapshot.')+field('Removal reason',textInput('removalReason')),button('Record removal decision','decision-remove','','danger')),
    'approve':()=>dialogFrame('Approve demonstration snapshot',note('This action saves only the sample index in this browser session.')+details([
      ['Accepted',count(reviewEntries(),f=>reviewDecision(f)==='Accepted')],['Deferred',count(reviewEntries(),f=>reviewDecision(f)==='Deferred')],['Removed',count(reviewEntries(),f=>reviewDecision(f)==='Removed')]
    ]),button('Approve demonstration','approve','','primary')),
    'manual-issue':()=>dialogFrame('Report an extraction issue',
      '<div class="pair">'+field('Workbook',select('issueFile',fileList.filter(f=>f.status!=='Superseded').map(f=>[f.id,f.name]),state.reviewFile))+field('Worksheet',textInput('issueSheet'))+
      field('Source location',textInput('issueLocation','','Cell or row range'))+field('Issue type',textInput('issueType'))+
      field('Expected',textInput('issueExpected'))+field('Actual',textInput('issueActual'))+'</div>',button('Add issue','add-issue','','primary')),
    'parser-report':()=>dialogFrame('Prepare parser report',details([['Issue',d.id],['Source',file(state.issues.find(e=>e.id===d.id).file).name],['Destination',state.prefs['Parser reports']],['Included evidence','Demo worksheet, source location, expected and actual values']])+note('The issue remains open until a retry checks the affected data.'),button('Prepare demo report','make-parser-report','','primary')),
    'choose-workbook':()=>dialogFrame('Choose existing workbook',note('Choose a sample to preview compatibility and backup handling.')+field('Demo workbook',select('existingWorkbook',['NMDC_Index_028.xlsx','Legacy.xlsm'],state.chosenWorkbook||'NMDC_Index_028.xlsx'))+
      table(['Managed tables','User content','Delivery'],[row(['INDEX, REVISION HISTORY, TRANSACTION HISTORY','Document-level remarks retained by identity','Versioned XLSX demonstration'])]),button('Use demo workbook','use-workbook','','primary')),
    'delivery-details':()=>dialogFrame('Delivery details',table(['File','Snapshot','Documents','Folder'],state.delivery.map(item=>row([esc(item.name),esc(item.snapshot),item.docs,esc(item.path)])))+note('Use Download XLSX to open a local copy in Excel.')),
    compare:()=>{
      const pinned=state.history.find(o=>o.id===d.id);
      const others=state.history.filter(o=>o.snapshot!==pinned.snapshot);
      const compare=others.find(o=>o.id===d.other)||others[0];
      return dialogFrame('Compare snapshots',details([['Selected',pinned.snapshot],['Compare with',compare?.snapshot||'No other snapshot']])+
        (compare?field('Comparison operation',select('compareOther',others.map(o=>[o.id,o.snapshot+' · '+o.id]),compare.id))+
          table(['Measure',compare.snapshot,pinned.snapshot,'Change'],['Documents','Revisions','Transactions'].map((name,i)=>row([name,compare.counts[i],pinned.counts[i],pinned.counts[i]-compare.counts[i]]))):''));
    },
    recover:()=>{const op=state.history.find(o=>o.id===d.id);return dialogFrame('Preview demo recovery',details([['Source operation',op.id],['Snapshot',op.snapshot],['Saved counts',op.counts.join(' / ')],['Configuration','Demo Parser 2.4 / Rules 08']])+note('Record a new recovery version and retain earlier operations.'),button('Record demo recovery','confirm-recover',d.id,'primary'));},
    report:()=>dialogFrame('Report a problem',steps(['Describe','Evidence','AI report','Handoff'],d.preview?1:0,d.preview?1:0,'report-stage')+details([['Screen',d.area],['Workflow',state.mode],['Build','Reconstructed browser mockup']])+
      (d.preview?table(['Evidence','Report preview'],[row(['Type',esc(d.type)]),row(['Expected',esc(d.expected)]),row(['Actual',esc(d.actual)]),row(['Diagnostics',d.includeLogs?'Synthetic page context and demonstration build only':'Summary only'])])+note('The report stays in the demo register. You can export a local text copy.') :
      field('Type',select('reportType',['Bug','Extraction','Classification','Excel','Performance','UX','Requirement'],'Bug'))+
      field('Expected behavior','<textarea name="reportExpected"></textarea>')+field('What happened','<textarea name="reportActual"></textarea>')+check('reportLogs','Include synthetic diagnostics',true)),
      d.preview?button('Edit report','edit-report')+button('Save demo report','save-report','','primary'):button('Preview evidence','preview-report','','primary')),
    'support-detail':()=>{
      const item=state.support.find(s=>s.id===d.id);
      return dialogFrame('Support report '+item.id,details([['Type',item.type],['Area',item.area],['Expected',item.expected||'—'],['Actual',item.text],['Status',item.status],['Linked ticket',item.link||'—'],['Report location',item.path||state.prefs['Support reports']]]),
        button('Download report','support-download',item.id)+button('Parser maintenance…','maintenance',item.id));
    },
    health:()=>dialogFrame('Demonstration health checks',table(['Check','Result','Scope'],[['Source permissions','Sample only','Read-only folder selection'],['Snapshot integrity','Sample only',state.approved?.id||'IDX-028'],['Parser','Sample only','Demo profile and row evidence'],['Output / storage','Sample only','Local browser download']].map(r=>row(r.map(esc))))),
    maintenance:()=>dialogFrame('Parser maintenance',
      note('Demonstration of report → investigation → tested fix → install → retry → verification.')+
      details([['Issue',d.id||'SUP-0001'],['Suggested remedy','Map merged column headings in a dedicated parser profile'],['Update','Sample profile 09 · simulated compatibility evidence'],['Data','Synthetic worksheet structure only']])+
      table(['Check','Demonstration evidence'],[row(['Regression','Old sample structure and new merged variant']),row(['Package','Demo fixture with compatibility and rollback notes']),row(['Verification','Retry reports recovered and remaining issue counts'])]),button('Record demo update and retry','maintenance-retry',d.id||'SUP-0001','primary')),
    reset:()=>dialogFrame('Reset demonstration workspace',note('Restore the starting sample selections for this page. A demo recovery entry records the reset.'),button('Reset demo workspace','confirm-reset','','danger'))
  };
  box.innerHTML=renderers[d.kind]();
}
function sampleControl(f){
  const source=field('Input field',select('wizard-source',inputs,f.source||'Title'));
  const list=field('Reusable search list',select('wizard-list',state.lists.map(l=>[l.id,l.name]),f.list||state.lists[0]?.id))+
    '<div class="inline">'+join(inputs.map((name,i)=>check('match-'+i,name,(f.match||['Title']).includes(name))))+'</div>';
  return ({
    'Search list':()=>list+note('Case-insensitive whole-phrase aliases. Multiple verified values share one Excel cell.'),
    'Conditional rules':()=>ruleEditor(f),
    'Pattern extraction':()=>source+field('Saved pattern',select('wizard-pattern',['Numeric code','Diameter','Revision code'],f.pattern||'Numeric code')),
    'Direct extracted field':()=>source,
    'Derived value':()=>source+field('Transformation',select('wizard-derive',['Uppercase','Year','Month','Prefix'],f.derive||'Uppercase')),
    'Manual verified values':()=>note('Use the results grid to assign verified values individually or in bulk.'),
    'Combined methods':()=>list+ruleEditor(f)
  })[f.method]();
}
function ruleEditor(f){
  const rules=f.rules||[];
  const selected=rules[dialog.rule];
  const d=classificationDocs();
  const ruleRows=rules.map((r,i)=>row([
    '<input type="checkbox" aria-label="Enable rule '+(i+1)+'" data-act="rule-enable" data-val="'+i+'" '+(r.enabled?'checked':'')+'>',
    button(r.value||'Untitled rule','rule-select',i,dialog.rule===i?'primary':''),r.conditions.reduce((n,c)=>n+terms(c.terms).length,0),count(d,x=>ruleMatches(x,r)),
    button('↑','rule-move',i+'|-1','',i===0)+button('↓','rule-move',i+'|1','',i===rules.length-1)
  ]));
  return bar(button('Add rule','rule-add')+field('Conflicts',select('wizard-priority',['Flag conflicts','First matching rule'],f.priority||'Flag conflicts')))+
    table(['Enabled','Assigned value','Terms','Matches','Priority'],ruleRows)+
    (selected?'<div class="pair">'+field('Assigned value',textInput('rule-value',selected.value))+field('Join conditions',select('rule-logic',['AND','OR'],selected.logic))+'</div>'+
    join(selected.conditions.map((c,i)=>'<div class="condition">'+field('Field',select('condition-field-'+i,inputs,c.field))+field('Operator',select('condition-op-'+i,operators,c.op))+
      field('Terms','<textarea rows="2" name="condition-terms-'+i+'">'+esc(c.terms)+'</textarea>')+button('Remove','condition-remove',i,'',selected.conditions.length===1)+'</div>'+
      '<div class="chips" aria-label="Terms in condition '+(i+1)+'">'+join(terms(c.terms).map(t=>'<span>'+esc(t)+'</span>'))+'</div>'))+
    bar(button('Add condition','condition-add')+button('Remove rule','rule-remove','','danger')+button('Refresh match counts','rule-refresh')):'');
}
function wizard(d){
  const f=d.f;
  const visible=classificationDocs();
  const outputs=visible.map(doc=>({doc,before:d.original?classify(doc,d.original):{value:'',status:'New field'},after:classify(doc,f,state.lists,d.edited?{}:state.manual)}));
  const stages=[
    ()=>field('Classification name',textInput('wizard-name',f.name,'For example, Vessel Name'))+field('Relationship',select('wizard-kind',d.original?.kind==='Hierarchy'?['Hierarchy']:['Independent','Hierarchy'],f.kind))+ (f.kind==='Hierarchy'?field('After this hierarchy level',select('wizard-parent',['Subcategory','Category','Discipline','Main group'],f.parent||'Subcategory')):''),
    ()=>field('Detection method',select('wizard-method',methods,f.method))+table(['Method','Use'],methods.map((m,i)=>row([esc(m),['Recognize official values and aliases','Match one or more conditions','Extract a pattern from a field','Copy a field already extracted','Transform a reliable source value','Assign checked values in the grid','Constrain a search list by rules'][i]]))),
    ()=>sampleControl(f),
    ()=>field('Completeness',select('wizard-required',['Always required','Conditional','Optional'],f.required))+
      (f.required==='Conditional'?'<div class="condition">'+field('Applies when',select('wizard-appField',inputs,f.appField||'Category'))+field('Operator',select('wizard-appOp',operators,f.appOp||'Equals any'))+field('Values',textInput('wizard-appTerms',f.appTerms||''))+'</div>':'')+
      field('Excel blank representation',select('wizard-blank',['Empty','N/A','Dash'],f.blank||'Empty')),
    ()=>metrics([[outputs.length,'in scope'],[count(outputs,x=>x.before.value!==x.after.value),'changed'],[count(outputs,x=>blocking(x.after)),'blocking']])+
      table(['Project / document','Title','Before','Proposed','Decision'],outputs.map(x=>row([esc(x.doc.project+' / '+x.doc.num),esc(x.doc.title),esc(x.before.value||'—'),esc(x.after.value||'—'),badge(x.after.status,blocking(x.after)?'bad':'')]))),
    ()=>field('Excel heading',textInput('wizard-heading',f.heading||f.name))+check('wizard-output','Include as a dynamic Excel column',f.output)+
      (d.original?.kind==='Hierarchy'?note('Built-in hierarchy fields remain available in the export profile.'):'')+
      table(['Output heading','Sample value'],outputs.slice(0,3).map(x=>row([esc(f.heading||f.name),esc(x.after.value||'—')])))
  ];
  return dialogFrame(d.original?'Edit '+d.original.name:'Add classification',steps(wizardSteps,d.step,d.max,'wizard-stage')+(d.error?note(d.error,'warn'):'')+stages[d.step](),
    button('Back','wizard-back','','',d.step===0)+button(d.step===5?'Save classification':'Next','wizard-next','','primary'));
}
function listEditor(d){
  const current=d.item;
  return bar(field('List',select('listPick',state.lists.map(x=>[x.id,x.name]),current.id))+button('New list','list-new')+button('Duplicate','list-duplicate'))+
    field('List name',textInput('list-name',current.name))+
    field('Official name and aliases','<textarea rows="6" name="list-values" placeholder="Official name followed by alias columns">'+esc(current.values.map(([name,aliases])=>name+'\t'+aliases).join('\n'))+'</textarea>')+
    '<p class="muted">Paste Excel columns or use a CSV file. Put one official name on each row and separate aliases with semicolons.</p>'+
    field('Import CSV or tab-separated text','<input type="file" name="list-import" accept=".csv,.tsv,.txt">')+
    (d.importPreview?table(['Official name','Aliases'],d.importPreview.map(([n,a])=>row([esc(n),esc(a)]))):'')+(d.error?note(d.error,'warn'):'');
}
const readControl=(name,root=$('#dialog'))=>root.querySelector('[name="'+CSS.escape(name)+'"]');
const val=(name,root)=>readControl(name,root)?.value||'';
const checked=(name,root)=>!!readControl(name,root)?.checked;
function captureWizard(){
  const d=dialog, f=d.f;
  for(const key of ['name','kind','parent','method','source','list','pattern','derive','priority','required','appField','appOp','appTerms','blank','heading']){
    const control=readControl('wizard-'+key);
    if(control)f[key]=control.value.trim();
  }
  if(readControl('wizard-output'))f.output=checked('wizard-output');
  if(readControl('match-0'))f.match=inputs.filter((_,i)=>checked('match-'+i));
  const rule=f.rules?.[d.rule];
  if(rule&&readControl('rule-value')){
    rule.value=val('rule-value').trim();
    rule.logic=val('rule-logic');
    rule.conditions=rule.conditions.map((condition,i)=>({
      ...condition,field:val('condition-field-'+i),op:val('condition-op-'+i),terms:val('condition-terms-'+i)
    }));
  }
}
function wizardError(f,step){
  if(step===0&&!f.name)return 'Enter a classification name.';
  if(step===0&&state.fields.some(x=>x.id!==f.id&&lower(x.name)===lower(f.name)))return 'Choose a unique classification name.';
  if(step===2&&['Search list','Combined methods'].includes(f.method)&&!(f.match||['Title']).length)return 'Choose at least one input field.';
  if(step===2&&['Conditional rules','Combined methods'].includes(f.method)&&(!(f.rules||[]).some(r=>r.enabled)||f.rules.some(r=>r.enabled&&(!r.value||r.conditions.some(c=>!terms(c.terms).length)))))return 'Provide a value and terms for every enabled rule.';
  if(step===3&&f.required==='Conditional'&&!terms(f.appTerms).length)return 'Enter when this classification is required.';
  if(step===5&&f.output&&(!f.heading||[...coreColumns,...state.fields.filter(x=>x.id!==f.id&&x.output).map(x=>x.heading)].some(x=>lower(x)===lower(f.heading))))return 'Enter a unique Excel heading.';
  return '';
}
function openWizard(original){
  const f=original?clone(original):{id:'field-'+Date.now(),name:'',heading:'',kind:'Independent',method:'Search list',output:true,list:state.lists[0].id,match:['Title'],required:'Optional'};
  modal('wizard',{f,original:original&&clone(original),step:0,max:0,rule:0,edited:false});
}
function invalidate(keepDecisions=false){
  state.saved=false;
  state.approved=null;
  state.delivery=[];
  state.resultStep=0;
  state.resultMax=0;
  state.stage=Math.min(state.stage,3);
  if(!keepDecisions)state.reviews={};
}
function invalidateFiles(){
  state.processing=null;
  state.processed=false;
  state.stage=Math.min(1,state.stage);
  invalidate();
}
function setDecision(f,value,reason=''){
  if(!f) return;
  if(value==='Accepted'&&(!approvalEligible(f)||!previewFiles().some(x=>x.id===f.id)))return;
  state.reviews[f.id]={decision:value,reason};
  invalidate(true);
}
function selectedReview(){return reviewEntries().find(f=>f.id===state.reviewFile)||reviewEntries()[0];}
function pickGrid(key,id,event){
  const picked=state.focus[key], rows=gridRows(key).map(r=>r.id);
  if(event.shiftKey&&rows.includes(state.anchor[key])){
    const bounds=[rows.indexOf(state.anchor[key]),rows.indexOf(id)].sort((a,b)=>a-b);
    if(!event.ctrlKey&&!event.metaKey)picked.clear();
    rows.slice(bounds[0],bounds[1]+1).forEach(x=>picked.add(x));
  }else if(event.ctrlKey||event.metaKey){
    if(picked.has(id))picked.delete(id);else picked.add(id);
    state.anchor[key]=id;
  }else{
    picked.clear();picked.add(id);state.anchor[key]=id;
  }
  render();
  $('[data-grid="'+key+'"][data-row="'+id+'"]')?.focus({preventScroll:true});
}
function gridUpdate(key,change){
  state.undo={key,rows:clone(state[key])};
  change();
  if(key==='files')invalidateFiles();
  if(key==='sources'&&state.files.length){
    state.files=[];
    state.focus.files.clear();
    invalidateFiles();
    state.stage=0;
  }
  render();
}
function classUndo(){
  state.classUndo={fields:clone(state.fields),manual:clone(state.manual),cols:clone(state.cols)};
}
function parseList(text){
  const values=[];
  for(const line of text.split(/\r?\n/).filter(x=>x.trim())){
    const cells=line.includes('\t')?line.split('\t'):Array.from(line.matchAll(/(?:^|,)(?:"((?:[^"]|"")*)"|([^,]*))/g),m=>(m[1]??m[2]).replace(/""/g,'"'));
    const name=cells.shift()?.trim();
    if(name&&!(lower(name)==='official name'&&!values.length))values.push([name,cells.map(x=>x.trim()).filter(Boolean).join('; ')]);
  }
  return values;
}
function downloadFile(name,content,type){
  const url=URL.createObjectURL(new Blob([content],{type}));
  const a=document.createElement('a');
  a.href=url;a.download=name;a.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function approvalDocs(){
  const approved=[];
  for(const f of reviewEntries()){
    const decision=reviewDecision(f);
    if(decision==='Accepted')approved.push(...classificationDocs().filter(d=>d.file===f.id));
    if(decision==='Deferred'&&state.mode==='Update')approved.push(...documents.filter(d=>d.file===f.id&&baselineDocIds.includes(d.id)).map(d=>['D01','D02','D05','D08'].includes(d.id)?{...d,revs:d.revs.slice(-1)}:d));
  }
  return approved;
}
const actions={
  nav:v=>go(v),
  next:v=>go(v,true),
  workflow:v=>go(pages[Number(v)]),
  collapse:()=>{collapsed=!collapsed;render();$('[data-act=collapse]').focus();},
  close:()=>closeModal(),
  mode:v=>{
    state.mode=v;
    state.sources=v==='Update'?clone(sampleSources.slice(0,4)):[];
    state.files=[];state.stage=0;state.portfolio='Approved';state.focus.sources.clear();state.focus.files.clear();state.undo=null;
    invalidateFiles();render();
  },
  folders:()=>modal('folders'),
  existing:()=>modal('existing'),
  portfolio:v=>{state.portfolio=v;render();},
  projects:()=>{state.showProjects=!state.showProjects;render();},
  'add-folders':()=>{
    const added=sampleSources.filter(s=>checked('folder-'+s.id)).map(x=>clone(x));
    const custom=val('customFolder').trim();
    if(custom&&[...state.sources,...added].some(s=>lower(s.path)===lower(custom))){announce('That folder is already in the draft.');return;}
    if(custom)added.push({id:'S-'+Date.now(),project:val('folderProject'),group:val('folderGroup'),path:custom,status:'Demo path',on:true});
    if(!added.length){announce('Select a sample folder or enter a demonstration path.');return;}
    closeModal();gridUpdate('sources',()=>state.sources.push(...added));
  },
  discover:()=>{
    const ids=state.sources.filter(s=>s.on).map(s=>s.id);
    if(!ids.length)return;
    state.files=clone(fileList.filter(f=>ids.includes(f.source)));
    state.focus.files.clear();state.undo=null;invalidateFiles();go('Files',true);
  },
  sort:v=>{
    const [key,k]=v.split('|'), prev=state.sort[key];
    state.sort[key]={field:k,dir:prev?.field===k?-prev.dir:1};render();
  },
  'grid-check':(v,e)=>{
    const [key,id]=v.split('|'), ids=gridRows(key).map(r=>r.id), anchor=state.checkAnchor[key], next=e.target.checked;
    const range=e.shiftKey&&ids.includes(anchor)?[ids.indexOf(anchor),ids.indexOf(id)].sort((a,b)=>a-b):[ids.indexOf(id),ids.indexOf(id)];
    state.checkAnchor[key]=id;
    gridUpdate(key,()=>gridRows(key).slice(range[0],range[1]+1).filter(r=>!r.excluded&&r.status!=='Superseded').forEach(r=>{r.on=next;}));
    $('[data-val="'+v+'"]')?.focus({preventScroll:true});
  },
  'check-all':(key,e)=>gridUpdate(key,()=>gridRows(key).filter(r=>!r.excluded&&r.status!=='Superseded').forEach(r=>{r.on=e.target.checked;})),
  invert:key=>gridUpdate(key,()=>gridRows(key).filter(r=>!r.excluded&&r.status!=='Superseded').forEach(r=>{r.on=!r.on;})),
  clear:key=>gridUpdate(key,()=>gridRows(key).forEach(r=>{r.on=false;})),
  exclude:key=>{
    if(!state.focus[key].size)return;
    gridUpdate(key,()=>{
      if(key==='sources')state.sources=state.sources.filter(r=>!state.focus[key].has(r.id));
      else state.files.filter(r=>state.focus[key].has(r.id)&&r.status!=='Superseded').forEach(r=>{r.on=false;r.excluded=true;});
      state.focus[key].clear();
    });
  },
  undo:key=>{
    if(state.undo?.key!==key)return;
    state[key]=state.undo.rows;state.undo=null;state.focus[key].clear();
    if(key==='files')invalidateFiles();
    render();
  },
  process:()=>{
    const queue=previewFiles();
    if(!queue.length||state.processing)return;
    invalidateFiles();
    const job={total:queue.length,done:0,label:'Checking source inventory'};
    state.processing=job;render();
    function advance(){
      if(state.processing!==job)return;
      const f=queue[job.done++];
      job.label=f.status==='Unchanged'&&state.mode==='Update'?'Reused '+f.name:'Checked '+f.name;
      if(job.done===job.total){
        state.processing=null;state.processed=true;state.stage=Math.max(1,state.stage);
        history(state.mode,'Processed '+job.total+' selected demo registers');
        if(page==='Files')render();
        announce('Processing complete. Review classifications next.');
        return;
      }
      if(page==='Files')render();
      setTimeout(advance,135);
    }
    setTimeout(advance,200);
  },
  'cancel-process':()=>{state.processing=null;history('Processing','Cancelled the demonstration run','Cancelled');render();},
  'review-issues':()=>{state.reviewTab='Extraction issues';go('Review');},
  'review-tab':v=>{state.reviewTab=v;render();},
  field:v=>{state.activeField=v;state.classChoice.clear();render();},
  'class-tab':v=>{state.classTab=v;state.classChoice.clear();render();},
  'class-check':(v,e)=>{if(e.target.checked)state.classChoice.add(v);else state.classChoice.delete(v);render();$('[data-act=class-check][data-val="'+v+'"]')?.focus();},
  'class-all':(_v,e)=>{
    const rows=classRows(activeField()).filter(d=>state.classTab!=='Blank review'||needsDecision(d.result)||d.result.status==='Valid blank');
    rows.forEach(d=>{if(e.target.checked)state.classChoice.add(d.id);else state.classChoice.delete(d.id);});render();
  },
  'blank-review':()=>{state.classTab='Blank review';go('Classification');},
  'bulk-class':v=>modal('bulk-class',{mode:v}),
  'apply-class':()=>{
    const f=activeField(), reason=val('decisionReason').trim(), value=val('assignedValue').trim(), assign=dialog.mode==='assign';
    if(!reason||(assign&&!value)){announce('Enter the decision reason and any required value.');return;}
    const ids=[...state.classChoice].filter(id=>assign||(!isRequired(documents.find(d=>d.id===id),f)&&!classify(documents.find(d=>d.id===id),f).value));
    if(!ids.length){announce('Select optional blank rows to accept as blank.');return;}
    classUndo();state.manual[f.id]??={};
    ids.forEach(id=>{state.manual[f.id][id]=assign?{value,reason}:{blank:true,reason};});
    invalidate();closeModal();render();announce(ids.length+' classification decisions saved in the draft.');
  },
  'reopen-class':()=>{
    classUndo();const f=activeField();
    for(const id of state.classChoice)if(state.manual[f.id])delete state.manual[f.id][id];
    invalidate();render();
  },
  'undo-class':()=>{
    if(!state.classUndo)return;
    Object.assign(state,state.classUndo);state.classUndo=null;invalidate();render();
  },
  'manage-field':()=>modal('manage-field'),
  'duplicate-field':()=>{
    const original=activeField(), copy=clone(original);
    copy.id='field-'+Date.now();
    let n=2;
    while(state.fields.some(f=>f.name===original.name+' '+n||f.heading===original.heading+' '+n))n++;
    copy.name+=' '+n;copy.heading+=' '+n;
    classUndo();state.fields.push(copy);if(copy.output)state.cols.push(copy.id);state.activeField=copy.id;state.classChoice.clear();
    invalidate();closeModal();render();
  },
  'remove-field':()=>{
    const f=activeField();
    if(f.kind!=='Independent')return;
    classUndo();state.fields=state.fields.filter(x=>x.id!==f.id);state.cols=state.cols.filter(x=>x!==f.id);delete state.manual[f.id];state.activeField=state.fields[0].id;
    invalidate();closeModal();render();
  },
  'wizard-new':()=>openWizard(),
  'wizard-edit':()=>openWizard(activeField()),
  'wizard-stage':v=>{captureWizard();dialog.step=Number(v);dialog.error='';renderDialog();},
  'wizard-back':()=>{captureWizard();dialog.step--;dialog.error='';renderDialog();},
  'wizard-next':()=>{
    captureWizard();const d=dialog, f=d.f;
    d.error=wizardError(f,d.step);
    if(d.error){renderDialog();return;}
    if(d.step<5){d.step++;d.max=Math.max(d.max,d.step);renderDialog();return;}
    if((d.error=[0,2,3,5].map(step=>wizardError(f,step)).find(Boolean))){renderDialog();return;}
    classUndo();
    const pos=state.fields.findIndex(x=>x.id===f.id);
    const changed=!d.original||JSON.stringify(f)!==JSON.stringify(d.original);
    if(pos>=0)state.fields[pos]=f;else state.fields.push(f);
    if(f.output&&!state.cols.includes(f.id)&&(!d.original||!d.original.output))state.cols.push(f.id);
    if(!f.output)state.cols=state.cols.filter(x=>x!==f.id);
    if(changed){delete state.manual[f.id];invalidate();history('Classification','Saved '+f.name+' in the demo draft');}
    state.activeField=f.id;state.classChoice.clear();state.classTab='Results';closeModal();render();
  },
  'rule-enable':(v,e)=>{captureWizard();dialog.f.rules[Number(v)].enabled=e.target.checked;renderDialog();},
  'rule-select':v=>{captureWizard();dialog.rule=Number(v);renderDialog();},
  'rule-add':()=>{captureWizard();dialog.f.rules??=[];dialog.f.rules.push({value:'',enabled:true,logic:'AND',conditions:[{field:'Title',op:'Contains ANY',terms:''}]});dialog.rule=dialog.f.rules.length-1;renderDialog();},
  'rule-remove':()=>{captureWizard();dialog.f.rules.splice(dialog.rule,1);dialog.rule=Math.max(0,dialog.rule-1);renderDialog();},
  'rule-move':v=>{
    captureWizard();const [i,m]=v.split('|').map(Number),rs=dialog.f.rules;
    [rs[i],rs[i+m]]=[rs[i+m],rs[i]];dialog.rule=i+m;renderDialog();
  },
  'condition-add':()=>{captureWizard();dialog.f.rules[dialog.rule].conditions.push({field:'Title',op:'Contains ANY',terms:''});renderDialog();},
  'condition-remove':v=>{captureWizard();dialog.f.rules[dialog.rule].conditions.splice(Number(v),1);renderDialog();},
  'rule-refresh':()=>{captureWizard();renderDialog();},
  lists:()=>modal('lists',{item:clone(state.lists[0])}),
  'list-new':()=>{dialog.item={id:'L-'+Date.now(),name:'',values:[]};dialog.error='';dialog.importPreview=null;renderDialog();},
  'list-duplicate':()=>{dialog.item={id:'L-'+Date.now(),name:val('list-name')+' copy',values:parseList(val('list-values'))};dialog.error='';dialog.importPreview=null;renderDialog();},
  'save-list':()=>{
    const item={id:dialog.item.id,name:val('list-name').trim(),values:parseList(val('list-values'))}, aliases=new Map();
    dialog.item=item;
    if(!item.name||!item.values.length){dialog.error='Provide a list name and at least one official value.';renderDialog();return;}
    if(state.lists.some(x=>x.id!==item.id&&lower(x.name)===lower(item.name))){dialog.error='Choose a unique list name.';renderDialog();return;}
    for(const [name,raw] of item.values){
      for(const alias of [name,...terms(raw)]){
        const key=lower(alias);
        if(aliases.has(key)&&aliases.get(key)!==name){dialog.error='Alias appears under more than one official value: '+alias;renderDialog();return;}
        aliases.set(key,name);
      }
    }
    const i=state.lists.findIndex(x=>x.id===item.id);
    if(i>=0)state.lists[i]=item;else state.lists.push(item);
    for(const f of state.fields.filter(f=>f.list===item.id))delete state.manual[f.id];
    invalidate();history('Classification','Saved search list '+item.name);closeModal();render();announce('Search list saved in the demo draft.');
  }
};
Object.assign(actions,{
  'review-file':v=>{state.reviewFile=v;render();},
  decision:v=>{setDecision(selectedReview(),v);render();},
  'remove-review':()=>{const f=selectedReview();if(f?.old&&state.mode==='Update')modal('remove-review',{file:f.id});},
  'decision-remove':()=>{
    const reason=val('removalReason').trim();
    if(!reason){announce('Enter the reason for removing the prior contribution.');return;}
    setDecision(file(dialog.file),'Removed',reason);closeModal();render();
  },
  'accept-bulk':()=>{
    for(const f of reviewEntries())if(reviewDecision(f)==='Pending'&&approvalEligible(f))setDecision(f,'Accepted');
    render();
  },
  'defer-exceptions':()=>{
    for(const f of reviewEntries())if(reviewDecision(f)==='Pending'&&!approvalEligible(f))setDecision(f,'Deferred',refFor(f));
    render();
  },
  'save-decisions':()=>{state.saved=true;history('Review','Saved selections for the current demo run');render();},
  'approve-dialog':()=>modal('approve'),
  approve:()=>{
    if(!state.processed||!state.saved||reviewEntries().some(f=>reviewDecision(f)==='Pending'))return;
    const docs=approvalDocs(), revs=docs.reduce((a,d)=>a+d.revs.length,0);
    const id='IDX-'+String((state.snapshotNumber||28)+1).padStart(3,'0');
    state.snapshotNumber=(state.snapshotNumber||28)+1;
    state.approved={id,docs:clone(docs),fields:clone(state.fields),lists:clone(state.lists),manual:clone(state.manual),counts:[docs.length,revs,revs+docs.length]};
    history('Approval','Created demonstration snapshot '+id);
    closeModal();render();announce('Demo snapshot '+id+' is ready for Excel.');
  },
  'manual-issue':()=>modal('manual-issue'),
  'add-issue':()=>{
    const fields=['issueSheet','issueLocation','issueType','issueExpected','issueActual'].map(k=>val(k).trim());
    if(fields.slice(1).some(x=>!x)){announce('Provide the issue type, location, expected behavior and actual behavior.');return;}
    state.issues.push({id:'E-'+String(state.issues.length+1).padStart(2,'0'),file:val('issueFile'),sheet:fields[0],location:fields[1],type:fields[2],expected:fields[3],actual:fields[4],impact:'Unknown',status:'Open'});
    invalidate();closeModal();render();
  },
  'parser-report':v=>modal('parser-report',{id:v}),
  'make-parser-report':()=>{
    const item=state.issues.find(e=>e.id===dialog.id);
    const number=String(1+count(state.support,x=>x.type==='Extraction'&&x.issue)).padStart(4,'0');
    const path=state.prefs['Parser reports']+'\\'+number;
    item.status='Report prepared';
    state.support.push({id:'PAR-'+number,type:'Extraction',area:'Review',status:'Reported',text:item.actual,expected:item.expected,link:'#60 / #64',path,issue:item.id});
    history('Support','Prepared parser report PAR-'+number,'Open',path);closeModal();render();
  },
  'retry-issues':()=>{
    const queue=state.issues.filter(e=>e.status==='Report prepared');
    for(const issue of queue){
      issue.status=issue.id==='E-01'?'Recovered':'Open';
      for(const report of state.support.filter(s=>s.issue===issue.id))report.status=issue.status==='Recovered'?'Retry checked':'Still open';
    }
    invalidate();history('Processing','Checked '+queue.length+' reported extraction issues in the demo');render();
    announce(count(queue,e=>e.status==='Recovered')+' recovered · '+count(queue,e=>e.status!=='Recovered')+' remaining.');
  },
  'result-stage':v=>{state.resultStep=Number(v);render();},
  'result-next':v=>{state.resultStep=Number(v);state.resultMax=Math.max(state.resultStep,state.resultMax);render();},
  sheet:v=>{state.sheet=v;render();},
  'view-document':v=>{state.document=v;state.sheet='DOCUMENT EXPLORER';render();},
  'column-check':(v,e)=>{if(e.target.checked)state.cols.push(v);else state.cols=state.cols.filter(x=>x!==v);render();},
  'column-up':v=>shiftColumn(v,-1),
  'column-down':v=>shiftColumn(v,1),
  'choose-workbook':()=>modal('choose-workbook'),
  'use-workbook':()=>{state.chosenWorkbook=val('existingWorkbook');closeModal();render();},
  'delivery-details':()=>modal('delivery-details'),
  generate:()=>{
    if(!state.approved)return;
    const update=state.exportMode!=='Create new workbook';
    if(update&&!state.chosenWorkbook)return;
    const docs=exportDocs(), cap=capacity(docs), base=state.path.trim();
    if(!base||!base.toLowerCase().endsWith('.xlsx')){announce('Enter a demonstration output path ending in .xlsx.');return;}
    if(cap.count>1&&!state.split)return;
    const name=base.split(/[\\/]/).pop().replace(/\.xlsx$/i,'');
    let groupsOfDocs=[['',docs]];
    if(state.split&&cap.count>1){
      const partitions=new Map();
      for(const d of docs){
        const key=d.project+' · '+d.group;
        if(!partitions.has(key))partitions.set(key,[]);
        partitions.get(key).push(d);
      }
      groupsOfDocs=[...partitions];
    }
    const cols=outputColumns();
    const sheets=workbookSheets.filter(s=>s!=='DOCUMENT EXPLORER'||state.explorer);
    const outputName=(group)=>name+(update?'_'+state.approved.id+'_copy':'')+(group?'_'+group.replace(' · ','_'):'')+'.xlsx';
    state.delivery=groupsOfDocs.map(([group,subset])=>{
      const data=sheets.map(sheet=>{
        const [head,rows]=workbookRows(sheet,subset,cols);
        if(update&&sheet==='INDEX'){
          const prior=new Set(baselineDocIds);
          head.push('Owner remarks');
          rows.forEach((r,i)=>r.push(prior.has(subset[i].id)?'Demo note retained for '+subset[i].project+'/'+subset[i].num:''));
        }
        return {name:sheet,head,rows};
      });
      return {name:outputName(group),snapshot:state.approved.id,docs:subset.length,path:base,data};
    });
    if(state.split&&cap.count>1){
      const directory={name:'DIRECTORY',head:['File','Snapshot','Documents','Capacity scenario'],rows:state.delivery.map(p=>[p.name,p.snapshot,p.docs,fmt(state.cap)+' hypothetical transactions'])};
      state.delivery.unshift({name:name+'_directory.xlsx',snapshot:state.approved.id,docs:docs.length,path:base,data:[directory]});
    }
    history('Excel delivery','Generated '+state.delivery.length+' demonstration output files','Completed',base);
    render();announce('Demo workbook ready to download.');
  },
  download:v=>{
    const item=state.delivery[Number(v)];
    if(item)downloadFile(item.name,makeWorkbook(item.data),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  },
  'history-sort':()=>{state.historySort=state.historySort==='desc'?'asc':'desc';render();},
  'history-id':v=>{state.historyId=v;state.historyDetail=true;render();},
  'history-detail':()=>{state.historyDetail=!state.historyDetail;render();},
  compare:v=>modal('compare',{id:v}),
  recover:v=>modal('recover',{id:v}),
  'confirm-recover':v=>{
    const original=state.history.find(o=>o.id===v);
    const id='REC-'+String(count(state.history,x=>x.type==='Recovery')+1).padStart(3,'0');
    history('Recovery','Created '+id+' from '+original.snapshot,'Completed',state.prefs['Backup folder'],id,original.counts);
    closeModal();render();announce('Demo recovery version recorded.');
  },
  'history-download':v=>{
    const o=state.history.find(o=>o.id===v);
    downloadFile(o.id+'.txt',[o.time,o.type,o.text,o.status,o.snapshot,o.path].join('\n'),'text/plain');
  },
  'settings-group':v=>{state.setting=v;go('Settings');},
  support:()=>{state.setting='AI Support & Maintenance';go('Settings');},
  report:()=>modal('report',{area:page}),
  'preview-report':()=>{
    dialog.type=val('reportType');dialog.expected=val('reportExpected').trim();dialog.actual=val('reportActual').trim();dialog.includeLogs=checked('reportLogs');
    if(!dialog.expected||!dialog.actual){announce('Enter the expected and actual behavior.');return;}
    dialog.preview=true;renderDialog();
  },
  'report-stage':v=>{if(v==='0'&&dialog.preview)actions['edit-report']();},
  'edit-report':()=>{
    dialog.preview=false;renderDialog();
    readControl('reportType').value=dialog.type;readControl('reportExpected').value=dialog.expected;readControl('reportActual').value=dialog.actual;readControl('reportLogs').checked=dialog.includeLogs;
  },
  'save-report':()=>{
    if(!dialog.preview)return;
    const id='SUP-'+String(count(state.support,s=>s.id.startsWith('SUP-'))+1).padStart(4,'0');
    const path=state.prefs['Support reports']+'\\'+id;
    state.support.push({id,type:dialog.type,area:dialog.area,status:'Reported',text:dialog.actual,expected:dialog.expected,path});
    history('Support','Saved demo support report '+id,'Open',path);closeModal();actions.support();announce(id+' is available in the support register.');
  },
  'support-register':()=>{const rowButton=$('[data-act=support-detail]');rowButton?.focus();},
  'support-detail':v=>modal('support-detail',{id:v}),
  'support-download':v=>{
    const item=state.support.find(s=>s.id===v);
    downloadFile(item.id+'.txt',[item.id,item.type,item.area,item.status,item.expected,item.text].join('\n'),'text/plain');
  },
  health:()=>modal('health'),
  maintenance:v=>modal('maintenance',{id:v}),
  'maintenance-retry':v=>{
    const item=state.support.find(s=>s.id===v);
    if(item){item.status='Retry checked';item.link||='#64';}
    history('Support','Recorded sample update and retry for '+v);
    closeModal();render();announce('Demo retry recorded. Production verification is separate.');
  },
  preferences:()=>{history('Settings','Saved '+state.setting+' preferences in this session');render();announce('Preferences saved for this demonstration session.');},
  backup:()=>{history('Backup','Recorded a demonstration backup','Completed',state.prefs['Backup folder']);render();announce('Demo backup recorded.');},
  cache:()=>{history('Maintenance','Rebuilt the demonstration cache');render();announce('Demo cache activity recorded.');},
  reset:()=>modal('reset'),
  'confirm-reset':()=>{
    const audit=state.history;
    closeModal();state=initial();state.history=audit;
    history('Recovery','Reset the demo workspace. Earlier operations were retained.');go('Dashboard');
  }
});
function shiftColumn(v,delta){
  const index=state.cols.indexOf(v), next=index+delta;
  if(next<0||next>=state.cols.length)return;
  [state.cols[index],state.cols[next]]=[state.cols[next],state.cols[index]];
  render();
}
document.addEventListener('click',e=>{
  const control=e.target.closest('[data-act]');
  if(control&&actions[control.dataset.act]){
    const {act,val:v}=control.dataset;
    actions[act](v,e);
    return;
  }
  const tr=e.target.closest('[data-row],[data-pick]');
  if(!tr)return;
  if(tr.dataset.grid)pickGrid(tr.dataset.grid,tr.dataset.row,e);
  else actions[tr.dataset.pick](tr.dataset.id,e);
});
document.addEventListener('keydown',e=>{
  const tr=e.target.closest('tr[data-row],tr[data-pick]');
  if(!tr||e.target!==tr)return;
  if(e.key==='Enter'||e.key===' '){
    e.preventDefault();tr.click();return;
  }
  const key=tr.dataset.grid;
  if(!key)return;
  const visible=gridRows(key).map(r=>r.id);
  if(e.key==='Delete'){
    e.preventDefault();
    if(!state.focus[key].has(tr.dataset.row))state.focus[key].add(tr.dataset.row);
    actions.exclude(key);return;
  }
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='a'){
    e.preventDefault();state.focus[key]=new Set(visible);render();
    $('[data-row="'+tr.dataset.row+'"]')?.focus();return;
  }
  if(['ArrowDown','ArrowUp'].includes(e.key)){
    e.preventDefault();
    const i=visible.indexOf(tr.dataset.row)+(e.key==='ArrowDown'?1:-1);
    if(visible[i]){
      state.anchor[key]??=tr.dataset.row;
      pickGrid(key,visible[i],e);
    }
  }
});
document.addEventListener('change',async e=>{
  const {name,value,checked:tick}=e.target;
  if(name?.startsWith('filter-')){
    state.filters[name.slice(7)]=value;render();return;
  }
  if(name?.startsWith('pref-')){
    const key=name.slice(5), prev=state.prefs[key];
    state.prefs[key]=typeof prev==='boolean'?tick:typeof prev==='number'?Math.max(1,Number(value)||1):value;
    return;
  }
  if(['wizard-method','wizard-required','wizard-kind'].includes(name)){
    captureWizard();
    if(['Conditional rules','Combined methods'].includes(dialog.f.method)&&!dialog.f.rules?.length)dialog.f.rules=[clone(newRule)];
    dialog.edited=true;renderDialog();return;
  }
  if(name==='listPick'){dialog.item=clone(state.lists.find(l=>l.id===value));dialog.importPreview=null;dialog.error='';renderDialog();return;}
  if(name==='list-import'&&e.target.files[0]){
    const target=dialog;
    const values=parseList(await e.target.files[0].text());
    if(dialog!==target)return;
    dialog.item={...dialog.item,name:val('list-name'),values};
    dialog.importPreview=values;renderDialog();return;
  }
  if(name==='compareOther'){dialog.other=value;renderDialog();return;}
  const setters={
    classProject:()=>{state.classProject=value;state.classChoice.clear();},
    reviewFilter:()=>state.reviewFilter=value,
    cap:()=>{state.cap=Number(value);state.split=false;},
    split:()=>state.split=tick,
    explorer:()=>{state.explorer=tick;if(!tick&&state.sheet==='DOCUMENT EXPLORER')state.sheet='INDEX';},
    document:()=>state.document=value,
    exportMode:()=>{state.exportMode=value;state.delivery=[];},
    path:()=>state.path=value,
    historyType:()=>state.historyType=value,
    historyStatus:()=>state.historyStatus=value,
    historyStart:()=>state.historyDates[0]=value,
    historyEnd:()=>state.historyDates[1]=value,
    historyQuery:()=>state.historyQuery=value
  };
  if(setters[name]){
    setters[name]();
    if(name!=='path')render();
  }
});
document.addEventListener('input',e=>{
  const name=e.target.name;
  if(name?.startsWith('wizard-')||name?.startsWith('condition-')||name?.startsWith('rule-')){
    if(dialog?.kind==='wizard')dialog.edited=true;
  }
});
$('#dialog').addEventListener('cancel',e=>{e.preventDefault();closeModal();});
render();
