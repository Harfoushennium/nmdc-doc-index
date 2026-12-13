'use strict';
const pages=['Dashboard','Files','Classification','Review','Results','History','Settings'];
const icons=['◫','▤','⌘','✓','⇩','◷','⚙'];
const projectList=[
  {id:'3291',name:'Offshore Pipeline Installation'},
  {id:'2745',name:'Marine Construction'},
  {id:'3108',name:'Terminal Upgrade'}
];
const sampleSources=[
  {id:'S1',project:'3291',group:'METHODS',path:'D:\\Demo Registers\\3291\\Methods',status:'Available',on:true},
  {id:'S2',project:'3291',group:'TECH',path:'D:\\Demo Registers\\3291\\Technical',status:'Available',on:true},
  {id:'S3',project:'2745',group:'METHODS',path:'D:\\Demo Registers\\2745\\Methods',status:'Available',on:true},
  {id:'S4',project:'2745',group:'TECH',path:'D:\\Demo Registers\\2745\\Technical',status:'Available',on:true},
  {id:'S5',project:'3108',group:'TECH',path:'D:\\Demo Registers\\3108\\Technical',status:'Available',on:true},
  {id:'S6',project:'3108',group:'METHODS',path:'D:\\Demo Registers\\3108\\Methods',status:'Available',on:true}
];
const fileSeeds=[
  ['F01','S1','3291 Methods Register.xlsx','2026-11-27','Changed',2,4,0],
  ['F02','S2','3291 Engineering Deliverables.xlsx','2026-11-26','Unchanged',2,4,0],
  ['F03','S3','2745 Marine Methods.xlsx','2026-11-25','Changed',1,1,0],
  ['F04','S4','2745 Technical Register.xlsx','2026-11-28','New',0,2,1],
  ['F05','S5','3108 Drawing Index.xlsx','2026-11-25','Unchanged',1,2,0],
  ['F06','S6','3108 Installation Methods.xlsx','2026-11-29','New',0,2,0],
  ['F07','S1','3291 Methods Register OLD.xlsx','2026-10-15','Superseded',0,0,0],
  ['F08','S2','3291 Restricted Register.xlsx','2026-11-24','Unreadable',1,null,1]
];
const fileList=fileSeeds.map(([id,source,name,date,status,old,records,issues])=>({id,source,name,date,status,old,records,issues,group:sampleSources.find(s=>s.id===source).group,project:sampleSources.find(s=>s.id===source).project,on:status!=='Superseded'}));
const docSeeds=[
  ['D01','F01','0014','Pipeline installation – Atlas','Marine','Installation','Pipeline','02','01'],
  ['D02','F01','0018','Riser lifting procedure – Ocean Pioneer','Marine','Lifting','Riser','01','00'],
  ['D03','F02','0104','Pipeline route drawing','Engineering','Drawings','Pipeline','03','02'],
  ['D04','F02','0109','Spool support detail','Engineering','Drawings','Spool','01','00'],
  ['D05','F03','0014','Barge mooring plan – NP-01','Marine','Mooring','Mooring','01','00'],
  ['D06','F04','0046','Valve specification','Engineering','Specifications','Valves','00'],
  ['D07','F04','0049','Riser assembly drawing','Engineering','Drawings','Riser','00'],
  ['D08','F05','0006','Terminal layout drawing','Engineering','Drawings','Layout','01','00'],
  ['D09','F06','0031','Spool lift method – Pioneer','Marine','Lifting','Spool','00'],
  ['D10','F06','0032','Flowline survey method','Marine','Survey','Flowline','00'],
  ['D11','F08','0120','Mechanical register drawing','Engineering','Drawings','Mechanical','00']
];
const documents=docSeeds.map(([id,file,num,title,discipline,category,subcategory,...revs])=>{
  const f=fileList.find(x=>x.id===file);
  return {id,file,num,title,discipline,category,subcategory,revs,project:f.project,group:f.group,date:f.date,worksheet:'Deliverables',row:12+Number(id.slice(1)),status:'Issued'};
});
const methods=['Search list','Conditional rules','Pattern extraction','Direct extracted field','Derived value','Manual verified values','Combined methods'];
const wizardSteps=['Define','Detection','Configure','Requirements','Preview & Review','Excel Output'];
const inputs=['Title','Main group','Document number','Project','Discipline','Category','Subcategory','Modified','Status','Source file'];
const operators=['Contains ANY','Contains ALL','Contains NONE','Equals any','Starts with any','Ends with any'];
const groups=['General','File locations','AI Support & Maintenance','Engine and updates','Backup and recovery','Advanced'];
const examples=[
  {id:'E-01',file:'F04',sheet:'Deliverables',location:'C32:H33',type:'Unsupported layout',expected:'Two revision rows',actual:'Merged header prevents mapping',impact:'2 rows',status:'Open'},
  {id:'E-02',file:'F08',sheet:'',location:'Workbook',type:'Unreadable workbook',expected:'Readable register',actual:'Password required',impact:'Unknown',status:'Open'}
];
const newRule={value:'Pipeline',enabled:true,logic:'AND',conditions:[{field:'Title',op:'Contains ANY',terms:'pipeline; flowline; riser; spool'},{field:'Main group',op:'Equals any',terms:'METHODS'},{field:'Title',op:'Contains NONE',terms:'cancelled; superseded'}]};
const defaultFields=[
  {id:'group',name:'Main group',heading:'Main group',kind:'Hierarchy',method:'Direct extracted field',source:'Main group',required:'Always required',output:true},
  {id:'discipline',name:'Discipline',heading:'Discipline',kind:'Hierarchy',method:'Direct extracted field',source:'Discipline',required:'Always required',output:true},
  {id:'category',name:'Category',heading:'Category',kind:'Hierarchy',method:'Direct extracted field',source:'Category',required:'Always required',output:true},
  {id:'subcategory',name:'Subcategory',heading:'Subcategory',kind:'Hierarchy',method:'Direct extracted field',source:'Subcategory',required:'Optional',output:true},
  {id:'vessel',name:'Vessel Name',heading:'Vessel Name',kind:'Independent',method:'Search list',list:'L1',match:['Title','Source file'],required:'Conditional',appField:'Category',appOp:'Equals any',appTerms:'Lifting; Installation',blank:'Empty',output:true}
];
const startLists=[
  {id:'L1',name:'Vessel names',values:[['Atlas','Atlas Barge; AB-01'],['Ocean Pioneer','Pioneer; NP-01']]},
  {id:'L2',name:'Document types',values:[['Drawing','DWG; layout'],['Procedure','method; work instruction']]}
];
const workbookSheets=['INDEX','REVISION HISTORY','TRANSACTION HISTORY','DOCUMENT EXPLORER'];
const coreColumns=['Project','Document number','Title','Revision','Status','Source file','Worksheet','Source row'];
const requiredColumns=coreColumns.filter(x=>x!=='Title'&&x!=='Status');
const startHistory=[
  {id:'OP-104',time:'2026-11-28 14:25',type:'Excel delivery',text:'Issued the previous document index',status:'Completed',snapshot:'IDX-028',path:'D:\\Demo Output\\NMDC_Index_028.xlsx',counts:[7,13,20]},
  {id:'OP-103',time:'2026-11-28 14:10',type:'Update',text:'Approved the November register refresh',status:'Completed',snapshot:'IDX-028',path:'',counts:[7,13,20]},
  {id:'OP-102',time:'2026-11-26 09:15',type:'Classification',text:'Updated vessel aliases',status:'Completed',snapshot:'IDX-027',path:'',counts:[6,12,19]},
  {id:'OP-101',time:'2026-11-25 11:30',type:'Support',text:'Reported a merged-header issue',status:'Open',snapshot:'IDX-027',path:'D:\\Demo Reports\\PARSER_FIX_REPORTS\\0001',counts:[6,12,19]},
  {id:'OP-100',time:'2026-11-24 10:00',type:'Backup',text:'Saved approved snapshot and configuration',status:'Completed',snapshot:'IDX-027',path:'D:\\Demo Backups\\IDX-027',counts:[6,12,19]}
];
