/* Shop Board demo mode: the real board (app.js) on sample jobs, skids, people, safety items and IT devices,
   with no Microsoft sign-in. Opened with ?demo on the live site, or as the packaged single-file demo.
   The floor plans and layout come from board-config.json: embedded in the packaged file, or chosen from
   your computer on the live site (it is never uploaded anywhere, and none of it is in this repository).
   Edits are kept in this browser only. Nothing is sent to SharePoint. */
(function(){
'use strict';
const C=window.SHOPBOARD_CONFIG||{version:'1'};
const AS=window.ASSETS;
const gate=document.getElementById('liveGate');
const DKEY='shopboard-demo-v1',CKEY='shopboard-demo-config';
const LIVE=window.LIVE={parts:{},state:null,demo:true};
let CONFIG=null;

/* ================= small helpers ================= */
function rng(seed){let s=seed>>>0;return()=>{s=(s+0x6D2B79F5)>>>0;let t=s;t=Math.imul(t^t>>>15,t|1);t^=t+Math.imul(t^t>>>7,t|61);return((t^t>>>14)>>>0)/4294967296}}
const iso=d=>d.toISOString().slice(0,10);
const daysAgo=n=>{const d=new Date();d.setDate(d.getDate()-n);return iso(d)};
const daysAhead=n=>daysAgo(-n);
const centre=pts=>{const xs=pts.map(p=>p[0]),ys=pts.map(p=>p[1]);return[(Math.min(...xs)+Math.max(...xs))/2,(Math.min(...ys)+Math.max(...ys))/2]};
let stT=0;function status(msg,bad){const s=document.getElementById('liveStatus');if(!s)return;s.textContent=msg;s.classList.toggle('bad',!!bad);s.hidden=false;clearTimeout(stT);if(!bad)stT=setTimeout(()=>{s.hidden=true},5000)}
function setGate(html){gate.hidden=false;gate.querySelector('.gmsg').innerHTML=html;const b=gate.querySelector('#gSign');if(b)b.hidden=true;const d=gate.querySelector('#gDemo');if(d)d.hidden=true}

/* ================= sample data ================= */
const D='@example.com';
const PEOPLE=[
  ['aaron.b','Aaron B.','admin'],['dana.ruiz','Dana Ruiz','pm'],['marcus.lee','Marcus Lee','pm'],['priya.shah','Priya Shah','pe'],
  ['jordan.patel','Jordan Patel','ee'],['avery.cole','Avery Cole','mfe'],['riley.chen','Riley Chen','prod'],['sam.ortiz','Sam Ortiz','sup'],
  ['taylor.brooks','Taylor Brooks','pa'],['noel.harper','Noel Harper','qc'],['blair.owens','Blair Owens','qc'],
  ['jesse.ramos','Jesse Ramos','tech'],['kai.bennett','Kai Bennett','tech'],['morgan.hayes','Morgan Hayes','safety'],
  ['casey.nguyen','Casey Nguyen','it'],['northwind.contact','Northwind contact','cust','Northwind Data Centers']
];
const PARTS={
  'RK-EH-4813':{desc:'Electrical house, 48\' x 13\'',L:46,W:12.5,est:1450,reqs:[['Switchboard, 4000A','SWBD-4000',1,1],['UPS module, 500 kVA','UPS-500',2,1],['Transformer, 300 kVA','XFMR-300',1,1],['Fire alarm panel','FACP-2',1,0]]},
  'RK-PS-4012':{desc:'Pump skid, 40\' x 12\'',L:38,W:11,est:620,reqs:[['Pump, 50 HP','PMP-50',2,1],['VFD, 60 HP','VFD-60',2,1],['Flow meter','FM-8',1,0]]},
  'RK-CHW-4613':{desc:'Chilled water module, 46\' x 13\'',L:44,W:12,est:980,reqs:[['Chiller pump','CHP-75',3,1],['Plate heat exchanger','PHX-400',1,1],['Control panel','CP-CHW',1,0]]},
  'RK-DH-5013':{desc:'Data hall power module, 50\' x 13\'',L:48,W:12.5,est:1720,reqs:[['PDU, 300 kVA','PDU-300',4,1],['RPP, 42 pole','RPP-42',6,0],['Busway tap box','BTB-800',2,0]]}
};
const JOBS=[
  {id:'J24107',num:'24107',customer:'Northwind Data Centers',project:'NDC Phase 2 electrical houses',pm:'dana.ruiz',part:'RK-EH-4813',c:'#0f6fe0',ship:21,ncr:2,issues:5,planner:[14,3],
    stations:['L1-S1','L1-S2','L1-S3','L1-S4','L1-S5','L1-S6','L2-S5','L2-S6']},
  {id:'J24112',num:'24112',customer:'Contoso Power',project:'Contoso substation pump skids',pm:'marcus.lee',part:'RK-PS-4012',c:'#9b3fd6',ship:10,ncr:0,issues:2,planner:[9,0],
    stations:['L3-S1','L3-S2','L3-S3','L3-S4','L3-S6','L2-S1','L2-S2','L2-S3']},
  {id:'J24118',num:'24118',customer:'Fabrikam Utilities',project:'Fabrikam central plant CHW modules',pm:'dana.ruiz',part:'RK-CHW-4613',c:'#e0337a',ship:45,ncr:1,issues:3,planner:[21,5],
    stations:['L4-S1','L4-S2','L4-S3','L4-S5','L6-S1','L6-S2','L6-S3','L6-S4','L5-S1']},
  {id:'J24130',num:'24130',customer:'Woodgrove Bank',project:'Woodgrove data hall power modules',pm:'marcus.lee',part:'RK-DH-5013',c:'#c96a00',ship:60,ncr:3,issues:4,planner:[17,4],
    stations:['L7-S1','L7-S2','L7-S3','L7-S4','L7-S5','L8-S1','L8-S2','L8-S3','L9-S1','L9-S2']}
];
const QC_IDS=[['rcv',0,5],['mech',2,5],['elec',3,5],['test',4,5],['final',5,5]];

function buildDemoState(){
  const R=rng(2611);
  const S=JSON.parse(JSON.stringify(CONFIG.layout));
  S.jobs={};S.skids=[];S.partReqs={};S.users={};S.groups={};S.allJobs={users:[],groups:[]};S.assets=[];
  S.plan=S.plan||{};S.views=S.views||[];S.materials=S.materials||[];S.catalog=S.catalog||{};
  // older layout files predate the Safety and IT roles
  if(S.roles){if(S.roles.admin){S.roles.admin.safety=1;S.roles.admin.it=1}
    if(!S.roles.safety)S.roles.safety={label:'Safety coordinator',short:'Safety',company:'RK',safety:1};
    if(!S.roles.it)S.roles.it={label:'IT',short:'IT',company:'RK',it:1};
    if(!S.roles.cust)S.roles.cust={label:'Customer',company:'customer',fixed:1}}
  // people
  for(const [u,name,role,company] of PEOPLE){const email=u+D;if(!S.roles[role])continue;S.users[email]={name,role,email,...(company?{company}:{})}}
  S.defaultUser='aaron.b'+D;
  S.groups.g_qc={name:'QC inspectors',members:['noel.harper'+D,'blair.owens'+D]};
  S.groups.g_crew={name:'RKMC1 Line 3 crew',members:['jesse.ramos'+D,'kai.bennett'+D]};
  S.allJobs.groups=['g_qc'];
  // parts and equipment lists
  for(const [pn,p] of Object.entries(PARTS)){
    LIVE.parts[pn]={desc:p.desc,L:p.L,W:p.W,est:p.est,reqs:[]};
    S.partReqs[pn]=p.reqs.map((r,i)=>({id:pn.split('-')[1].toLowerCase()+(i+1),item:r[0],model:r[1],qty:r[2],photo:!!r[3],part:pn}))}
  // jobs
  const team=j=>({pm:[j.pm+D],pe:['priya.shah'+D],ee:['jordan.patel'+D],mfe:['avery.cole'+D],pa:['taylor.brooks'+D],prod:['riley.chen'+D],sup:['sam.ortiz'+D]});
  for(const j of JOBS)S.jobs[j.id]={num:j.num,customer:j.customer,company:j.customer,project:j.project,pm:S.users[j.pm+D].name,part:j.part,c:j.c,
    ship:daysAhead(j.ship),ifs:'P-'+j.num,acc:'',ncr:j.ncr,issues:j.issues,teams:'',planner:j.planner,status:'In production',
    team:team(j),access:{users:[],groups:j.id==='J24112'?['g_crew']:[]}};
  // skids on stations: further along the line = further along the build
  const stations=Object.fromEntries(S.elements.filter(e=>e.kind==='station').map(e=>[e.id,e]));
  const lineName=id=>{const l=S.elements.find(e=>e.id===id);return l?l.name:''};
  for(const j of JOBS){let n=0;
    for(const sid of j.stations){const st=stations[sid];if(!st)continue;n++;
      const p=PARTS[j.part];const[x,y]=centre(st.pts);
      const stepNo=+(st.name.match(/\d+/)||[6])[0];
      const pct=Math.min(.97,Math.max(.04,(sid.startsWith('L5')?.9:stepNo/6.4)+(R()-.5)*.08));
      const stage=Math.min(5,Math.floor(pct*6.2));
      const qc={};
      for(const [id,tStage,items] of QC_IDS)if(tStage<stage)qc[id]={res:Array.from({length:items},()=>R()<.06?'f':(R()<.05?'n':'p')),done:true,by:'Noel Harper',at:daysAgo(Math.round((stage-tStage)*4+R()*3)),acc:true};
      const serials={};
      for(const r of S.partReqs[j.part])for(let q=0;q<r.qty;q++)if(R()<pct*1.05)serials[r.id+':'+q]={sn:r.model.split('-')[0]+'-'+(100000+Math.floor(R()*899999)),by:'Sam Ortiz',at:daysAgo(Math.round(R()*12))};
      const eff=.85+R()*.25;
      S.skids.push({id:'dk'+j.num+n,tag:j.num+'-M'+String(n).padStart(2,'0'),shop:st.shop,jobId:j.id,part:j.part,so:'SO-'+j.num+'-'+String(n).padStart(2,'0'),
        x,y,rot:st.orient==='v'?90:0,L:p.L,W:p.W,stationId:sid,pct:Math.round(pct*100)/100,planPct:Math.min(1,Math.round((pct+(R()-.45)*.14)*100)/100),
        est:p.est,act:Math.round(p.est*pct/eff),qc,serials,uniqueReqs:null,
        history:[{at:daysAgo(Math.round(20+R()*10)),txt:'Raw skid received at RKMC1 receiving'},{at:daysAgo(Math.round(R()*6)),txt:'Moved to '+lineName(st.lineId)+' '+st.name}]})}}
  // RKMC2 has no lines in the layout yet, so park a few skids in its open bay
  const vb2=((window.PLANS||{}).rkmc2||{}).vb;
  if(vb2){[[50,210],[70,210],[90,210],[50,290]].forEach(([x,y],i)=>{const j=JOBS[i%2?3:0],p=PARTS[j.part];
    S.skids.push({id:'dk2'+i,tag:j.num+'-M'+String(20+i),shop:'rkmc2',jobId:j.id,part:j.part,so:'SO-'+j.num+'-'+(20+i),x,y,rot:90,L:p.L,W:p.W,stationId:null,
      pct:.02,planPct:.05,est:p.est,act:12,qc:{},serials:{},uniqueReqs:null,history:[{at:daysAgo(2+i),txt:'Raw skid received at RKMC2'}]})})}
  // production plan per line (earned hours)
  for(const l of S.elements.filter(e=>e.kind==='line')){const d=60+Math.round(R()*90);const f=.82+R()*.3;S.plan[l.id]={day:d,dayAct:Math.round(d*f),week:d*5,weekAct:Math.round(d*5*(.9+R()*.18))}}
  // tie two material zones to jobs
  const mz=S.elements.filter(e=>e.kind==='matzone');if(mz[0])mz[0].jobId='J24107';if(mz[1])mz[1].jobId='J24130';
  buildAssets(S,R);
  return S;
}

/* safety items and IT devices placed at building columns, walls and the office block */
function buildAssets(S,R){
  if(!AS)return;
  const add=(shop,type,x,y,extra)=>{const t=AS.TYPES[type];const a={kind:'asset',id:'da'+S.assets.length,layer:t.layer,type,tag:AS.nextTag(S.assets,type,shop),shop,x,y,label:'',manufacturer:'',model:'',serial:'',status:'In service',notes:'',photo:'',...extra};
    if(t.layer==='safety'){a.intervalDays='';a.inspections=a.inspections||[];a.size=a.size||'';a.serviceDue=a.serviceDue||'';a.expires=a.expires||''}
    else{a.assetTag=a.assetTag||'';a.mac=a.mac||'';a.ip=a.ip||'';a.firmware=a.firmware||'';a.installed=a.installed||daysAgo(400);a.updatedBy='Casey Nguyen';a.updatedAt=daysAgo(30)}
    S.assets.push(a);return a};
  const insp=(type,ago,who,result)=>{const t=AS.TYPES[type];const fails=result==='Fail'?[t.checks[2]]:[];
    return{at:daysAgo(ago)+'T09:30:00',by:who+D,byName:S.users[who+D].name,result,fails,notes:result==='Fail'?'Flagged for follow-up':'',photo:''}};
  const safety=(shop,type,x,y,label,ago,result,extra)=>{const list=[insp(type,ago,'morgan.hayes',result||'Pass'),insp(type,ago+(AS.TYPES[type].interval||30),'morgan.hayes','Pass')];
    return add(shop,type,x,y,{label,lastInspected:daysAgo(ago),inspectedBy:'Morgan Hayes',inspectedByEmail:'morgan.hayes'+D,lastResult:result||'Pass',inspections:list,
      status:result==='Fail'?'Needs attention':'In service',...extra})};
  // RKMC1 column grid: x 120..560, y 49..209 and 289..449 (feet), 40' o.c.
  const cols1=[];for(let x=120.4;x<=561;x+=80)for(const y of [48.9,208.9,288.9,448.9])cols1.push([x,y]);
  cols1.forEach(([x,y],i)=>safety('rkmc1','extinguisher',x+1.5,y+1.5,'Column '+(i+1),i===3?41:3+(i%5)*5,i===7?'Fail':'Pass',{size:'10 lb ABC',manufacturer:'Amerex',serviceDue:daysAhead(90+i*7),expires:daysAhead(900)}));
  const office=S.elements.find(e=>e.shop==='rkmc1'&&e.kind==='area'&&e.type==='office');
  const oc=office?centre(office.pts):[30,240];
  safety('rkmc1','eyewash',350,212,'Line 3 / 4 aisle',2,'Pass',{size:'Plumbed',serviceDue:daysAhead(200)});
  safety('rkmc1','eyewash',470,250,'NETA test bay',9,'Pass',{size:'Plumbed',serviceDue:daysAhead(140)});
  safety('rkmc1','firstaid',oc[0],oc[1]+12,'Office corridor',12,'Pass',{size:'ANSI B',expires:daysAhead(75)});
  safety('rkmc1','firstaid',300,292,'South supermarket',33,'Pass',{size:'ANSI A',expires:daysAhead(20)});
  safety('rkmc1','aed',oc[0]+4,oc[1]-10,'Office entrance',6,'Pass',{size:'ZOLL AED Plus',serviceDue:daysAhead(300),expires:daysAhead(160)});
  // IT
  const it=(shop,type,x,y,label,extra)=>add(shop,type,x,y,{label,...extra});
  it('rkmc1','router',oc[0]-4,oc[1],'MC1-FW01',{manufacturer:'Fortinet',model:'FortiGate 60F',ip:'10.20.0.1',serial:'FGT60F0000001'});
  it('rkmc1','switch',oc[0]-4,oc[1]+5,'MC1-SW01',{manufacturer:'Cisco',model:'C9200-48P',ip:'10.20.0.2'});
  it('rkmc1','switch',360,250,'MC1-SW02 (IDF)',{manufacturer:'Cisco',model:'C9200-24P',ip:'10.20.0.3'});
  [[200,130],[360,130],[520,130],[200,370],[360,370],[520,370]].forEach(([x,y],i)=>it('rkmc1','ap',x,y,'MC1-AP0'+(i+1),{manufacturer:'Ubiquiti',model:'U6 Pro',ip:'10.20.1.'+(11+i),status:i===4?'Offline':'In service'}));
  it('rkmc1','clock',oc[0]+10,oc[1]+18,'Clock-in, office door',{manufacturer:'UKG',model:'InTouch DX'});
  it('rkmc1','clock',560,250,'Clock-in, east door',{manufacturer:'UKG',model:'InTouch DX'});
  [[130,60],[550,60],[550,440]].forEach(([x,y],i)=>it('rkmc1','camera',x,y,'MC1-CAM0'+(i+1),{manufacturer:'Axis',model:'P3265-LVE'}));
  // RKMC2 (60' grid; open bay on the west, docks on the east)
  const vb2=((window.PLANS||{}).rkmc2||{}).vb;
  if(vb2){[[78.7,150.9],[138.7,150.9],[198.7,150.9],[78.7,330.9],[198.7,330.9],[258.7,450.9]].forEach(([x,y],i)=>safety('rkmc2','extinguisher',x+1.5,y+1.5,'Column '+(i+1),5+i*6,'Pass',{size:'10 lb ABC'}));
    safety('rkmc2','eyewash',258,210,'Dock 2',11,'Pass',{size:'Self-contained',expires:daysAhead(40)});
    safety('rkmc2','aed',60,110,'Office stairs',50,'Pass',{size:'Philips HeartStart'});
    it('rkmc2','switch',60,100,'MC2-SW01',{manufacturer:'Cisco',model:'C9200-24P',ip:'10.30.0.2'});
    [[100,200],[220,200],[100,400],[220,400]].forEach(([x,y],i)=>it('rkmc2','ap',x,y,'MC2-AP0'+(i+1),{manufacturer:'Ubiquiti',model:'U6 Pro',ip:'10.30.1.'+(11+i)}));
    it('rkmc2','clock',290,120,'Clock-in, dock office',{manufacturer:'UKG',model:'InTouch DX'})}
}

/* ================= hooks the UI calls ================= */
let saveWarned=false;
LIVE.isAdmin=()=>true; // keeps the "viewing as" switcher showing so every role can be tried
LIVE.dirty=()=>status('Saving in this browser…');
LIVE.sync=function(S){try{localStorage.setItem(DKEY,JSON.stringify({v:1,state:S,parts:LIVE.parts}));status('Demo: sample data. Changes are kept in this browser only.')}
  catch(e){if(!saveWarned){saveWarned=true;status('Demo: this browser could not keep your changes (storage full or blocked). They last until you close the page.',true)}}};
LIVE.uploadPhoto=async function(){};
LIVE.uploadAssetPhoto=function(a,file){return new Promise(res=>{const fr=new FileReader();fr.onload=()=>res(fr.result);fr.onerror=()=>res('');fr.readAsDataURL(file)})};
LIVE.signOut=()=>{};
LIVE.resetDemo=()=>{try{localStorage.removeItem(DKEY)}catch(e){}location.reload()};
LIVE.forgetLayout=()=>{try{localStorage.removeItem(CKEY);localStorage.removeItem(DKEY)}catch(e){}location.reload()};
LIVE.settingsHtml=()=>`<section class="sec"><h3>Demo</h3><p class="note">This is a demo on sample jobs, skids, people, safety items and IT devices. The floor plans and layout are RK's; everything else is made up. Nothing is saved to SharePoint: changes stay in this browser until you reset.</p>
  <p class="note">Use <b>Viewing as</b> at the top to see the board as a project manager, QC inspector, technician, safety coordinator, IT or a customer.</p>
  <div class="btns"><button class="btn" onclick="window.LIVE.resetDemo()">Reset demo data</button>${EMBEDDED?'':'<button class="btn" onclick="window.LIVE.forgetLayout()">Choose a different layout file</button>'}</div></section>`;
LIVE.addPeopleHtml=()=>`<p class="note">In the demo, people are sample users. On the live board you add someone as a row in the UsersRoles SharePoint list.</p>`;

/* ================= start ================= */
const embedEl=document.getElementById('demoConfig');
const EMBEDDED=!!embedEl;
function start(){
  window.PLANS=CONFIG.plans;window.MC1=CONFIG.mc1||null;
  let saved=null;try{saved=JSON.parse(localStorage.getItem(DKEY)||'null')}catch(e){}
  if(saved&&saved.v===1&&saved.state&&saved.state.elements){LIVE.state=saved.state;Object.assign(LIVE.parts,saved.parts||{})}
  else LIVE.state=buildDemoState();
  document.title='RKMC Shop Board (demo)';
  gate.hidden=true;
  const s=document.createElement('script');
  const src=document.getElementById('appSrc');
  if(src)s.textContent=src.textContent;else s.src='app.js?v='+C.version;
  const done=()=>status('Demo: sample data. Changes are kept in this browser only.');
  if(src){document.body.appendChild(s);done()}else{s.onload=done;document.body.appendChild(s)}
}
function pickLayout(msg){
  setGate(`${msg?msg+'<br><br>':''}<b>Demo with sample data.</b> No sign-in needed. Choose <span class="mono">board-config.json</span> (the board's layout file) from your computer. It stays in this browser and isn't uploaded anywhere.<br><input type="file" id="cfgFile" accept=".json,application/json" style="margin-top:10px">`);
  document.getElementById('cfgFile').onchange=async e=>{const f=e.target.files[0];if(!f)return;
    try{const j=JSON.parse(await f.text());if(!j.plans||!j.layout)throw new Error('That file is not a board layout file.');
      try{localStorage.setItem(CKEY,JSON.stringify(j))}catch(_){}
      CONFIG=j;start()}catch(err){pickLayout('Could not use that file: '+err.message)}};
}
try{
  if(EMBEDDED)CONFIG=JSON.parse(embedEl.textContent);
  else{try{CONFIG=JSON.parse(localStorage.getItem(CKEY)||'null')}catch(e){CONFIG=null}}
  if(CONFIG&&CONFIG.plans&&CONFIG.layout)start();else pickLayout();
}catch(e){console.error(e);setGate('Could not start the demo: '+e.message)}
})();
