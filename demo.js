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
const DKEY='shopboard-demo-v2',CKEY='shopboard-demo-config';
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

/* ================= sample data =================
   Jobs, customer zones, skids, people, material and saved views come from the board's own sample builder
   (buildSeed in app.js, the same data as the clickable prototype). It needs the prototype's RKMC1 flow
   layout (mc1 in the layout file) and these sample part numbers. Safety items and IT devices are added here. */
const D='@example.com';
const PARTS={
  'RK-EH-4813':{desc:'E-house, 2000A switchboard',L:48,W:13,est:1450,reqs:[['Main switchboard 2000A','SWBD-2000-480',1],['UPS 500 kVA','UPS-500',1],['Dry-type transformer 75 kVA','XFMR-75',1],['Panelboard 400A','PNL-400',2],['Packaged HVAC 10 ton','HVAC-10T',2],['Fire alarm control panel','FACP-2',1]]},
  'RK-PS-4012':{desc:'Pump skid, duplex 40 HP',L:40,W:12,est:620,reqs:[['Centrifugal pump 40 HP','PMP-40',2],['VFD 40 HP','VFD-40',2],['Flow meter 6"','FM-6',1],['Control panel','CP-PS',1]]},
  'RK-CHW-4613':{desc:'Chilled water module',L:46,W:13,est:980,reqs:[['Plate heat exchanger','PHE-900',1],['CHW pump 30 HP','PMP-30',2],['VFD 30 HP','VFD-30',2],['BTU meter','BTU-8',1],['Air separator','AS-8',1]]},
  'RK-MEP-3610':{desc:'MEP utility rack module',L:36,W:10,est:410,reqs:[['Lighting panel','LP-225',1],['Cable tray section (tagged)','CT-24',1]]},
  'RK-GB-2611':{desc:'Generator base w/ sub-base fuel tank',L:26,W:11,est:760,reqs:[['Sub-base fuel tank','SBT-2500',1],['Fuel level transmitter','FLT-1',1],['Leak detection switch','LDS-1',1]]},
  'RK-DH-5013':{desc:'Data hall power module',L:50,W:13,est:1180,reqs:[['PDU 300 kVA','PDU-300',2],['Static transfer switch','STS-600',1],['Remote power panel','RPP-225',4],['Branch circuit monitor','BCM-1',1]]}
};
// called by app.js right after it builds the sample data
function seeded(S){
  const R=rng(2611);
  S.users['u_safety']={name:'Sasha Lin',role:'safety'};
  S.users['u_it']={name:'Rory Ellis',role:'it'};
  S.assets=[];
  buildAssets(S,R);
}

/* safety items and IT devices placed at building columns, walls and the office block */
function buildAssets(S,R){
  if(!AS)return;
  const add=(shop,type,x,y,extra)=>{const t=AS.TYPES[type];const a={kind:'asset',id:'da'+S.assets.length,layer:t.layer,type,tag:AS.nextTag(S.assets,type,shop),shop,x,y,label:'',manufacturer:'',model:'',serial:'',status:'In service',notes:'',photo:'',...extra};
    if(t.layer==='safety'){a.intervalDays='';a.inspections=a.inspections||[];a.size=a.size||'';a.serviceDue=a.serviceDue||'';a.expires=a.expires||''}
    else{a.assetTag=a.assetTag||'';a.mac=a.mac||'';a.ip=a.ip||'';a.firmware=a.firmware||'';a.installed=a.installed||daysAgo(400);a.updatedBy='Rory Ellis';a.updatedAt=daysAgo(30)}
    S.assets.push(a);return a};
  const insp=(type,ago,who,result)=>{const t=AS.TYPES[type];const fails=result==='Fail'?[t.checks[2]]:[];
    return{at:daysAgo(ago)+'T09:30:00',by:who,byName:S.users[who].name,result,fails,notes:result==='Fail'?'Flagged for follow-up':'',photo:''}};
  const safety=(shop,type,x,y,label,ago,result,extra)=>{const list=[insp(type,ago,'u_safety',result||'Pass'),insp(type,ago+(AS.TYPES[type].interval||30),'u_safety','Pass')];
    return add(shop,type,x,y,{label,lastInspected:daysAgo(ago),inspectedBy:'Sasha Lin',inspectedByEmail:'u_safety',lastResult:result||'Pass',inspections:list,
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
LIVE.sync=function(S){try{localStorage.setItem(DKEY,JSON.stringify({v:2,state:S,parts:LIVE.parts}));status('Demo: sample data. Changes are kept in this browser only.')}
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
  Object.assign(LIVE.parts,JSON.parse(JSON.stringify(PARTS)));
  LIVE.seeded=seeded;
  if(saved&&saved.v===2&&saved.state&&saved.state.elements){LIVE.state=saved.state;Object.assign(LIVE.parts,saved.parts||{})}
  else LIVE.state=null; // app.js builds the sample data, then calls LIVE.seeded
  document.title='RKMC Shop Board (demo)';
  gate.hidden=true;
  const s=document.createElement('script');
  const src=document.getElementById('appSrc');
  if(src)s.textContent=src.textContent;else s.src='app.js?v='+C.version;
  const done=()=>status('Demo: sample data. Changes are kept in this browser only.');
  if(src){document.body.appendChild(s);done()}else{s.onload=done;document.body.appendChild(s)}
}
const okMc1=c=>!!(c&&c.mc1&&c.mc1.stations&&c.mc1.equip);
function pickLayout(msg){
  setGate(`${msg?msg+'<br><br>':''}<b>Demo with sample data.</b> No sign-in needed. Choose <span class="mono">board-config.json</span> (the board's layout file) from your computer. It stays in this browser and isn't uploaded anywhere.<br><input type="file" id="cfgFile" accept=".json,application/json" style="margin-top:10px">`);
  document.getElementById('cfgFile').onchange=async e=>{const f=e.target.files[0];if(!f)return;
    try{const j=JSON.parse(await f.text());if(!j.plans||!j.layout)throw new Error('That file is not a board layout file.');if(!okMc1(j))throw new Error('That layout file is an older copy without the sample flow layout. Download board-config.json again from the project files.');
      try{localStorage.setItem(CKEY,JSON.stringify(j))}catch(_){}
      CONFIG=j;start()}catch(err){pickLayout('Could not use that file: '+err.message)}};
}
try{
  if(EMBEDDED)CONFIG=JSON.parse(embedEl.textContent);
  else{try{CONFIG=JSON.parse(localStorage.getItem(CKEY)||'null')}catch(e){CONFIG=null}}
  if(CONFIG&&CONFIG.plans&&CONFIG.layout&&okMc1(CONFIG))start();else pickLayout(CONFIG?'The demo needs the newer layout file (it now includes the sample flow layout).':'');
}catch(e){console.error(e);setGate('Could not start the demo: '+e.message)}
})();
