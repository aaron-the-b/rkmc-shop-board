/* Safety and IT layers: the kinds of things that can be placed, what each one records, and how it is drawn.
   Both the board (app.js) and the SharePoint sync (m365.js) read this file, so a new type only needs adding here.
   Each placed item is one row in the SafetyItems or ITDevices list. Inspections add rows to SafetyInspections. */
(function(){
'use strict';
// Glyphs are drawn in a box from -1 to 1 and scaled to the marker size. White on the type's color.
const G={
  ext:'<rect x="-.32" y="-.42" width=".64" height="1.02" rx=".22"/><rect x="-.14" y="-.66" width=".28" height=".26"/><path d="M.12 -.6h.36l.16 .24" fill="none" stroke="#fff" stroke-width=".13"/>',
  eye:'<path d="M-.75 0Q0 -.62 .75 0Q0 .62 -.75 0Z" fill="none" stroke="#fff" stroke-width=".14"/><circle r=".24"/><path d="M-.35 .55v.25M0 .6v.28M.35 .55v.25" stroke="#fff" stroke-width=".11"/>',
  aid:'<path d="M-.2 -.66h.4v.46h.46v.4h-.46v.46h-.4v-.46h-.46v-.4h.46z"/>',
  aed:'<path d="M0 .66C-.9 .05 -.72 -.66 -.32 -.66C-.12 -.66 0 -.5 0 -.4C0 -.5 .12 -.66 .32 -.66C.72 -.66 .9 .05 0 .66Z"/><path d="M.06 -.44L-.18 .04h.2l-.12 .4l.3 -.5h-.2l.12 -.38z" fill="#d0392b"/>',
  router:'<rect x="-.72" y=".02" width="1.44" height=".5" rx=".1"/><path d="M-.4 0v-.6M.4 0v-.6" stroke="#fff" stroke-width=".12"/><circle cx="-.42" cy=".27" r=".07" fill="currentColor"/><circle cx="-.18" cy=".27" r=".07" fill="currentColor"/>',
  switch:'<rect x="-.78" y="-.3" width="1.56" height=".6" rx=".08"/><path d="M-.55 -.08h.18M-.25 -.08h.18M.05 -.08h.18M.35 -.08h.18M-.55 .1h.18M-.25 .1h.18M.05 .1h.18M.35 .1h.18" stroke="currentColor" stroke-width=".12"/>',
  ap:'<circle cy=".42" r=".13"/><path d="M-.32 .14a.45 .45 0 0 1 .64 0M-.56 -.1a.8 .8 0 0 1 1.12 0M-.78 -.34a1.12 1.12 0 0 1 1.56 0" fill="none" stroke="#fff" stroke-width=".13" stroke-linecap="round"/>',
  clock:'<circle r=".66" fill="none" stroke="#fff" stroke-width=".14"/><path d="M0 -.42V0L.3 .18" fill="none" stroke="#fff" stroke-width=".14" stroke-linecap="round"/>',
  cam:'<rect x="-.7" y="-.32" width=".98" height=".64" rx=".12"/><path d="M.32 -.16L.74 -.38V.38L.32 .16Z"/>',
  other:'<circle r=".26"/>'
};
// Inspection checklists. Wording follows the usual monthly / weekly checks (OSHA 1910.157 for extinguishers,
// ANSI Z358.1 for eyewash, ANSI Z308.1 for first aid kits, the maker's checks for AEDs). Edit to match RK's own forms.
const TYPES={
  extinguisher:{layer:'safety',label:'Fire extinguisher',plural:'Fire extinguishers',prefix:'FE',c:'#d0392b',glyph:G.ext,interval:30,
    checks:['In its marked spot, mounted, and easy to see','Nothing blocking it (36" clear)','Gauge needle in the green','Pin and tamper seal in place','No dents, rust, leaks or clogged nozzle','Instructions face out and readable','Tag initialed and dated'],
    fields:{size:'Size and class (e.g. 10 lb ABC)',serviceDue:'Annual maintenance due',expires:'Hydrostatic test due'}},
  eyewash:{layer:'safety',label:'Eyewash station',plural:'Eyewash stations',prefix:'EW',c:'#2e8b4a',glyph:G.eye,interval:7,
    checks:['Activated and flushed (water runs clear)','Both heads flow evenly','Dust caps in place','Nothing blocking it (10 seconds to reach)','Sign visible','Tempered water / bottles in date'],
    fields:{size:'Kind (plumbed, self-contained, bottle)',serviceDue:'Annual ANSI check due',expires:'Fluid or bottles expire'}},
  firstaid:{layer:'safety',label:'First aid kit',plural:'First aid kits',prefix:'FA',c:'#1f8a70',glyph:G.aid,interval:30,
    checks:['In its marked spot and easy to reach','Fully stocked to the contents list','Nothing expired','Box clean, dry and closes'],
    fields:{size:'Class (ANSI A or B)',serviceDue:'Restock service due',expires:'Earliest item expires'}},
  aed:{layer:'safety',label:'AED',plural:'AEDs',prefix:'AED',c:'#c2185b',glyph:G.aed,interval:30,
    checks:['Status light shows ready','Pads sealed and in date','Battery in date','Spare pads and rescue kit present','Cabinet alarm works and sign visible'],
    fields:{size:'Make and pad type',serviceDue:'Battery expires',expires:'Pads expire'}},
  router:{layer:'it',label:'Router / firewall',plural:'Routers',prefix:'RTR',c:'#3b5bdb',glyph:G.router},
  switch:{layer:'it',label:'Network switch',plural:'Switches',prefix:'SW',c:'#4c6ef5',glyph:G.switch},
  ap:{layer:'it',label:'Wireless access point',plural:'Access points',prefix:'AP',c:'#1c7ed6',glyph:G.ap},
  clock:{layer:'it',label:'Clock-in station',plural:'Clock-in stations',prefix:'CLK',c:'#0b7285',glyph:G.clock,onShop:true},
  camera:{layer:'it',label:'Camera',plural:'Cameras',prefix:'CAM',c:'#5f3dc4',glyph:G.cam},
  itother:{layer:'it',label:'Other IT device',plural:'Other IT',prefix:'IT',c:'#495057',glyph:G.other}
};
// Detail fields people fill in on a tablet. The type's `fields` map can rename size / serviceDue / expires.
const SAFETY_FIELDS=[['label','Location label','text'],['manufacturer','Manufacturer','text'],['model','Model','text'],['serial','Serial number','text'],
  ['size','Size','text'],['intervalDays','Inspect every (days)','number'],['serviceDue','Service due','date'],['expires','Expires','date'],['notes','Notes','textarea']];
const IT_FIELDS=[['label','Name / hostname','text'],['manufacturer','Manufacturer','text'],['model','Model','text'],['serial','Serial number','text'],
  ['assetTag','Asset tag','text'],['mac','MAC address','text'],['ip','IP address','text'],['firmware','Firmware','text'],['installed','Installed','date'],['notes','Notes','textarea']];
const STATUS={safety:['In service','Needs attention','Out of service'],it:['In service','Offline','Spare','Retired']};
const typeOf=v=>{const s=String(v||'').trim().toLowerCase();if(TYPES[s])return s;return Object.keys(TYPES).find(k=>TYPES[k].label.toLowerCase()===s||TYPES[k].prefix.toLowerCase()===s)||null};
window.ASSETS={TYPES,SAFETY_FIELDS,IT_FIELDS,STATUS,typeOf,
  // the next free tag for a type in a shop, e.g. FE-MC1-007
  nextTag(list,type,shop){const p=`${TYPES[type].prefix}-${shop.replace(/^rk/i,'').toUpperCase()}-`;let n=0;for(const a of list)if(a.tag&&a.tag.startsWith(p))n=Math.max(n,+a.tag.slice(p.length)||0);return p+String(n+1).padStart(3,'0')},
  fieldLabel(type,f,def){const t=TYPES[type];return(t&&t.fields&&t.fields[f])||def}};
})();
