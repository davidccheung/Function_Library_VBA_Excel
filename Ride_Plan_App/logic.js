// Ride Planner & Log: calculations, with no page or storage code, so they can
// be unit tested in Node (tests/logic.test.js) as well as run in the browser.
(function (root) {
'use strict';

// ---------- Areas & distance estimates ----------
const ZONES = [
  {id:'dt',  n:'Downtown SLC',          lat:40.7608, lng:-111.8910},
  {id:'air', n:'SLC Airport',           lat:40.7899, lng:-111.9791},
  {id:'uofu',n:'U of U / Foothill',     lat:40.7649, lng:-111.8421},
  {id:'sh',  n:'Sugar House',           lat:40.7230, lng:-111.8590},
  {id:'mc',  n:'Millcreek / Holladay',  lat:40.6700, lng:-111.8240},
  {id:'ch',  n:'Cottonwood Heights',    lat:40.6197, lng:-111.8102},
  {id:'mv',  n:'Murray / Midvale',      lat:40.6400, lng:-111.8900},
  {id:'wv',  n:'West Valley',           lat:40.6916, lng:-111.9939},
  {id:'wj',  n:'West / South Jordan',   lat:40.5900, lng:-111.9600},
  {id:'sa',  n:'Sandy',                 lat:40.5710, lng:-111.8600},
  {id:'dr',  n:'Draper',                lat:40.5247, lng:-111.8638},
  {id:'le',  n:'Lehi',                  lat:40.3916, lng:-111.8508},
  {id:'po',  n:'Orem / Provo',          lat:40.2700, lng:-111.6800},
  {id:'bo',  n:'Bountiful',             lat:40.8894, lng:-111.8808},
  {id:'og',  n:'Ogden',                 lat:41.2230, lng:-111.9738},
  {id:'pc',  n:'Park City',             lat:40.6461, lng:-111.4980, mtn:true},
  {id:'sb',  n:'Snowbird / Alta',       lat:40.5830, lng:-111.6560, mtn:true},
  {id:'bc',  n:'Solitude / Brighton',   lat:40.6200, lng:-111.5900, mtn:true}
];
const Z = Object.fromEntries(ZONES.map(z=>[z.id,z]));
function hav(a,b){const R=3958.8,r=x=>x*Math.PI/180;const dLat=r(b.lat-a.lat),dLng=r(b.lng-a.lng);const h=Math.sin(dLat/2)**2+Math.cos(r(a.lat))*Math.cos(r(b.lat))*Math.sin(dLng/2)**2;return 2*R*Math.asin(Math.sqrt(h));}
function est(aId,bId){
  const a=Z[aId],b=Z[bId]; if(!a||!b) return {mi:0,min:0};
  if(aId===bId) return {mi:3,min:9};
  const d=hav(a,b), mtn=a.mtn||b.mtn;
  const road=d*1.3*(mtn?1.15:1), sp=d<5?25:d<15?40:55;
  return {mi:Math.round(road*10)/10, min:Math.round(road/sp*60+4+(mtn?12:0))};
}

// ---------- Helpers ----------
const uid=()=>Math.random().toString(36).slice(2,9);
const toMin=t=>{ if(!t) return null; const m=String(t).match(/^(\d{1,2}):(\d{2})/); return m?(+m[1])*60+(+m[2]):null; };
function fmt(min){ if(min==null) return '—'; min=((Math.round(min)%1440)+1440)%1440; let h=Math.floor(min/60),m=min%60,ap=h>=12?'pm':'am'; h=h%12||12; return h+':'+String(m).padStart(2,'0')+' '+ap; }
const money=v=>(v<0?'-':'')+'$'+Math.abs(Math.round(v*100)/100).toFixed(2).replace(/\.00$/,'');
const num=v=>{ const n=parseFloat(v); return isFinite(n)?n:null; };
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const sum=(a,f)=>a.reduce((s,x)=>s+(f(x)||0),0);
function todayStr(d=new Date()){ return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'); }
function dayLabel(ds){ const [y,m,d]=ds.split('-').map(Number); return new Date(y,m-1,d).toLocaleDateString(undefined,{weekday:'short',month:'short',day:'numeric'}); }
const clone=o=>JSON.parse(JSON.stringify(o));
const isDayKey=k=>/^\d{4}-\d{2}-\d{2}$/.test(k);

// ---------- Data shape ----------
const DEF_SETTINGS={start:'dt',end:'dt',base:22,cpm:0.28,buffer:15,load:4};
function newDay(date){ return {date,plan:{rides:[]},actual:{rides:[],start:'',end:'',miles:null},notes:'',review:null}; }
function normalize(d,date){
  const n=newDay(date||d.date);
  n.plan.rides=Array.isArray(d?.plan?.rides)?d.plan.rides:[];
  Object.assign(n.actual,d?.actual||{}); if(!Array.isArray(n.actual.rides)) n.actual.rides=[];
  n.notes=d?.notes||''; n.review=d?.review||null; return n;
}
// Reads a backup file ({settings, days}); throws if it isn't one.
function parseBackup(text){
  const o=JSON.parse(text);
  if(!o||typeof o!=='object'||typeof o.days!=='object'||o.days===null) throw new Error('Not a Ride Planner backup');
  const days={};
  Object.entries(o.days).forEach(([k,v])=>{ if(isDayKey(k)) days[k]=normalize(v,k); });
  return {settings:{...DEF_SETTINGS,...(o.settings||{})},days};
}

// ---------- Plan analysis ----------
function analyzePlan(ridesIn,s){
  const rides=ridesIn.filter(r=>r.time&&r.pay!=null).map(r=>({...r,t:toMin(r.time)})).sort((a,b)=>a.t-b.t);
  const res={rides,incomplete:ridesIn.length-rides.length,steps:[]};
  if(!rides.length) return res;
  const buffer=s.buffer||0, load=s.load||0, base=s.base||0, cpm=s.cpm||0;
  let loc=s.start, conflicts=0, tight=0, gapMin=0, gaps=0, deadMin=0, deadMi=0, tripMi=0, pay=0;
  const shiftStart=rides[0].t-est(loc,rides[0].from).min-buffer;
  let free=shiftStart;
  rides.forEach((r,i)=>{
    const dh=est(loc,r.from), trip=est(r.from,r.to);
    const tm=r.tmin!=null?r.tmin:trip.min, tmi=r.tmi!=null?r.tmi:trip.mi;
    const arrive=free+dh.min, slack=r.t-arrive;
    let cls='ok', label=`${Math.round(slack)} min spare`, chip='good';
    if(slack<0){cls='bad';label=`Late by ${Math.round(-slack)} min`;chip='bad';conflicts++;}
    else if(i>0&&slack<buffer){cls='tight';label=`Tight: only ${Math.round(slack)} min spare`;chip='warn';tight++;}
    else if(i>0&&slack>=30){cls='gap';label=`${Math.round(slack)} min gap`;chip='';gapMin+=slack;gaps++;}
    const end=Math.max(arrive,r.t)+load+tm, slot=dh.min+load+tm;
    deadMin+=dh.min; deadMi+=dh.mi; tripMi+=tmi; pay+=r.pay;
    res.steps.push({r,dh,tm,tmi,arrive,cls,label,chip,end,rate:slot>0?r.pay/(slot/60):0,fromName:Z[loc]?.n||''});
    free=end; loc=r.to;
  });
  const home=est(loc,s.end), shiftEnd=free, shiftH=(shiftEnd-shiftStart)/60;
  const miles=deadMi+tripMi+home.mi, carCost=miles*cpm, net=pay-carCost;
  const grossHr=shiftH>0?pay/shiftH:0, netHr=shiftH>0?net/shiftH:0, ondemand=base*shiftH;
  const gapExtra=Math.max(0,gapMin-15*gaps)/60*base*0.6;
  let v;
  if(conflicts) v={cls:'v-bad',text:`Timing conflict: ${conflicts} ride${conflicts>1?'s':''} can't be reached on time`,sub:'Drop or swap the ride marked red, or the rider will be waiting and may cancel or rate you low.'};
  else if(grossHr>=base*1.15) v={cls:'v-good',text:`Good schedule: about ${money(grossHr)}/hr before car costs`,sub:`That beats your on-demand estimate of ${money(base)}/hr by ${Math.round((grossHr/base-1)*100)}%.`+(tight?' Watch the tight connection.':'')};
  else if(grossHr>=base*0.95) v={cls:'v-warn',text:`About even with on-demand: ${money(grossHr)}/hr`,sub:'Worth it mainly for the certainty. Use the gaps for on-demand rides to pull ahead.'};
  else v={cls:'v-bad',text:`Weaker than waiting for requests: ${money(grossHr)}/hr`,sub:`Your on-demand estimate is ${money(base)}/hr. Look at the weakest ride below and consider skipping it.`};
  const weakest=res.steps.reduce((a,b)=>b.rate<a.rate?b:a,res.steps[0]);
  return Object.assign(res,{pay,shiftStart,shiftEnd,shiftH,deadMin,miles,carCost,net,grossHr,netHr,ondemand,conflicts,tight,gapMin,gapExtra,home,verdict:v,weakestId:weakest.r.id});
}

// ---------- Actual analysis ----------
function analyzeActual(d,s){
  const rides=d.actual.rides.filter(r=>r.time).map(r=>{
    const t=toMin(r.time), trip=est(r.from,r.to);
    let endT=r.dtime?toMin(r.dtime):null; if(endT!=null&&endT<t) endT+=1440;
    let tm=r.tmin!=null?r.tmin:(endT!=null?endT-t:trip.min);
    if(endT==null) endT=t+tm;
    return {...r,t,endT,tm,mi:r.tmi!=null?r.tmi:trip.mi};
  }).sort((a,b)=>a.t-b.t);
  const pay=sum(rides,r=>r.pay), tips=sum(rides,r=>r.tip);
  let st=toMin(d.actual.start), en=toMin(d.actual.end);
  if(st==null&&rides.length) st=rides[0].t-15;
  if(en==null&&rides.length) en=rides[rides.length-1].endT;
  if(st!=null&&en!=null&&en<st) en+=1440;
  const shiftMin=(st!=null&&en!=null)?Math.max(0,en-st):0, shiftH=shiftMin/60;
  const busy=sum(rides,r=>r.tm);
  let dhMi=0; rides.forEach((r,i)=>{ dhMi+=est(i?rides[i-1].to:s.start,r.from).mi; });
  const tripMi=sum(rides,r=>r.mi);
  const estMiles=rides.length?tripMi+dhMi+est(rides[rides.length-1].to,s.end).mi:0;
  const miles=d.actual.miles!=null?d.actual.miles:estMiles;
  const total=pay+tips, net=total-miles*(s.cpm||0);
  const res=rides.filter(r=>r.kind==='Reserved'), od=rides.filter(r=>r.kind!=='Reserved');
  return {rides,pay,tips,total,st,en,shiftMin,shiftH,busy,util:shiftMin?busy/shiftMin:0,miles,milesEstimated:d.actual.miles==null,net,
    payHr:shiftH?pay/shiftH:0,grossHr:shiftH?total/shiftH:0,netHr:shiftH?net/shiftH:0,
    resCount:res.length,resPay:sum(res,r=>r.pay),odCount:od.length,odPay:sum(od,r=>r.pay)};
}
const STATUS={done:'Done',canceled:'Rider canceled',skipped:'I skipped it',missed:'Not logged'};
function matchPlan(d,s){
  const planned=d.plan.rides.filter(r=>r.time&&r.pay!=null), acts=analyzeActual(d,s).rides, used=new Set();
  return planned.map(p=>{
    const pt=toMin(p.time); let best=null,bs=1e9;
    acts.forEach(a=>{ if(used.has(a.id)) return; const diff=Math.abs(a.t-pt); const ok=(a.kind==='Reserved'&&diff<=45)||(a.from===p.from&&diff<=30); if(!ok) return;
      const score=diff+(a.from===p.from?0:15)+(a.kind==='Reserved'?0:10); if(score<bs){bs=score;best=a;} });
    if(best) used.add(best.id);
    const auto=best?'done':'missed';
    return {p,a:best,auto,status:p.status||auto};
  });
}

// ---------- Screenshot reading ----------
// Driver's address rules: always map these addresses to a specific area.
const ADDRESS_RULES=[
  {re:/\b1200\s*(?:e|east)\.?\s*,?\s*2100\s*(?:s|south)\b/i, area:'air'},
  {re:/\b2100\s*(?:s|south)\.?\s*,?\s*1200\s*(?:e|east)\b/i, area:'air'}
];
function areaOverride(addr){ if(!addr) return null; const hit=ADDRESS_RULES.find(r=>r.re.test(String(addr))); return hit?hit.area:null; }
const zoneList=()=>ZONES.map(z=>`${z.id}: ${z.n}`).join('\n')+`\nSpecial rule from the driver: any address at 1200 E 2100 S (in any format, e.g. "1200 East 2100 South") must be treated as the SLC Airport — use zone id "air".`;
const PLAN_PROMPT=()=>`You are reading phone screenshots of Lyft or Uber scheduled/reserved ride OFFERS shown to a rideshare DRIVER in the Salt Lake City, Utah area.
Extract every ride offer visible across the images, in this shape:
{"rides":[{"app":"Lyft" or "Uber","pickup_time":"HH:MM" (24-hour clock; if a pickup window like 6:00–6:15 AM is shown, use the start),"date":"date text as shown, or null","pay":number (the DRIVER's earnings in dollars, not the rider's price; if a range is shown use the lower number; null if not shown),"pickup_address":"as shown","dropoff_address":"as shown","pickup_area":"zone id","dropoff_area":"zone id","trip_minutes":number or null (the ride itself, not the drive to the pickup),"trip_miles":number or null (the ride itself, not the drive to the pickup)}],"notes":"anything unclear, or empty string"}
For pickup_area and dropoff_area, choose the closest zone id from this list based on the address or place name:
${zoneList()}
Use null for any value that is not shown. Never invent a pay amount. If no ride offer is visible, return {"rides":[],"notes":"why"}.`;
const ACTUAL_PROMPT=()=>`You are reading phone screenshots from the Lyft or Uber DRIVER app showing COMPLETED rides (ride details, earnings activity, or trip history) for a driver in the Salt Lake City, Utah area.
Extract every completed ride visible across the images, in this shape:
{"rides":[{"app":"Lyft" or "Uber","kind":"Reserved" if it is marked scheduled/reserved, otherwise "On-demand","pickup_time":"HH:MM" (24-hour; the ride's start or pickup time),"dropoff_time":"HH:MM" or null,"date":"date text as shown, or null","pay":number (the DRIVER's earnings for the ride EXCLUDING any tip; null if not shown),"tip":number or null,"pickup_address":"as shown or null","dropoff_address":"as shown or null","pickup_area":"zone id or null","dropoff_area":"zone id or null","trip_minutes":number or null,"trip_miles":number or null}],"notes":"anything unclear, or empty string"}
For pickup_area and dropoff_area, choose the closest zone id from this list based on the address or place name; use null if no location is shown:
${zoneList()}
Use null for any value that is not shown. Never invent amounts. Ignore canceled rides unless a cancellation fee was paid, in which case include it with kind "On-demand", pay = the fee, trip_minutes 0. If no completed ride is visible, return {"rides":[],"notes":"why"}.`;

// JSON schema for structured outputs: the API guarantees the reply matches it.
function rideSchema(mode){
  const str={type:'string'}, n=t=>({anyOf:[{type:t},{type:'null'}]});
  const props={
    app:{type:'string',enum:['Lyft','Uber']}, pickup_time:str, date:n('string'), pay:n('number'),
    pickup_address:n('string'), dropoff_address:n('string'),
    pickup_area:n('string'), dropoff_area:n('string'),
    trip_minutes:n('number'), trip_miles:n('number')
  };
  if(mode==='actual'){ props.kind={type:'string',enum:['Reserved','On-demand']}; props.dropoff_time=n('string'); props.tip=n('number'); }
  return {type:'object',additionalProperties:false,required:['rides','notes'],properties:{
    rides:{type:'array',items:{type:'object',additionalProperties:false,required:Object.keys(props),properties:props}},
    notes:{type:'string'}
  }};
}

const hhmm=v=>{ const m=String(v||'').match(/^(\d{1,2}):(\d{2})/); return m?String(Math.min(23,+m[1])).padStart(2,'0')+':'+m[2]:''; };
// Turns rides read from screenshots into app rides.
function importRides(list,mode,s){
  return (Array.isArray(list)?list:[]).map(x=>{
    const app=/uber/i.test(x.app||'')?'Uber':'Lyft';
    let from=Z[x.pickup_area]?x.pickup_area:s.start, to=Z[x.dropoff_area]?x.dropoff_area:'dt';
    const ov=areaOverride(x.pickup_address); if(ov) from=ov;
    const ov2=areaOverride(x.dropoff_address); if(ov2) to=ov2;
    const parts=[x.date,x.pickup_address&&x.dropoff_address?`${x.pickup_address} → ${x.dropoff_address}`:(x.pickup_address||x.dropoff_address)].filter(Boolean);
    const r={id:uid(),app,time:hhmm(x.pickup_time),pay:num(x.pay),from,to,tmin:num(x.trip_minutes),tmi:num(x.trip_miles),note:parts.join(' · ')};
    if(mode==='actual'){ r.kind=/reserv|schedul/i.test(x.kind||'')?'Reserved':'On-demand'; r.tip=num(x.tip); r.dtime=hhmm(x.dropoff_time); }
    return r;
  });
}

// ---------- Coaching ----------
function coachPrompt(d,s){
  const pa=analyzePlan(d.plan.rides,s), aa=analyzeActual(d,s), mp=matchPlan(d,s);
  const payload={
    date:d.date, settings:{onDemandEstimatePerHour:s.base,carCostPerMile:s.cpm,bufferMin:s.buffer,startArea:Z[s.start]?.n,homeArea:Z[s.end]?.n},
    plan:pa.rides.length?{rides:pa.steps.map(x=>({time:fmt(x.r.t),app:x.r.app,from:Z[x.r.from]?.n,to:Z[x.r.to]?.n,pay:x.r.pay,unpaidDriveToPickupMin:x.dh.min,timing:x.label,ratePerHour:Math.round(x.rate)})),totalPay:pa.pay,shift:`${fmt(pa.shiftStart)}–${fmt(pa.shiftEnd)}`,shiftHours:+pa.shiftH.toFixed(2),grossPerHour:Math.round(pa.grossHr),gapMinutes:Math.round(pa.gapMin),conflicts:pa.conflicts,verdict:pa.verdict.text}:null,
    actual:aa.rides.length?{rides:aa.rides.map(r=>({time:fmt(r.t),end:fmt(r.endT),app:r.app,kind:r.kind,from:Z[r.from]?.n,to:Z[r.to]?.n,pay:r.pay,tip:r.tip,minutes:Math.round(r.tm),miles:r.mi})),online:`${fmt(aa.st)}–${fmt(aa.en)}`,shiftHours:+aa.shiftH.toFixed(2),pay:aa.pay,tips:aa.tips,grossPerHourInclTips:Math.round(aa.grossHr),netPerHour:Math.round(aa.netHr),timeWithPassengerPct:Math.round(aa.util*100),miles:Math.round(aa.miles),milesEstimated:aa.milesEstimated,reservedRides:aa.resCount,onDemandRides:aa.odCount,onDemandPay:aa.odPay}:null,
    plannedRideOutcomes:mp.map(m=>({planned:`${fmt(toMin(m.p.time))} ${Z[m.p.from]?.n} → ${Z[m.p.to]?.n} $${m.p.pay}`,status:STATUS[m.status],actualPay:m.a?m.a.pay:null})),
    driverNotes:d.notes||''
  };
  return `You are an experienced rideshare coach helping a part-time Lyft/Uber driver in the Salt Lake City, Utah area. He plans reserved (scheduled) rides ahead, then fills gaps with on-demand rides. Compare his PLAN with what ACTUALLY happened on ${d.date}.
Data (JSON):
${JSON.stringify(payload)}
Write a short review for a phone screen, under 250 words, plain text. Use exactly these headings, each on its own line:
Score: X/10 — one line on how well he executed
What went well
Improve the plan
Improve execution
Try next shift
Under each heading after the Score line, write 1–3 lines that start with "- ". Be specific, using numbers from the data (times, $/hr, minutes, areas). Do not invent facts that aren't in the data. If the plan or the actual log is missing or incomplete, say what to record next time.`;
}

const api={ZONES,Z,hav,est,uid,toMin,fmt,money,num,esc,sum,todayStr,dayLabel,clone,isDayKey,
  DEF_SETTINGS,newDay,normalize,parseBackup,analyzePlan,analyzeActual,STATUS,matchPlan,
  ADDRESS_RULES,areaOverride,zoneList,PLAN_PROMPT,ACTUAL_PROMPT,rideSchema,importRides,coachPrompt};
if(typeof module!=='undefined'&&module.exports) module.exports=api; else root.RideLogic=api;
})(typeof self!=='undefined'?self:this);
