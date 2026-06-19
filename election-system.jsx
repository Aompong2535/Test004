import { useState, useEffect, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";

const deepClone = o => JSON.parse(JSON.stringify(o));
const gk = (did, u) => `${did}_u${u}`;
const getUnitName = (state, did, u) => {
  const d = state.districts.find(x => x.id === did);
  return d?.unitNames?.[u] || `หน่วยที่ ${u + 1}`;
};
const hexRgb = hex => ({ r: parseInt(hex.slice(1,3),16), g: parseInt(hex.slice(3,5),16), b: parseInt(hex.slice(5,7),16) });
const alpha = (hex, a) => { try { const {r,g,b} = hexRgb(hex); return `rgba(${r},${g},${b},${a})`; } catch { return hex; } };
const fmt = n => Number(n||0).toLocaleString("th-TH");
const pct = (a,b) => b>0 ? ((a/b)*100).toFixed(1) : "0.0";

const S0 = {
  electionName: "เลือกตั้งเทศบาลเมือง",
  municipality: "เทศบาลเมืองตัวอย่าง",
  province: "จังหวัดตัวอย่าง",
  electionDate: "2026-06-06",
  maxSeats: 6,
  adminPassword: "admin1234",
  adminAccounts: [], // [{id,username,password,createdAt}] additional admins beyond the master password
  announcements: [], // [{id,text,active,createdAt,color}]
  notifications: { lineEnabled:false, lineChannelToken:"", lineUserId:"", telegramEnabled:false, telegramBotToken:"", telegramChatId:"", notifyOnEntry:true, autoRefreshSec:30 },
  teams: [
    { id:"t1", name:"ทีมพัฒนาเมือง", color:"#2563eb" },
    { id:"t2", name:"ทีมก้าวหน้า",   color:"#dc2626" },
    { id:"ind", name:"อิสระ",         color:"#6b7280" },
  ],
  mayorCandidates: [
    { id:"m1", no:1, name:"นายสมชาย ใจดี",       teamId:"t1", emoji:"👨", deputy1:"นางสาวมาลี", deputy2:"นายวิชัย", secretary:"นางรัตนา", advisor:"นายประยุทธ์" },
    { id:"m2", no:2, name:"นางสาวรัตนา ก้าวหน้า", teamId:"t2", emoji:"👩", deputy1:"นายอานนท์",   deputy2:"นางวิไล",  secretary:"นายชัยวัฒน์", advisor:"นางสาวสุนิสา" },
    { id:"m3", no:3, name:"นายประสิทธิ์ อิสระ",   teamId:"ind",emoji:"🧑", deputy1:"", deputy2:"", secretary:"", advisor:"" },
  ],
  districts: [
    { id:"d1", name:"เขต 1", units:4, unitNames:["หน่วยที่ 1","หน่วยที่ 2","หน่วยที่ 3","หน่วยที่ 4"], totalVoters:[500,480,520,490] },
    { id:"d2", name:"เขต 2", units:5, unitNames:["หน่วยที่ 1","หน่วยที่ 2","หน่วยที่ 3","หน่วยที่ 4","หน่วยที่ 5"], totalVoters:[450,510,490,530,470] },
    { id:"d3", name:"เขต 3", units:4, unitNames:["หน่วยที่ 1","หน่วยที่ 2","หน่วยที่ 3","หน่วยที่ 4"], totalVoters:[480,500,460,510] },
  ],
  memberCandidates: [
    {id:"c01",no:1,name:"นายอานนท์ ดีงาม",districtId:"d1",teamId:"t1",emoji:"👨"},
    {id:"c02",no:2,name:"นางสาวอรุณี สว่างใจ",districtId:"d1",teamId:"t1",emoji:"👩"},
    {id:"c03",no:3,name:"นายบุญมี รุ่งเรือง",districtId:"d1",teamId:"t1",emoji:"👨"},
    {id:"c04",no:4,name:"นางวิมล สุขสม",districtId:"d1",teamId:"t1",emoji:"👩"},
    {id:"c05",no:5,name:"นายชาญ ก้าวไกล",districtId:"d1",teamId:"t2",emoji:"👨"},
    {id:"c06",no:6,name:"นางสาวดวงใจ มุ่งมั่น",districtId:"d1",teamId:"t2",emoji:"👩"},
    {id:"c07",no:7,name:"นายเกรียงศักดิ์ เด่น",districtId:"d1",teamId:"t2",emoji:"👨"},
    {id:"c08",no:8,name:"นางลัดดา ยิ้มสดใส",districtId:"d1",teamId:"t2",emoji:"👩"},
    {id:"c09",no:9,name:"นายสุรชัย อิสระ",districtId:"d1",teamId:"ind",emoji:"🧑"},
    {id:"c10",no:10,name:"นางสาวปรียา เสรี",districtId:"d1",teamId:"ind",emoji:"👩"},
    {id:"c11",no:11,name:"นายธนา อิสระใจ",districtId:"d1",teamId:"ind",emoji:"🧑"},
    {id:"c12",no:1,name:"นายวิทยา เจริญ",districtId:"d2",teamId:"t1",emoji:"👨"},
    {id:"c13",no:2,name:"นางสาวนภา ฉลาด",districtId:"d2",teamId:"t1",emoji:"👩"},
    {id:"c14",no:3,name:"นายสมศักดิ์ รุ่ง",districtId:"d2",teamId:"t1",emoji:"👨"},
    {id:"c15",no:4,name:"นางกัญญา สุขใจ",districtId:"d2",teamId:"t1",emoji:"👩"},
    {id:"c16",no:5,name:"นายณัฐพล แข็งแกร่ง",districtId:"d2",teamId:"t2",emoji:"👨"},
    {id:"c17",no:6,name:"นางสาวพัชรี ยืนหยัด",districtId:"d2",teamId:"t2",emoji:"👩"},
    {id:"c18",no:7,name:"นายอุดม ก้าวหน้า",districtId:"d2",teamId:"t2",emoji:"👨"},
    {id:"c19",no:8,name:"นางศิริ มั่นใจ",districtId:"d2",teamId:"t2",emoji:"👩"},
    {id:"c20",no:9,name:"นายชัยชนะ อิสระ",districtId:"d2",teamId:"ind",emoji:"🧑"},
    {id:"c21",no:10,name:"นางสาวรุ่งนภา เสรี",districtId:"d2",teamId:"ind",emoji:"👩"},
    {id:"c22",no:11,name:"นายสุทัศน์ อิสระใจ",districtId:"d2",teamId:"ind",emoji:"🧑"},
    {id:"c23",no:1,name:"นายปรีชา สุขาวดี",districtId:"d3",teamId:"t1",emoji:"👨"},
    {id:"c24",no:2,name:"นางสาวกมลวรรณ ใส",districtId:"d3",teamId:"t1",emoji:"👩"},
    {id:"c25",no:3,name:"นายฉัตรชัย เจริญ",districtId:"d3",teamId:"t1",emoji:"👨"},
    {id:"c26",no:4,name:"นางทิพย์ ผ่องใส",districtId:"d3",teamId:"t1",emoji:"👩"},
    {id:"c27",no:5,name:"นายภูมิ เข้มแข็ง",districtId:"d3",teamId:"t2",emoji:"👨"},
    {id:"c28",no:6,name:"นางสาวแสงอรุณ ขยัน",districtId:"d3",teamId:"t2",emoji:"👩"},
    {id:"c29",no:7,name:"นายธีรพงษ์ มั่นคง",districtId:"d3",teamId:"t2",emoji:"👨"},
    {id:"c30",no:8,name:"นางลักษณา ก้าวไกล",districtId:"d3",teamId:"t2",emoji:"👩"},
    {id:"c31",no:9,name:"นายอาทิตย์ อิสระ",districtId:"d3",teamId:"ind",emoji:"🧑"},
    {id:"c32",no:10,name:"นางสาวเพ็ญพักตร์ เสรี",districtId:"d3",teamId:"ind",emoji:"👩"},
    {id:"c33",no:11,name:"นายวัชรพล อิสระใจ",districtId:"d3",teamId:"ind",emoji:"🧑"},
  ],
  unitUsers: {},
  scores: {},
  scoreLog: [],
};

const STORE_KEY = "election_v5"; // bumped version: forces fresh state, clears any stale/corrupted v4 data
function loadState() {
  try { const s = localStorage.getItem(STORE_KEY); return s ? {...deepClone(S0),...JSON.parse(s)} : deepClone(S0); } catch { return deepClone(S0); }
}
function saveState(s) { try { localStorage.setItem(STORE_KEY, JSON.stringify(s)); } catch {} }

function getMayorTotal(scores, mid, districts) {
  let t=0;
  districts.forEach(d=>{ for(let u=0;u<d.units;u++){ const s=scores[gk(d.id,u)]; if(s?.reportedMayor) t+=s.mayorVotes?.[mid]||0; }});
  return t;
}
function getMemberTotal(scores, cid, did, district) {
  let t=0;
  for(let u=0;u<district.units;u++){ const s=scores[gk(did,u)]; if(s?.reportedMember) t+=s.memberVotes?.[cid]||0; }
  return t;
}
// Unit considered "complete" (นับเสร็จ) when mayor votes + invalid + no-vote === voters reported
function mayorCountTotal(s) {
  if(!s) return 0;
  return Object.values(s.mayorVotes||{}).reduce((a,b)=>a+(Number(b)||0),0)+(Number(s.mayorInvalid)||0)+(Number(s.mayorNoVote)||0);
}
function isUnitComplete(s) {
  if(!s||!s.voters) return false;
  return mayorCountTotal(s)===Number(s.voters);
}
function unitMayorPct(s) {
  if(!s||!s.voters) return 0;
  return Math.min((mayorCountTotal(s)/Number(s.voters))*100,100);
}
// Member votes are multi-select (no fixed total to match), so "เสร็จ" = Admin has confirmed/reported it
function isMemberConfirmed(s) {
  return !!(s && s.reportedMember);
}

function makeTheme(dark) {
  return dark ? {
    bg:"#0f172a",bg2:"#1e293b",bg3:"#0a1628",border:"#334155",
    text:"#e2e8f0",textSub:"#94a3b8",textMuted:"#64748b",
    tabActive:"#2563eb",tabBg:"#1e293b",tabColor:"#94a3b8",
    inputBg:"#0f172a",inputBorder:"#334155",inputColor:"#e2e8f0",
    hdrBg:"linear-gradient(135deg,#1e3a5f,#1e293b)",progBg:"#1e293b",
  } : {
    bg:"#f1f5f9",bg2:"#ffffff",bg3:"#e8edf5",border:"#cbd5e1",
    text:"#1e293b",textSub:"#475569",textMuted:"#64748b",
    tabActive:"#2563eb",tabBg:"#ffffff",tabColor:"#475569",
    inputBg:"#ffffff",inputBorder:"#cbd5e1",inputColor:"#1e293b",
    hdrBg:"linear-gradient(135deg,#1e3a5f,#1e40af)",progBg:"#e2e8f0",
  };
}

// Returns background style for a candidate card based on team bgEnabled setting
function teamCardStyle(teamObj, baseBg) {
  if(!teamObj?.bgEnabled) return {background:baseBg};
  return {background:`${teamObj.color}22`, border:`1px solid ${teamObj.color}55`};
}

  const [v, setV] = useState(String(value));
  useEffect(()=>setV(String(value)),[value]);
  return (
    <input type="number" min={min} value={v} placeholder={placeholder}
      onFocus={e=>{setV("");e.target.select();}}
      onBlur={e=>{const n=e.target.value===""?0:Number(e.target.value);setV(String(n));onChange(n);}}
      onChange={e=>{setV(e.target.value);if(e.target.value!==""&&!isNaN(e.target.value))onChange(Number(e.target.value));}}
      style={style}/>
  );
}

function Bar({pct:p, color, h=8, bg}) {
  return (
    <div style={{height:h,borderRadius:h/2,background:bg||"#1e293b",overflow:"hidden",marginTop:4}}>
      <div style={{height:"100%",width:`${Math.min(p,100)}%`,background:color,borderRadius:h/2,transition:"width .5s"}}/>
    </div>
  );
}

function Badge({color, children}) {
  return <span style={{background:alpha(color,0.15),color,border:`1px solid ${alpha(color,0.35)}`,borderRadius:20,padding:"2px 10px",fontSize:11,fontWeight:700,display:"inline-block"}}>{children}</span>;
}

function StatBox({label, value, color, th}) {
  return (
    <div style={{background:th.bg3,borderRadius:8,padding:"8px 10px",textAlign:"center"}}>
      <div style={{color,fontWeight:800,fontSize:17}}>{value}</div>
      <div style={{color:th.textMuted,fontSize:11}}>{label}</div>
    </div>
  );
}

function AnnouncementBanner({state,S}) {
  const th=S.th;
  const active=(state.announcements||[]).filter(a=>a.active);
  if(active.length===0) return null;
  return (
    <div style={{display:"flex",flexDirection:"column",gap:0}}>
      {active.map(a=>(
        <div key={a.id} style={{background:`${a.color}22`,borderBottom:`1px solid ${a.color}55`,padding:"7px 16px",display:"flex",alignItems:"center",gap:8}}>
          <span style={{fontSize:13}}>📣</span>
          <span style={{color:th.text,fontSize:12,fontWeight:600}}>{a.text}</span>
        </div>
      ))}
    </div>
  );
}

function PieChart({data, compact, th}) {
  const total=data.reduce((a,d)=>a+d.value,0);
  if(total===0) return <div style={{color:th.textMuted,fontSize:12,textAlign:"center",padding:8}}>ยังไม่มีข้อมูล</div>;
  let cum=0;
  const slices=data.map(d=>{const s=cum;const a=(d.value/total)*360;cum+=a;return{...d,s,a};});
  const ptc=(cx,cy,r,deg)=>{const rad=((deg-90)*Math.PI)/180;return{x:cx+r*Math.cos(rad),y:cy+r*Math.sin(rad)};};
  const arc=(cx,cy,r,s,e)=>{const p1=ptc(cx,cy,r,e),p2=ptc(cx,cy,r,s);return`M${cx},${cy} L${p1.x},${p1.y} A${r},${r},0,${e-s>180?1:0},0,${p2.x},${p2.y} Z`;};
  const sz=compact?90:150,r=compact?38:62,cr=compact?16:26,cx=sz/2,cy=sz/2;
  return compact?(
    <div style={{textAlign:"center"}}>
      <svg width={sz} height={sz} viewBox={`0 0 ${sz} ${sz}`}>
        {slices.map((s,i)=>s.a>0&&<path key={i} d={arc(cx,cy,r,s.s,s.s+s.a)} fill={s.color} stroke={th.bg2||"#1e293b"} strokeWidth={1.5}/>)}
        <circle cx={cx} cy={cy} r={cr} fill={th.bg2||"#1e293b"}/>
        <text x={cx} y={cy+3} textAnchor="middle" fill={th.textMuted} fontSize={7} fontFamily="Sarabun">{total}</text>
      </svg>
      <div style={{display:"flex",flexWrap:"wrap",gap:3,justifyContent:"center",marginTop:3}}>
        {data.filter(d=>d.value>0).map((d,i)=><div key={i} style={{display:"flex",alignItems:"center",gap:2}}><div style={{width:6,height:6,borderRadius:2,background:d.color}}/><span style={{color:th.textMuted,fontSize:8}}>{d.label}({((d.value/total)*100).toFixed(0)}%)</span></div>)}
      </div>
    </div>
  ):(
    <div style={{display:"flex",gap:16,alignItems:"center",flexWrap:"wrap",padding:"8px 0"}}>
      <svg width={sz} height={sz} viewBox={`0 0 ${sz} ${sz}`} style={{flexShrink:0}}>
        {slices.map((s,i)=>s.a>0&&<path key={i} d={arc(cx,cy,r,s.s,s.s+s.a)} fill={s.color} stroke={th.bg2||"#1e293b"} strokeWidth={2}/>)}
        <circle cx={cx} cy={cy} r={cr} fill={th.bg2||"#1e293b"}/>
        <text x={cx} y={cy+4} textAnchor="middle" fill={th.text} fontSize={10} fontFamily="Sarabun">{fmt(total)}</text>
      </svg>
      <div style={{flex:1}}>
        {data.map((d,i)=>(
          <div key={i} style={{display:"flex",alignItems:"center",gap:8,marginBottom:7}}>
            <div style={{width:10,height:10,borderRadius:2,background:d.color,flexShrink:0}}/>
            <span style={{color:th.text,fontSize:12,flex:1}}>{d.label}</span>
            <span style={{color:d.color,fontWeight:700,fontSize:13}}>{((d.value/total)*100).toFixed(1)}%</span>
            <span style={{color:th.textMuted,fontSize:12}}>{fmt(d.value)}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

export default function App() {
  const [state, setStateRaw] = useState(loadState);
  const [dark, setDark] = useState(true);
  const [view, setView] = useState("public");
  const [adminAuthed, setAdminAuthed] = useState(false);
  const [adminUsername, setAdminUsername] = useState("");
  const [adminTab, setAdminTab] = useState("dashboard");
  const [pubTab, setPubTab] = useState("overview");
  const [modal, setModal] = useState(null);
  const [unitView, setUnitView] = useState(false);

  const th = makeTheme(dark);
  const setState = useCallback(fn => {
    setStateRaw(prev => { const next = typeof fn==="function"?fn(prev):fn; saveState(next); return next; });
  }, []);

  // Sync state across tabs/windows via localStorage 'storage' event
  useEffect(() => {
    function onStorage(e) {
      if (e.key === STORE_KEY && e.newValue) {
        try {
          const incoming = JSON.parse(e.newValue);
          setStateRaw(prev => ({ ...deepClone(S0), ...incoming }));
        } catch {}
      }
    }
    window.addEventListener("storage", onStorage);
    return () => window.removeEventListener("storage", onStorage);
  }, []);

  // Also poll periodically in case same-tab updates (storage event doesn't fire in same tab)
  useEffect(() => {
    const id = setInterval(() => {
      try {
        const s = localStorage.getItem(STORE_KEY);
        if (s) {
          const incoming = JSON.parse(s);
          setStateRaw(prev => {
            const merged = { ...deepClone(S0), ...incoming };
            if (JSON.stringify(merged) !== JSON.stringify(prev)) return merged;
            return prev;
          });
        }
      } catch {}
    }, 4000);
    return () => clearInterval(id);
  }, []);

  const team = id => state.teams.find(t=>t.id===id)||{color:"#6b7280",name:"ไม่มีทีม"};

  const mayorResults = useMemo(()=>
    state.mayorCandidates.map(m=>({...m,totalVotes:getMayorTotal(state.scores,m.id,state.districts)}))
      .sort((a,b)=>b.totalVotes-a.totalVotes),[state]);

  const memberByDistrict = useMemo(()=>{
    const r={};
    state.districts.forEach(d=>{
      r[d.id]=state.memberCandidates.filter(c=>c.districtId===d.id)
        .map(c=>({...c,totalVotes:getMemberTotal(state.scores,c.id,d.id,d)}))
        .sort((a,b)=>b.totalVotes-a.totalVotes);
    });
    return r;
  },[state]);

  const totalMayorVotes = mayorResults.reduce((a,m)=>a+m.totalVotes,0);

  const voterStats = useMemo(()=>{
    let totalReg=0,totalCame=0,totalUnits=0,doneUnits=0,doneUnitsMember=0,lastUpdated=null;
    state.districts.forEach(d=>{
      for(let u=0;u<d.units;u++){
        totalUnits++;
        totalReg+=d.totalVoters?.[u]||0;
        const s=state.scores[gk(d.id,u)];
        if(s?.voters) totalCame+=s.voters;
        if(s?.reportedMayor&&isUnitComplete(s)) doneUnits++;
        if(isMemberConfirmed(s)) doneUnitsMember++;
        if(s?.submittedAt){const t=new Date(s.submittedAt).getTime();if(!lastUpdated||t>lastUpdated)lastUpdated=t;}
        if(s?.approvedAt){const t=new Date(s.approvedAt).getTime();if(!lastUpdated||t>lastUpdated)lastUpdated=t;}
      }
    });
    return {totalReg,totalCame,totalUnits,doneUnits,doneUnitsMember,lastUpdated};
  },[state]);

  const pendingApprovals = useMemo(()=>{
    const list=[];
    state.districts.forEach(d=>{
      for(let u=0;u<d.units;u++){
        const s=state.scores[gk(d.id,u)];
        if(s?.pendingMayor&&!s?.reportedMayor) list.push({did:d.id,u,dName:d.name,unitName:getUnitName(state,d.id,u),s,kind:"mayor"});
        if(s?.pendingMember&&!s?.reportedMember) list.push({did:d.id,u,dName:d.name,unitName:getUnitName(state,d.id,u),s,kind:"member"});
      }
    });
    return list;
  },[state]);

  const S = {
    th, dark,
    card:{background:th.bg2,borderRadius:16,padding:20,border:`1px solid ${th.border}`,marginBottom:16},
    cardSm:{background:th.bg2,borderRadius:12,padding:"12px 16px",border:`1px solid ${th.border}`},
    inp:{background:th.inputBg,border:`1px solid ${th.inputBorder}`,borderRadius:8,color:th.inputColor,padding:"8px 12px",width:"100%",fontSize:14,outline:"none",fontFamily:"Sarabun,sans-serif"},
    tab:a=>({padding:"8px 16px",borderRadius:8,border:"none",cursor:"pointer",fontWeight:700,fontSize:13,fontFamily:"Sarabun,sans-serif",background:a?th.tabActive:th.tabBg,color:a?"#fff":th.tabColor,transition:"all .2s"}),
    btn:(c="#2563eb",txt="#fff")=>({background:c,color:txt,border:"none",borderRadius:8,padding:"8px 18px",cursor:"pointer",fontWeight:700,fontSize:13,fontFamily:"Sarabun,sans-serif"}),
    badge:(c)=>({background:alpha(c,0.15),color:c,border:`1px solid ${alpha(c,0.35)}`,borderRadius:20,padding:"2px 10px",fontSize:11,fontWeight:700,display:"inline-block"}),
    bar:(p,c,h=8)=><Bar pct={p} color={c} h={h} bg={th.progBg}/>,
  };

  function approveMayor(did,u){setState(prev=>{const next=deepClone(prev);const k=gk(did,u);if(next.scores[k]){next.scores[k].reportedMayor=true;next.scores[k].pendingMayor=false;next.scores[k].approvedAt=new Date().toISOString();}return next;});}
  function approveMember(did,u){setState(prev=>{const next=deepClone(prev);const k=gk(did,u);if(next.scores[k]){next.scores[k].reportedMember=true;next.scores[k].pendingMember=false;}return next;});}
  function rejectScore(did,u,kind){setState(prev=>{const next=deepClone(prev);const k=gk(did,u);if(next.scores[k]){if(kind==="mayor")next.scores[k].pendingMayor=false;if(kind==="member")next.scores[k].pendingMember=false;if(!kind){next.scores[k].pendingMayor=false;next.scores[k].pendingMember=false;}}return next;});}

  function saveUnitScore(did,u,data,kind){
    setState(prev=>{
      const next=deepClone(prev);const k=gk(did,u);
      const existing=next.scores[k]||{};
      const updated={...existing,...data,submittedAt:new Date().toISOString()};
      if(kind==="mayor"){
        updated.pendingMayor=true; updated.reportedMayor=false;
      }
      if(kind==="member"){
        updated.pendingMember=true; updated.reportedMember=false;
      }
      // kind==="voters": just update voters count, don't change pending flags
      next.scores[k]=updated;
      const actionLabel=kind==="voters"?"แจ้งจำนวนผู้มาใช้สิทธิ":kind==="mayor"?"ส่งคะแนนนายก (รอยืนยัน)":"ส่งคะแนนสมาชิก (รอยืนยัน)";
      next.scoreLog.push({did,u,time:new Date().toISOString(),action:actionLabel,reporter:data.reporter||""});
      return next;
    });
  }

  function saveAdminScore(did,u,data,reportMayor,reportMember){
    let notifState=null;
    setState(prev=>{const next=deepClone(prev);const k=gk(did,u);next.scores[k]={...(next.scores[k]||{}),...data,pendingMayor:!reportMayor,pendingMember:!reportMember,reportedMayor:reportMayor,reportedMember:reportMember,submittedAt:new Date().toISOString(),approvedAt:reportMayor?new Date().toISOString():undefined};next.scoreLog.push({did,u,time:new Date().toISOString(),action:"กรอกคะแนน(Admin)",reporter:data.reporter||"Admin"});notifState=next;return next;});
    if(!notifState) return;
    const n=notifState.notifications||{};
    const d=notifState.districts.find(x=>x.id===did);
    const msg=`🗳️ ${notifState.electionName}\n📍 ${d?.name||""} — ${getUnitName(notifState,did,u)}\nผู้ใช้สิทธิ: ${data.voters||0}\n⏱ ${new Date().toLocaleString("th-TH")}`;
    if(n.lineEnabled&&n.lineChannelToken&&n.lineUserId) fetch("https://api.line.me/v2/bot/message/push",{method:"POST",headers:{Authorization:`Bearer ${n.lineChannelToken}`,"Content-Type":"application/json"},body:JSON.stringify({to:n.lineUserId,messages:[{type:"text",text:msg}]})}).catch(()=>{});
    if(n.telegramEnabled&&n.telegramBotToken&&n.telegramChatId) fetch(`https://api.telegram.org/bot${n.telegramBotToken}/sendMessage`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({chat_id:n.telegramChatId,text:msg})}).catch(()=>{});
  }

  if(unitView) return <UnitView state={state} saveScore={saveUnitScore} onBack={()=>setUnitView(false)} S={S} team={team}/>;
  if(view==="admin"&&!adminAuthed) return <AdminLogin state={state} onAuth={(uname)=>{setAdminAuthed(true);setAdminUsername(uname||"admin");}} onBack={()=>setView("public")} dark={dark} setDark={setDark} S={S}/>;

  return (
    <div style={{fontFamily:"Sarabun,sans-serif",minHeight:"100vh",background:th.bg,color:th.text,position:"relative"}}>
      <link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700;800&display=swap" rel="stylesheet"/>
      {modal&&<ScoreModal modal={modal} state={state} onSave={saveAdminScore} onClose={()=>setModal(null)} S={S} setState={setState} team={team}/>}
      {view==="admin"
        ?<AdminView state={state} setState={setState} tab={adminTab} setTab={setAdminTab} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} voterStats={voterStats} pendingApprovals={pendingApprovals} approveMayor={approveMayor} approveMember={approveMember} rejectScore={rejectScore} team={team} S={S} setModal={setModal} adminUsername={adminUsername} resetAll={()=>{if(confirm("รีเซ็ตคะแนนทั้งหมด?"))setState(p=>({...deepClone(p),scores:{},scoreLog:[]}));}}/>
        :<PublicView state={state} tab={pubTab} setTab={setPubTab} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} voterStats={voterStats} team={team} S={S}/>
      }
      <div style={{position:"fixed",bottom:20,right:20,zIndex:999,display:"flex",gap:8,alignItems:"center"}}>
        <button onClick={()=>setDark(d=>!d)} style={{...S.btn(dark?"#334155":"#e2e8f0",dark?"#fbbf24":"#475569"),borderRadius:12,padding:"10px 14px",fontSize:18,boxShadow:"0 2px 12px rgba(0,0,0,.3)"}}>{dark?"☀️":"🌙"}</button>
        <button onClick={()=>setUnitView(true)} style={{...S.btn("#7c3aed"),borderRadius:12,padding:"10px 16px",boxShadow:"0 2px 12px rgba(124,58,237,.4)"}}>📝 กรอกคะแนน</button>
        {view==="public"
          ?<button onClick={()=>setView("admin")} style={{...S.btn("#2563eb"),borderRadius:12,padding:"10px 16px",boxShadow:"0 4px 16px rgba(37,99,235,.5)"}}>🔐 ผู้ดูแล</button>
          :<button onClick={()=>{setView("public");setAdminAuthed(false);}} style={{...S.btn(th.bg2,th.textSub),border:`1px solid ${th.border}`,borderRadius:12,padding:"10px 16px"}}>👁️ ประชาชน</button>
        }
      </div>
    </div>
  );
}

function AdminLogin({state,onAuth,onBack,dark,setDark,S}) {
  const th=S.th;const [user,setUser]=useState("");const [pw,setPw]=useState("");const [err,setErr]=useState("");
  function tryLogin(){
    // master password login (username left blank or "admin")
    if((user===""||user.toLowerCase()==="admin")&&pw===state.adminPassword){onAuth("admin");return;}
    // additional admin accounts
    const acc=(state.adminAccounts||[]).find(a=>a.username===user&&a.password===pw);
    if(acc){onAuth(acc.username);return;}
    setErr("ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง");
  }
  return (
    <div style={{fontFamily:"Sarabun,sans-serif",minHeight:"100vh",background:th.bg,display:"flex",alignItems:"center",justifyContent:"center",padding:16}}>
      <div style={{...S.card,maxWidth:360,width:"100%",textAlign:"center"}}>
        <div style={{fontSize:48,marginBottom:12}}>🔐</div>
        <h2 style={{color:th.text,marginBottom:16}}>ระบบผู้ดูแล</h2>
        <input value={user} onChange={e=>setUser(e.target.value)} onKeyDown={e=>e.key==="Enter"&&tryLogin()}
          placeholder="ชื่อผู้ใช้ (เว้นว่าง = admin หลัก)" style={{...S.inp,textAlign:"center",fontSize:14,marginBottom:10}}/>
        <input type="password" value={pw} onChange={e=>setPw(e.target.value)} onKeyDown={e=>e.key==="Enter"&&tryLogin()}
          placeholder="รหัสผ่าน" style={{...S.inp,textAlign:"center",fontSize:20,letterSpacing:4,marginBottom:12}}/>
        {err&&<div style={{color:"#ef4444",fontSize:13,marginBottom:10}}>⚠️ {err}</div>}
        <button onClick={tryLogin} style={{...S.btn(),width:"100%",padding:"12px",fontSize:16}}>เข้าสู่ระบบ</button>
        <div style={{marginTop:12,display:"flex",gap:8,justifyContent:"center"}}>
          <button onClick={onBack} style={{background:"none",border:"none",color:th.textMuted,cursor:"pointer",fontFamily:"Sarabun,sans-serif"}}>← กลับ</button>
          <button onClick={()=>setDark(d=>!d)} style={{background:"none",border:"none",fontSize:18,cursor:"pointer"}}>{dark?"☀️":"🌙"}</button>
        </div>
        <p style={{color:th.textMuted,fontSize:11,marginTop:6}}>รหัสทดสอบ: admin1234 (เว้นชื่อผู้ใช้ว่าง)</p>
      </div>
    </div>
  );
}

function UnitView({state,saveScore,onBack,S,team}) {
  const th=S.th;
  const [authed,setAuthed]=useState(false);
  const [selDist,setSelDist]=useState(state.districts[0]?.id||"");
  const [selUnit,setSelUnit]=useState(0);
  const [name,setName]=useState("");const [pass,setPass]=useState("");const [authErr,setAuthErr]=useState("");
  const [section,setSection]=useState("voters"); // voters | mayor | member
  const [voters,setVoters]=useState(0);
  const [mayorV,setMayorV]=useState({});const [mayorInv,setMayorInv]=useState(0);const [mayorNV,setMayorNV]=useState(0);
  const [memberV,setMemberV]=useState({});const [memberInv,setMemberInv]=useState(0);const [memberNV,setMemberNV]=useState(0);
  const [doneType,setDoneType]=useState(null); // "mayor" | "member" | null

  const district=state.districts.find(d=>d.id===selDist)||state.districts[0];
  const regV=district?.totalVoters?.[selUnit]||0;
  const members=state.memberCandidates.filter(c=>c.districtId===selDist);
  const mayorTotal=Object.values(mayorV).reduce((a,b)=>a+Number(b),0)+Number(mayorInv)+Number(mayorNV);
  const mayorDiff=Number(voters)-mayorTotal;
  const mayorComplete=mayorDiff===0&&Number(voters)>0; // exact match required for "เสร็จ"
  const memberTotal=Object.values(memberV).reduce((a,b)=>a+Number(b),0)+Number(memberInv)+Number(memberNV);
  const mayorOverVoters=state.mayorCandidates.some(m=>Number(mayorV[m.id]||0)>Number(voters)&&Number(voters)>0);
  const mayorInvalidOverVoters=(Number(mayorInv)+Number(mayorNV))>Number(voters)&&Number(voters)>0;
  const memberOverLimit=Number(voters)>0&&memberTotal>Number(voters)*state.maxSeats;
  const memberAnyOverVoters=members.some(c=>Number(memberV[c.id]||0)>Number(voters)&&Number(voters)>0);

  const ex=state.scores[gk(selDist,selUnit)];

  function tryAuth(){
    const users=state.unitUsers?.[gk(selDist,selUnit)]||[];
    if(users.length===0){setAuthErr("หน่วยนี้ยังไม่มีผู้กรอก กรุณาติดต่อ Admin");return;}
    const u=users.find(x=>x.name===name&&x.password===pass);
    if(u){
      setAuthed(true);setAuthErr("");
      // auto-load existing data on login
      loadExisting();
    }else setAuthErr("ชื่อหรือรหัสผ่านไม่ถูกต้อง");
  }

  function loadExisting(){
    const s=state.scores[gk(selDist,selUnit)]||{};
    setVoters(s.voters||0);
    const mv={};state.mayorCandidates.forEach(m=>mv[m.id]=s.mayorVotes?.[m.id]||0);setMayorV(mv);
    setMayorInv(s.mayorInvalid||0);setMayorNV(s.mayorNoVote||0);
    const memv={};members.forEach(c=>memv[c.id]=s.memberVotes?.[c.id]||0);setMemberV(memv);
    setMemberInv(s.memberInvalid||0);setMemberNV(s.memberNoVote||0);
  }

  function submitVoters(){
    saveScore(selDist,selUnit,{
      voters,reporter:name,
      mayorVotes:ex?.mayorVotes||{}, mayorInvalid:ex?.mayorInvalid||0, mayorNoVote:ex?.mayorNoVote||0,
      memberVotes:ex?.memberVotes||{}, memberInvalid:ex?.memberInvalid||0, memberNoVote:ex?.memberNoVote||0,
    },"voters");
    setDoneType("voters");
  }

  function submitMayor(){
    saveScore(selDist,selUnit,{
      voters,reporter:name,
      mayorVotes:{...mayorV},mayorInvalid:mayorInv,mayorNoVote:mayorNV,
      memberVotes:ex?.memberVotes||{}, memberInvalid:ex?.memberInvalid||0, memberNoVote:ex?.memberNoVote||0,
    },"mayor");
    setDoneType("mayor");
  }

  function submitMember(){
    saveScore(selDist,selUnit,{
      voters,reporter:name,
      mayorVotes:ex?.mayorVotes||{}, mayorInvalid:ex?.mayorInvalid||0, mayorNoVote:ex?.mayorNoVote||0,
      memberVotes:{...memberV},memberInvalid:memberInv,memberNoVote:memberNV,
    },"member");
    setDoneType("member");
  }

  // === Success screen ===
  if(doneType) return (
    <div style={{fontFamily:"Sarabun,sans-serif",minHeight:"100vh",background:th.bg,display:"flex",alignItems:"center",justifyContent:"center",padding:16,position:"relative"}}>
      <button onClick={()=>{setDoneType(null);setAuthed(false);onBack();}} style={{position:"absolute",top:16,left:16,background:"none",border:"none",color:th.textMuted,cursor:"pointer",fontSize:14,fontFamily:"Sarabun,sans-serif"}}>← กลับ</button>
      <div style={{...S.card,maxWidth:380,width:"100%",textAlign:"center",marginBottom:0}}>
        <div style={{fontSize:64,marginBottom:12}}>✅</div>
        <h2 style={{color:"#10b981",margin:"0 0 8px"}}>ส่งคะแนนสำเร็จ!</h2>
        <p style={{color:th.textSub,fontSize:14,margin:"0 0 8px"}}>
          {doneType==="voters"?"บันทึกจำนวนผู้มาใช้สิทธิแล้ว":doneType==="mayor"?"ส่งคะแนนนายกแล้ว":"ส่งคะแนนสมาชิกแล้ว"}
        </p>
        <p style={{color:"#f59e0b",fontSize:13,margin:"0 0 16px"}}>⏳ รอ Admin ยืนยันคะแนนเพื่อแสดงผล</p>
        <div style={{display:"flex",gap:8}}>
          <button onClick={()=>{setDoneType(null);}} style={{...S.btn("#475569"),flex:1,padding:"12px",fontSize:14}}>กรอกต่อ</button>
          <button onClick={()=>{setDoneType(null);setAuthed(false);onBack();}} style={{...S.btn("#10b981"),flex:1,padding:"12px",fontSize:14}}>กลับหน้าหลัก</button>
        </div>
      </div>
    </div>
  );

  // === Login screen ===
  if(!authed) return (
    <div style={{fontFamily:"Sarabun,sans-serif",minHeight:"100vh",background:th.bg,display:"flex",alignItems:"center",justifyContent:"center",padding:16,position:"relative"}}>
      <button onClick={onBack} style={{position:"absolute",top:16,left:16,background:"none",border:"none",color:th.textMuted,cursor:"pointer",fontSize:14,fontFamily:"Sarabun,sans-serif"}}>← กลับหน้าหลัก</button>
      <div style={{...S.card,maxWidth:420,width:"100%",marginBottom:0}}>
        <h2 style={{color:th.text,marginTop:0}}>📝 เข้าสู่ระบบกรอกคะแนน</h2>
        <div style={{background:"#1e3a5f33",border:"1px solid #1e3a5f",borderRadius:8,padding:"8px 12px",marginBottom:12,color:"#60a5fa",fontSize:12}}>
          📊 ผลคะแนนที่แสดงในระบบนี้เป็นการนับอย่างไม่เป็นทางการ
        </div>
        <div style={{marginBottom:10}}><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>เลือกเขต</label>
          <select value={selDist} onChange={e=>{setSelDist(e.target.value);setSelUnit(0);}} style={S.inp}>
            {state.districts.map(d=><option key={d.id} value={d.id}>{d.name}</option>)}
          </select></div>
        <div style={{marginBottom:10}}><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>เลือกหน่วย</label>
          <select value={selUnit} onChange={e=>setSelUnit(Number(e.target.value))} style={S.inp}>
            {Array.from({length:district?.units||0}).map((_,u)=><option key={u} value={u}>{getUnitName(state,selDist,u)}</option>)}
          </select></div>
        <div style={{marginBottom:10}}><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>ชื่อผู้กรอก</label><input value={name} onChange={e=>setName(e.target.value)} style={S.inp}/></div>
        <div style={{marginBottom:14}}><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>รหัสผ่าน</label><input type="password" value={pass} onChange={e=>setPass(e.target.value)} onKeyDown={e=>e.key==="Enter"&&tryAuth()} style={S.inp}/></div>
        {authErr&&<div style={{color:"#ef4444",fontSize:13,marginBottom:10}}>⚠️ {authErr}</div>}
        <button onClick={tryAuth} style={{...S.btn(),width:"100%",padding:"12px",fontSize:15}}>เข้าสู่ระบบ</button>
        <button onClick={onBack} style={{...S.btn(th.bg2,th.textMuted),width:"100%",marginTop:8,border:`1px solid ${th.border}`}}>← กลับหน้าหลัก</button>
      </div>
    </div>
  );

  // === Main entry screen ===
  const sections=[["voters","👥 ผู้มาใช้สิทธิ"],["mayor","🏆 คะแนนนายก"],["member","👤 คะแนนสมาชิก"]];
  const mayorStatusPct=Number(voters)>0?Math.min((mayorTotal/Number(voters))*100,100):0;

  return (
    <div style={{fontFamily:"Sarabun,sans-serif",minHeight:"100vh",background:th.bg,padding:16}}>
      <div style={{maxWidth:560,margin:"0 auto"}}>
        {/* Header with back button */}
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
          <button onClick={()=>{setAuthed(false);onBack();}} style={{background:"none",border:`1px solid ${th.border}`,color:th.textMuted,borderRadius:8,padding:"6px 12px",cursor:"pointer",fontSize:13,fontFamily:"Sarabun,sans-serif"}}>← หน้าหลัก</button>
          <div style={{flex:1}}>
            <div style={{color:"#60a5fa",fontWeight:800,fontSize:14}}>{district?.name} — {getUnitName(state,selDist,selUnit)}</div>
            <div style={{color:"#10b981",fontSize:11}}>👤 {name}</div>
          </div>
        </div>

        <div style={{background:"#1e3a5f33",border:"1px solid #1e3a5f",borderRadius:8,padding:"7px 12px",marginBottom:12,color:"#60a5fa",fontSize:11,textAlign:"center"}}>
          📊 ผลคะแนนที่แสดงในระบบนี้เป็นการนับอย่างไม่เป็นทางการ
        </div>

        {/* Pending notice */}
        {(ex?.pendingMayor&&!ex?.reportedMayor)&&<div style={{background:"#f59e0b22",border:"1px solid #f59e0b55",borderRadius:8,padding:"6px 10px",marginBottom:10,color:"#f59e0b",fontSize:12}}>⏳ คะแนนนายกที่ส่งล่าสุดกำลังรอ Admin ยืนยัน</div>}
        {(ex?.pendingMember&&!ex?.reportedMember)&&<div style={{background:"#7c3aed22",border:"1px solid #7c3aed55",borderRadius:8,padding:"6px 10px",marginBottom:10,color:"#a78bfa",fontSize:12}}>⏳ คะแนนสมาชิกที่ส่งล่าสุดกำลังรอ Admin ยืนยัน</div>}

        {/* Section tabs */}
        <div style={{display:"flex",gap:6,marginBottom:14}}>
          {sections.map(([s,l])=><button key={s} onClick={()=>setSection(s)} style={{...S.tab(section===s),flex:1,fontSize:12}}>{l}</button>)}
        </div>

        {/* ===== VOTERS SECTION ===== */}
        {section==="voters"&&(
          <div style={S.card}>
            <div style={{color:th.text,fontWeight:700,fontSize:14,marginBottom:10}}>👥 จำนวนผู้มาใช้สิทธิเลือกตั้ง (กรอกครั้งเดียวหลังปิดหีบ)</div>
            <div style={{marginBottom:12,background:th.bg3,borderRadius:10,padding:"10px 14px",display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
              <StatBox label="ผู้มีสิทธิ (ทะเบียน)" value={regV>0?`${fmt(regV)} คน`:"ไม่ระบุ"} color="#60a5fa" th={th}/>
              <StatBox label="ค่าที่บันทึกไว้" value={ex?.voters?`${fmt(ex.voters)} คน`:"ยังไม่กรอก"} color="#94a3b8" th={th}/>
            </div>
            <label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:6}}>🗳️ ผู้มาใช้สิทธิจริง (คน)</label>
            <NI value={voters} onChange={setVoters} style={{...S.inp,fontSize:40,textAlign:"center",fontWeight:900,height:80}} placeholder="0"/>
            {regV>0&&voters>0&&(
              <div style={{marginTop:12}}>
                <Bar pct={Number(voters)/regV*100} color="#10b981" h={10} bg={th.progBg}/>
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8,marginTop:8}}>
                  <StatBox label="อัตราใช้สิทธิ" value={`${pct(voters,regV)}%`} color="#10b981" th={th}/>
                  <StatBox label="ไม่มาใช้สิทธิ" value={fmt(Math.max(regV-voters,0))} color="#f59e0b" th={th}/>
                  <StatBox label="สิทธิคงเหลือ%" value={`${pct(Math.max(regV-voters,0),regV)}%`} color="#94a3b8" th={th}/>
                </div>
              </div>
            )}
            <button onClick={submitVoters} style={{...S.btn("#2563eb"),width:"100%",marginTop:14,padding:"14px",fontSize:16}}>📤 บันทึกจำนวนผู้มาใช้สิทธิ</button>
          </div>
        )}

        {/* ===== MAYOR SECTION ===== */}
        {section==="mayor"&&(
          <div style={S.card}>
            <div style={{color:th.text,fontWeight:700,fontSize:14,marginBottom:4}}>🏆 คะแนนนายกเทศมนตรี</div>
            <div style={{color:th.textMuted,fontSize:11,marginBottom:10}}>คะแนนเดิมที่บันทึกไว้จะแสดงในช่องด้านล่าง — แก้ไขแล้วกดส่งได้ทุกเมื่อ ไม่ต้องกรอกครบในครั้งเดียว (อัปเดตคะแนนเรื่อย ๆ ได้)</div>

            <div style={{background:th.bg3,borderRadius:10,padding:"10px 14px",marginBottom:12}}>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
                <span style={{color:th.textSub,fontSize:13}}>นับแล้ว <strong style={{color:th.text}}>{mayorTotal}</strong> / ผู้มาใช้สิทธิ <strong style={{color:th.text}}>{fmt(voters)}</strong></span>
                <span style={{color:mayorComplete?"#10b981":"#f59e0b",fontWeight:700,fontSize:13}}>
                  {voters===0?"ℹ️ ยังไม่แจ้งผู้มาใช้สิทธิ":mayorComplete?"✅ ครบถ้วน":mayorDiff>0?`เหลืออีก ${mayorDiff}`:`เกิน ${Math.abs(mayorDiff)}`}
                </span>
              </div>
              {voters>0&&<Bar pct={mayorStatusPct} color={mayorComplete?"#10b981":"#f59e0b"} h={8} bg={th.progBg}/>}
              {voters>0&&<div style={{color:th.textMuted,fontSize:11,marginTop:4}}>ความคืบหน้านับคะแนน: {pct(mayorTotal,voters)}%</div>}
            </div>

            {mayorOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 มีผู้สมัครได้คะแนนเกินจำนวนผู้มาใช้สิทธิ ({fmt(voters)}) — ตรวจสอบตัวเลขอีกครั้ง</div>}
            {mayorInvalidOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 บัตรเสีย + ไม่ประสงค์ลงคะแนน เกินจำนวนผู้มาใช้สิทธิ</div>}

            {state.mayorCandidates.map(m=>{
              const t=team(m.teamId);const v=Number(mayorV[m.id]||0);const old=ex?.mayorVotes?.[m.id]||0;const bp=mayorTotal>0?(v/mayorTotal)*100:0;
              const overLimit=v>Number(voters)&&Number(voters)>0;
              return (
                <div key={m.id} style={{background:th.bg3,borderRadius:12,padding:"10px 12px",marginBottom:10,border:`1px solid ${overLimit?"#dc2626":t.color+"33"}`}}>
                  <div style={{display:"flex",alignItems:"center",gap:10}}>
                    <div style={{width:36,height:36,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0}}>{m.emoji}</div>
                    <div style={{flex:1}}>
                      <div style={{color:th.text,fontWeight:700,fontSize:13}}>เบอร์ {m.no} {m.name}</div>
                      <Badge color={t.color}>{t.name}</Badge>
                      {ex&&<span style={{color:th.textMuted,fontSize:10,marginLeft:6}}>เดิม: {old}</span>}
                    </div>
                    <NI value={v} onChange={val=>setMayorV(p=>({...p,[m.id]:val}))} style={{...S.inp,width:90,textAlign:"center",fontWeight:900,fontSize:24,padding:"6px 4px",borderColor:overLimit?"#dc2626":th.inputBorder,color:overLimit?"#ef4444":th.inputColor}}/>
                  </div>
                  {overLimit&&<div style={{color:"#ef4444",fontSize:11,marginTop:6}}>🚫 เกินจำนวนผู้มาใช้สิทธิ</div>}
                  {v>0&&<Bar pct={bp} color={t.color} h={5} bg={th.progBg}/>}
                </div>
              );
            })}
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginTop:8}}>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>บัตรเสีย {ex?<span style={{color:th.textMuted}}>(เดิม {ex?.mayorInvalid||0})</span>:null}</label><NI value={mayorInv} onChange={setMayorInv} style={{...S.inp,textAlign:"center"}}/></div>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>ไม่ประสงค์ {ex?<span style={{color:th.textMuted}}>(เดิม {ex?.mayorNoVote||0})</span>:null}</label><NI value={mayorNV} onChange={setMayorNV} style={{...S.inp,textAlign:"center"}}/></div>
            </div>
            <button onClick={submitMayor} style={{...S.btn("#2563eb"),width:"100%",marginTop:14,padding:"14px",fontSize:16}}>
              📤 ส่งคะแนนนายก{mayorComplete?" (ครบถ้วน)":" (อัปเดตล่าสุด)"}
            </button>
          </div>
        )}

        {/* ===== MEMBER SECTION ===== */}
        {section==="member"&&(
          <div style={S.card}>
            <div style={{color:th.text,fontWeight:700,fontSize:14,marginBottom:4}}>👤 คะแนนสมาชิกสภา</div>
            <div style={{background:th.bg3,borderRadius:8,padding:"8px 12px",marginBottom:12,color:th.textSub,fontSize:12}}>
              เลือกสูงสุด <strong style={{color:th.text}}>{state.maxSeats}</strong> คน • ไม่ตรวจสอบยอดรวม • คะแนนเดิมแสดงข้างชื่อ
            </div>
            {memberAnyOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 มีผู้สมัครได้คะแนนเกินจำนวนผู้มาใช้สิทธิ ({fmt(voters)}) — ตรวจสอบตัวเลขอีกครั้ง</div>}
            {memberOverLimit&&<div style={{background:"#f59e0b22",border:"1px solid #f59e0b55",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#f59e0b",fontSize:12,fontWeight:700}}>⚠️ ยอดรวมคะแนนสมาชิกสูงกว่าค่าทางทฤษฎีสูงสุด ({fmt(voters)}×{state.maxSeats}={fmt(voters*state.maxSeats)}) — ตรวจสอบตัวเลข</div>}
            {members.map(c=>{
              const t=team(c.teamId);const v=Number(memberV[c.id]||0);const old=ex?.memberVotes?.[c.id]||0;
              const overLimit=v>Number(voters)&&Number(voters)>0;
              return (
                <div key={c.id} style={{display:"flex",alignItems:"center",gap:10,marginBottom:8,background:th.bg3,borderRadius:10,padding:"8px 12px",border:`1px solid ${overLimit?"#dc2626":t.color+"22"}`}}>
                  <div style={{width:30,height:30,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>{c.emoji}</div>
                  <div style={{flex:1}}>
                    <div style={{color:th.text,fontSize:13,fontWeight:600}}>เบอร์ {c.no} {c.name}</div>
                    <Badge color={t.color}>{t.name}</Badge>
                    {ex&&<span style={{color:th.textMuted,fontSize:10,marginLeft:6}}>เดิม: {old}</span>}
                    {overLimit&&<div style={{color:"#ef4444",fontSize:10,marginTop:2}}>🚫 เกินผู้มาใช้สิทธิ</div>}
                  </div>
                  <NI value={v} onChange={val=>setMemberV(p=>({...p,[c.id]:val}))} style={{...S.inp,width:84,textAlign:"center",fontWeight:900,fontSize:22,padding:"6px 4px",borderColor:overLimit?"#dc2626":th.inputBorder,color:overLimit?"#ef4444":th.inputColor}}/>
                </div>
              );
            })}
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginTop:8}}>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>บัตรเสีย {ex?<span>(เดิม {ex?.memberInvalid||0})</span>:null}</label><NI value={memberInv} onChange={setMemberInv} style={{...S.inp,textAlign:"center"}}/></div>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>ไม่ประสงค์ {ex?<span>(เดิม {ex?.memberNoVote||0})</span>:null}</label><NI value={memberNV} onChange={setMemberNV} style={{...S.inp,textAlign:"center"}}/></div>
            </div>
            <div style={{color:th.textMuted,fontSize:11,marginTop:8}}>รวมคะแนนที่กรอก: {memberTotal}</div>
            <button onClick={submitMember} style={{...S.btn("#7c3aed"),width:"100%",marginTop:14,padding:"14px",fontSize:16}}>📤 ส่งคะแนนสมาชิก</button>
          </div>
        )}
      </div>
    </div>
  );
}

function ScoreModal({modal,state,onSave,onClose,S,setState,team}) {
  const {did,u}=modal;const th=S.th;
  const district=state.districts.find(d=>d.id===did);
  const members=state.memberCandidates.filter(c=>c.districtId===did);
  const ex=state.scores[gk(did,u)]||{};
  const [step,setStep]=useState("voters");
  const [voters,setVoters]=useState(ex.voters||0);
  const [reporter,setReporter]=useState(ex.reporter||"Admin");
  const [mayorV,setMayorV]=useState(()=>{const mv={};state.mayorCandidates.forEach(m=>mv[m.id]=ex.mayorVotes?.[m.id]||0);return mv;});
  const [mayorInv,setMayorInv]=useState(ex.mayorInvalid||0);
  const [mayorNV,setMayorNV]=useState(ex.mayorNoVote||0);
  const [memberV,setMemberV]=useState(()=>{const mv={};members.forEach(c=>mv[c.id]=ex.memberVotes?.[c.id]||0);return mv;});
  const [memberInv,setMemberInv]=useState(ex.memberInvalid||0);
  const [memberNV,setMemberNV]=useState(ex.memberNoVote||0);
  const regV=district?.totalVoters?.[u]||0;
  const mayorTotal=Object.values(mayorV).reduce((a,b)=>a+Number(b),0)+Number(mayorInv)+Number(mayorNV);
  const mayorDiff=Number(voters)-mayorTotal;const mayorDone=mayorDiff===0&&Number(voters)>0;
  const memberTotal=Object.values(memberV).reduce((a,b)=>a+Number(b),0);
  const mayorOverVoters=state.mayorCandidates.some(m=>Number(mayorV[m.id]||0)>Number(voters)&&Number(voters)>0);
  const mayorInvalidOverVoters=(Number(mayorInv)+Number(mayorNV))>Number(voters)&&Number(voters)>0;
  const memberOverLimit=Number(voters)>0&&memberTotal>Number(voters)*state.maxSeats;
  const memberAnyOverVoters=members.some(c=>Number(memberV[c.id]||0)>Number(voters)&&Number(voters)>0);
  function save(rm,rmem){onSave(did,u,{voters,reporter,mayorVotes:{...mayorV},mayorInvalid:mayorInv,mayorNoVote:mayorNV,memberVotes:{...memberV},memberInvalid:memberInv,memberNoVote:memberNV},rm,rmem);onClose();}
  return (
    <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,.85)",zIndex:600,display:"flex",alignItems:"center",justifyContent:"center",padding:16}}>
      <div style={{background:th.bg2,borderRadius:20,padding:20,width:"100%",maxWidth:560,maxHeight:"90vh",overflowY:"auto",border:`1px solid ${th.border}`}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:14}}>
          <div><div style={{color:th.text,fontWeight:800,fontSize:15}}>📝 กรอกคะแนน (Admin)</div><div style={{color:th.textMuted,fontSize:12}}>{district?.name} — {getUnitName(state,did,u)}</div></div>
          <button onClick={onClose} style={{background:"none",border:"none",color:th.textMuted,cursor:"pointer",fontSize:22}}>✕</button>
        </div>
        <div style={{display:"flex",gap:6,marginBottom:14}}>
          {[["voters","ผู้ใช้สิทธิ"],["mayor","นายก"],["member","สมาชิก"]].map(([s,l])=><button key={s} onClick={()=>setStep(s)} style={{...S.tab(step===s),flex:1,fontSize:12}}>{l}</button>)}
        </div>
        {step==="voters"&&(
          <div>
            <label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>👤 ผู้กรอก</label>
            <input value={reporter} onChange={e=>setReporter(e.target.value)} style={{...S.inp,marginBottom:10}}/>
            {regV>0&&<div style={{background:th.bg3,borderRadius:8,padding:"8px 12px",marginBottom:10,display:"flex",justifyContent:"space-between"}}><span style={{color:th.textSub,fontSize:13}}>ผู้มีสิทธิ</span><span style={{color:"#60a5fa",fontWeight:800}}>{fmt(regV)} คน</span></div>}
            <label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>ผู้มาใช้สิทธิ</label>
            <NI value={voters} onChange={setVoters} style={{...S.inp,fontSize:34,textAlign:"center",fontWeight:900,height:66}}/>
            {regV>0&&voters>0&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginTop:10}}><StatBox label="อัตราใช้สิทธิ" value={`${pct(voters,regV)}%`} color="#10b981" th={th}/><StatBox label="ยังไม่มาใช้" value={fmt(regV-voters)} color="#f59e0b" th={th}/></div>}
            <button onClick={()=>setStep("mayor")} style={{...S.btn(),width:"100%",marginTop:12,padding:"11px",fontSize:14}}>ถัดไป →</button>
          </div>
        )}
        {step==="mayor"&&(
          <div>
            <div style={{background:th.bg3,borderRadius:10,padding:"10px 12px",marginBottom:12}}>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{color:th.textSub,fontSize:13}}>นับแล้ว <strong>{mayorTotal}</strong> / <strong>{voters}</strong></span><span style={{color:mayorDone?"#10b981":mayorDiff<0?"#ef4444":"#f59e0b",fontWeight:700,fontSize:13}}>{mayorDone?"✅ ครบ":mayorDiff>0?`เหลือ ${mayorDiff}`:`เกิน ${Math.abs(mayorDiff)}`}</span></div>
              {voters>0&&<Bar pct={mayorTotal/voters*100} color={mayorDone?"#10b981":"#f59e0b"} h={7} bg={th.progBg}/>}
            </div>
            {mayorOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 มีผู้สมัครนายกได้คะแนนเกินจำนวนผู้มาใช้สิทธิ ({fmt(voters)}) — ตรวจสอบตัวเลขอีกครั้ง</div>}
            {mayorInvalidOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 บัตรเสีย + ไม่ประสงค์ลงคะแนน เกินจำนวนผู้มาใช้สิทธิ — ตรวจสอบตัวเลขอีกครั้ง</div>}
            {state.mayorCandidates.map(m=>{const t=team(m.teamId);const v=Number(mayorV[m.id]||0);const overLimit=v>Number(voters)&&Number(voters)>0;return(
              <div key={m.id} style={{background:th.bg3,borderRadius:12,padding:"10px 12px",marginBottom:8,border:`1px solid ${overLimit?"#dc2626":t.color+"33"}`}}>
                <div style={{display:"flex",alignItems:"center",gap:10}}>
                  <div style={{width:34,height:34,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18,flexShrink:0}}>{m.emoji}</div>
                  <div style={{flex:1}}><div style={{color:th.text,fontWeight:700,fontSize:13}}>เบอร์ {m.no} {m.name}</div><Badge color={t.color}>{t.name}</Badge></div>
                  <NI value={v} onChange={val=>setMayorV(p=>({...p,[m.id]:val}))} style={{...S.inp,width:88,textAlign:"center",fontWeight:900,fontSize:24,padding:"6px 4px",borderColor:overLimit?"#dc2626":th.inputBorder,color:overLimit?"#ef4444":th.inputColor}}/>
                </div>
                {overLimit&&<div style={{color:"#ef4444",fontSize:11,marginTop:6}}>🚫 เกินจำนวนผู้มาใช้สิทธิ ({fmt(voters)})</div>}
                {v>0&&mayorTotal>0&&<Bar pct={(v/mayorTotal)*100} color={t.color} h={5} bg={th.progBg}/>}
              </div>
            );})}
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginTop:8}}>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>บัตรเสีย</label><NI value={mayorInv} onChange={setMayorInv} style={{...S.inp,textAlign:"center"}}/></div>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>ไม่ประสงค์</label><NI value={mayorNV} onChange={setMayorNV} style={{...S.inp,textAlign:"center"}}/></div>
            </div>
            <div style={{display:"flex",gap:8,marginTop:12}}>
              <button onClick={()=>setStep("voters")} style={{...S.btn("#475569"),flex:1}}>← ย้อน</button>
              <button onClick={()=>setStep("member")} style={{...S.btn(),flex:2,padding:"10px"}}>ถัดไป →</button>
            </div>
            <button onClick={()=>save(mayorDone,false)} style={{...S.btn(mayorDone?"#10b981":"#f59e0b",mayorDone?"#fff":"#000"),width:"100%",marginTop:8,padding:"10px"}}>💾 บันทึกนายก {mayorDone?"✅":""}</button>
          </div>
        )}
        {step==="member"&&(
          <div>
            {memberAnyOverVoters&&<div style={{background:"#dc262622",border:"1px solid #dc262655",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#ef4444",fontSize:12,fontWeight:700}}>🚫 มีผู้สมัครสมาชิกได้คะแนนเกินจำนวนผู้มาใช้สิทธิ ({fmt(voters)}) — ตรวจสอบตัวเลขอีกครั้ง</div>}
            {memberOverLimit&&<div style={{background:"#f59e0b22",border:"1px solid #f59e0b55",borderRadius:8,padding:"8px 12px",marginBottom:10,color:"#f59e0b",fontSize:12,fontWeight:700}}>⚠️ ยอดรวมคะแนนสมาชิก ({fmt(memberTotal)}) สูงกว่าค่าทางทฤษฎีสูงสุด ({fmt(voters)}×{state.maxSeats}={fmt(voters*state.maxSeats)}) — ตรวจสอบตัวเลข</div>}
            {members.map(c=>{const t=team(c.teamId);const v=Number(memberV[c.id]||0);const overLimit=v>Number(voters)&&Number(voters)>0;return(
              <div key={c.id} style={{display:"flex",alignItems:"center",gap:10,marginBottom:8,background:th.bg3,borderRadius:10,padding:"8px 10px",border:`1px solid ${overLimit?"#dc2626":t.color+"22"}`}}>
                <div style={{width:30,height:30,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:15}}>{c.emoji}</div>
                <div style={{flex:1}}><div style={{color:th.text,fontSize:13,fontWeight:600}}>เบอร์ {c.no} {c.name}</div><Badge color={t.color}>{t.name}</Badge>{overLimit&&<div style={{color:"#ef4444",fontSize:10,marginTop:2}}>🚫 เกินผู้มาใช้สิทธิ</div>}</div>
                <NI value={v} onChange={val=>setMemberV(p=>({...p,[c.id]:val}))} style={{...S.inp,width:84,textAlign:"center",fontWeight:900,fontSize:22,padding:"6px 4px",borderColor:overLimit?"#dc2626":th.inputBorder,color:overLimit?"#ef4444":th.inputColor}}/>
              </div>
            );})}
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginTop:8}}>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>บัตรเสีย</label><NI value={memberInv} onChange={setMemberInv} style={{...S.inp,textAlign:"center"}}/></div>
              <div><label style={{color:th.textMuted,fontSize:12,display:"block",marginBottom:4}}>ไม่ประสงค์</label><NI value={memberNV} onChange={setMemberNV} style={{...S.inp,textAlign:"center"}}/></div>
            </div>
            <div style={{display:"flex",gap:8,marginTop:12}}>
              <button onClick={()=>setStep("mayor")} style={{...S.btn("#475569"),flex:1}}>← นายก</button>
              <button onClick={()=>save(false,true)} style={{...S.btn("#10b981"),flex:2,padding:"10px"}}>💾 บันทึกสมาชิก</button>
            </div>
            <button onClick={()=>save(mayorDone,true)} style={{...S.btn("#7c3aed"),width:"100%",marginTop:8,padding:"10px"}}>💾 บันทึกทั้งหมด</button>
          </div>
        )}
      </div>
    </div>
  );
}

function AdminView({state,setState,tab,setTab,mayorResults,memberByDistrict,totalMayorVotes,voterStats,pendingApprovals,approveMayor,approveMember,rejectScore,team,S,setModal,resetAll}) {
  const th=S.th;
  const {totalUnits,doneUnits}=voterStats;
  const progPct=totalUnits>0?(doneUnits/totalUnits)*100:0;
  const tabs=[{id:"dashboard",l:"📊 ภาพรวม"},{id:"pending",l:`⏳ รอยืนยัน${pendingApprovals.length>0?` (${pendingApprovals.length})`:""}`},{id:"score",l:"📝 กรอก(Admin)"},{id:"results",l:"🏆 ผลคะแนน"},{id:"council",l:"🏛️ สภา"},{id:"export",l:"📤 Export"},{id:"manage",l:"⚙️ จัดการ"},{id:"log",l:"📋 ประวัติ"}];
  return (
    <div>
      <AnnouncementBanner state={state} S={S}/>
      <div style={{background:th.hdrBg,borderBottom:`1px solid ${th.border}`,padding:"14px 20px"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:10}}>
          <div><h1 style={{color:"#60a5fa",margin:0,fontSize:17,fontWeight:800}}>🏛️ {state.electionName}</h1><div style={{color:th.textMuted,fontSize:12}}>{state.municipality} • ผู้ดูแลระบบ</div></div>
          {pendingApprovals.length>0&&<div style={{background:"#f59e0b22",border:"1px solid #f59e0b55",borderRadius:8,padding:"4px 12px",color:"#f59e0b",fontWeight:700,fontSize:13}}>⏳ รอยืนยัน {pendingApprovals.length} รายการ</div>}
        </div>
        <div style={{background:"#1e3a5f55",border:"1px solid #1e3a5f",borderRadius:8,padding:"5px 12px",marginTop:8,color:"#60a5fa",fontSize:11,textAlign:"center"}}>
          📊 ผลคะแนนที่แสดงในระบบนี้เป็นการนับอย่างไม่เป็นทางการ
        </div>
        <div style={{marginTop:10}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{color:th.textMuted,fontSize:12}}>นับเสร็จ {doneUnits}/{totalUnits} หน่วย</span><span style={{color:"#10b981",fontSize:12,fontWeight:700}}>{progPct.toFixed(1)}%</span></div>
          <Bar pct={progPct} color="#10b981" h={6} bg={th.progBg}/>
        </div>
        <div style={{display:"flex",gap:6,marginTop:12,overflowX:"auto",paddingBottom:4}}>
          {tabs.map(t=><button key={t.id} onClick={()=>setTab(t.id)} style={{...S.tab(tab===t.id),whiteSpace:"nowrap"}}>{t.l}</button>)}
        </div>
      </div>
      <div style={{padding:"16px 20px",maxWidth:1200,margin:"0 auto"}}>
        {tab==="dashboard"&&<AdminDash state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} voterStats={voterStats} pendingApprovals={pendingApprovals} team={team} S={S}/>}
        {tab==="pending"&&<PendingApproval pending={pendingApprovals} approveMayor={approveMayor} approveMember={approveMember} rejectScore={rejectScore} state={state} team={team} S={S}/>}
        {tab==="score"&&<AdminScoreGrid state={state} setModal={setModal} S={S} approveMember={approveMember}/>}
        {tab==="results"&&<ResultsView state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} team={team} S={S}/>}
        {tab==="council"&&<CouncilView state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} team={team} S={S} setState={setState}/>}
        {tab==="export"&&<ExportView state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} voterStats={voterStats} team={team} S={S}/>}
        {tab==="manage"&&<ManageView state={state} setState={setState} team={team} S={S} resetAll={resetAll}/>}
        {tab==="log"&&<LogView state={state} S={S}/>}
      </div>
    </div>
  );
}

function AdminDash({state,mayorResults,memberByDistrict,totalMayorVotes,voterStats,pendingApprovals,team,S}) {
  const th=S.th;const {totalReg,totalCame,totalUnits,doneUnits}=voterStats;
  const leader=mayorResults[0],second=mayorResults[1];const lt=leader?team(leader.teamId):{color:"#3b82f6"};
  return (
    <div>
      {leader&&leader.totalVotes>0&&(
        <div style={{background:`linear-gradient(135deg,${lt.color}22,${th.bg2})`,border:`1px solid ${lt.color}44`,borderRadius:16,padding:18,marginBottom:16,display:"flex",alignItems:"center",gap:14}}>
          <div style={{width:56,height:56,borderRadius:"50%",background:lt.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:28}}>{leader.emoji}</div>
          <div style={{flex:1}}><div style={{color:"#fbbf24",fontSize:11,fontWeight:700}}>🥇 ผู้นำนายก Real-time</div><div style={{color:th.text,fontSize:18,fontWeight:800}}>เบอร์ {leader.no} {leader.name}</div><div style={{color:th.textSub,fontSize:13}}>{fmt(leader.totalVotes)} คะแนน{second&&second.totalVotes>0?` • นำ ${fmt(leader.totalVotes-second.totalVotes)}`:""}</div></div>
          <div style={{textAlign:"right"}}><div style={{color:"#fbbf24",fontSize:26,fontWeight:900}}>{totalMayorVotes>0?pct(leader.totalVotes,totalMayorVotes):0}%</div></div>
        </div>
      )}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10,marginBottom:16}}>
        {[["ผู้มีสิทธิทั้งหมด",fmt(totalReg),"#60a5fa"],["ผู้มาใช้สิทธิ",fmt(totalCame),"#10b981"],["อัตราใช้สิทธิ",`${pct(totalCame,totalReg)}%`,"#fbbf24"],["รอยืนยัน",pendingApprovals.length,"#f59e0b"],["หน่วยเสร็จ",`${doneUnits}/${totalUnits}`,"#10b981"],["คะแนนนายกรวม",fmt(totalMayorVotes),"#8b5cf6"],["ผู้สมัครนายก",state.mayorCandidates.length,"#ec4899"],["ผู้สมัครสมาชิก",state.memberCandidates.length,"#06b6d4"]].map(([l,v,c])=>(
          <div key={l} style={{...S.cardSm}}><div style={{color:c,fontSize:19,fontWeight:800}}>{v}</div><div style={{color:th.textMuted,fontSize:11}}>{l}</div></div>
        ))}
      </div>
      <div style={{...S.card,marginBottom:14}}>
        <div style={{color:th.textSub,fontWeight:700,marginBottom:12}}>📊 คะแนนนายก</div>
        {mayorResults.map((m,i)=>{const t=team(m.teamId);const p=totalMayorVotes>0?(m.totalVotes/totalMayorVotes)*100:0;return(
          <div key={m.id} style={{marginBottom:12}}>
            <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{color:th.text,fontSize:13}}>{["🥇","🥈","🥉"][i]||""} เบอร์ {m.no} {m.name}</span><span style={{color:t.color,fontWeight:700}}>{fmt(m.totalVotes)} ({p.toFixed(1)}%)</span></div>
            <Bar pct={p} color={t.color} h={10} bg={th.progBg}/>
          </div>
        );})}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(250px,1fr))",gap:12}}>
        {state.districts.map(d=>(
          <div key={d.id} style={S.card}>
            <div style={{color:"#60a5fa",fontWeight:700,marginBottom:10,fontSize:13}}>🗺️ {d.name}</div>
            {(memberByDistrict[d.id]||[]).slice(0,state.maxSeats).map((c,i)=>{const t=team(c.teamId);return(
              <div key={c.id} style={{display:"flex",alignItems:"center",gap:7,marginBottom:7}}>
                <span style={{color:"#fbbf24",fontWeight:900,width:18,fontSize:12}}>{i+1}</span>
                <div style={{width:24,height:24,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12}}>{c.emoji}</div>
                <div style={{flex:1,color:th.text,fontSize:12,fontWeight:600}}>เบอร์ {c.no} {c.name}</div>
                <span style={{color:t.color,fontWeight:700,fontSize:12}}>{fmt(c.totalVotes)}</span>
              </div>
            );})}
          </div>
        ))}
      </div>
    </div>
  );
}

function PendingApproval({pending,approveMayor,approveMember,rejectScore,state,team,S}) {
  const th=S.th;
  if(pending.length===0) return <div style={{...S.card,textAlign:"center",padding:40}}><div style={{fontSize:48,marginBottom:10}}>✅</div><div style={{color:th.text,fontWeight:700,fontSize:17}}>ไม่มีคะแนนรอยืนยัน</div></div>;
  return (
    <div>
      <h2 style={{color:th.text,marginTop:0,fontSize:17}}>⏳ รอยืนยัน ({pending.length} รายการ)</h2>
      {pending.map(({did,u,dName,unitName,s,kind})=>{
        const regV=state.districts.find(d=>d.id===did)?.totalVoters?.[u]||0;
        const mTotal=mayorCountTotal(s);
        const isMayor=kind==="mayor";
        return (
          <div key={gk(did,u)+kind} style={{...S.card,border:`2px solid ${isMayor?"#f59e0b44":"#7c3aed44"}`}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:10,marginBottom:14}}>
              <div>
                <div style={{color:th.text,fontWeight:800,fontSize:15}}>📍 {dName} — {unitName}</div>
                <div style={{display:"flex",gap:6,alignItems:"center",marginTop:2}}>
                  <span style={{background:isMayor?"#f59e0b22":"#7c3aed22",color:isMayor?"#f59e0b":"#a78bfa",borderRadius:5,padding:"1px 8px",fontSize:11,fontWeight:700}}>{isMayor?"🏆 คะแนนนายก":"👤 คะแนนสมาชิก"}</span>
                </div>
                <div style={{color:"#60a5fa",fontSize:13,marginTop:4}}>👤 {s.reporter||"ไม่ระบุ"}</div>
                <div style={{color:th.textMuted,fontSize:12}}>{s.submittedAt?new Date(s.submittedAt).toLocaleString("th-TH"):"-"}</div>
              </div>
              <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                {isMayor
                  ?<button onClick={()=>approveMayor(did,u)} style={S.btn("#10b981")}>✅ ยืนยันคะแนนนายก</button>
                  :<button onClick={()=>approveMember(did,u)} style={S.btn("#7c3aed")}>✅ ยืนยันคะแนนสมาชิก</button>
                }
                <button onClick={()=>rejectScore(did,u,kind)} style={S.btn("#dc2626")}>❌ ปฏิเสธ</button>
              </div>
            </div>

            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(110px,1fr))",gap:8,marginBottom:12}}>
              {regV>0&&<StatBox label="ผู้มีสิทธิ" value={fmt(regV)} color="#60a5fa" th={th}/>}
              <StatBox label="ผู้มาใช้สิทธิ" value={fmt(s.voters)} color={th.text} th={th}/>
              {regV>0&&s.voters>0&&<StatBox label="อัตราใช้สิทธิ" value={`${pct(s.voters,regV)}%`} color="#10b981" th={th}/>}
              {isMayor&&<StatBox label="นับนายก" value={`${mTotal}/${s.voters}`} color={mTotal===s.voters&&s.voters>0?"#10b981":"#f59e0b"} th={th}/>}
            </div>

            {isMayor?(
              <div style={{background:th.bg3,borderRadius:10,padding:12}}>
                <div style={{color:th.textSub,fontSize:12,fontWeight:700,marginBottom:8}}>คะแนนนายก</div>
                {state.mayorCandidates.map(m=>{const t=team(m.teamId);const v=s.mayorVotes?.[m.id]||0;return(
                  <div key={m.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:6}}>
                    <div style={{width:22,height:22,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12}}>{m.emoji}</div>
                    <span style={{color:th.text,fontSize:13,flex:1}}>เบอร์ {m.no} {m.name}</span>
                    <span style={{color:t.color,fontWeight:800,fontSize:15}}>{v}</span>
                  </div>
                );})}
                <div style={{display:"flex",gap:12,marginTop:6,fontSize:12,color:th.textMuted}}><span>บัตรเสีย: {s.mayorInvalid||0}</span><span>ไม่ประสงค์: {s.mayorNoVote||0}</span></div>
                {mTotal===s.voters&&s.voters>0
                  ?<div style={{color:"#10b981",fontSize:12,fontWeight:700,marginTop:8}}>✅ คะแนนรวมตรงกับผู้มาใช้สิทธิ — นับเสร็จสมบูรณ์</div>
                  :<div style={{color:"#f59e0b",fontSize:12,fontWeight:700,marginTop:8}}>⚠️ คะแนนรวมไม่เท่ากับผู้มาใช้สิทธิ ({mTotal} ≠ {s.voters})</div>
                }
              </div>
            ):(
              <div style={{background:th.bg3,borderRadius:10,padding:12}}>
                <div style={{color:th.textSub,fontSize:12,fontWeight:700,marginBottom:8}}>คะแนนสมาชิก</div>
                {state.memberCandidates.filter(c=>c.districtId===did).map(c=>{const t=team(c.teamId);const v=s.memberVotes?.[c.id]||0;if(v===0)return null;return(
                  <div key={c.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:6}}>
                    <div style={{width:22,height:22,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12}}>{c.emoji}</div>
                    <span style={{color:th.text,fontSize:13,flex:1}}>เบอร์ {c.no} {c.name}</span>
                    <span style={{color:t.color,fontWeight:800,fontSize:15}}>{v}</span>
                  </div>
                );})}
                <div style={{display:"flex",gap:12,marginTop:6,fontSize:12,color:th.textMuted}}><span>บัตรเสีย: {s.memberInvalid||0}</span><span>ไม่ประสงค์: {s.memberNoVote||0}</span></div>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

function AdminScoreGrid({state,setModal,S,approveMember}) {
  const th=S.th;
  const distSummary=state.districts.map(d=>{let reg=0,came=0,mayorDone=0,memberDone=0;for(let u=0;u<d.units;u++){reg+=d.totalVoters?.[u]||0;const s=state.scores[gk(d.id,u)];came+=s?.voters||0;if(s?.reportedMayor)mayorDone++;if(s?.reportedMember)memberDone++;}return{d,reg,came,mayorDone,memberDone};});
  return (
    <div>
      <div style={{...S.card,overflowX:"auto",marginBottom:14}}>
        <div style={{color:th.textSub,fontWeight:700,marginBottom:10,fontSize:13}}>📊 สรุปผู้ใช้สิทธิทุกเขต</div>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
          <thead><tr>{["เขต","ผู้มีสิทธิ","ผู้มาใช้","อัตรา%","นายกเสร็จ","สมาชิกเสร็จ"].map(h=><th key={h} style={{padding:"5px 10px",textAlign:h==="เขต"?"left":"right",borderBottom:`1px solid ${th.border}`,color:th.textMuted,fontSize:11}}>{h}</th>)}</tr></thead>
          <tbody>{distSummary.map(({d,reg,came,mayorDone,memberDone})=>(
            <tr key={d.id} style={{borderBottom:`1px solid ${th.border}44`}}>
              <td style={{padding:"6px 10px",color:"#60a5fa",fontWeight:600}}>{d.name}</td>
              <td style={{padding:"6px 10px",color:th.textSub,textAlign:"right"}}>{fmt(reg)}</td>
              <td style={{padding:"6px 10px",color:th.text,fontWeight:700,textAlign:"right"}}>{fmt(came)}</td>
              <td style={{padding:"6px 10px",textAlign:"right"}}><span style={{color:reg>0?"#10b981":th.textMuted,fontWeight:700}}>{reg>0?`${pct(came,reg)}%`:"—"}</span></td>
              <td style={{padding:"6px 10px",textAlign:"right",color:mayorDone===d.units?"#10b981":th.textSub,fontWeight:mayorDone===d.units?700:400}}>{mayorDone}/{d.units}</td>
              <td style={{padding:"6px 10px",textAlign:"right",color:memberDone===d.units?"#a78bfa":th.textSub,fontWeight:memberDone===d.units?700:400}}>{memberDone}/{d.units}</td>
            </tr>
          ))}</tbody>
        </table>
      </div>

      <div style={{display:"flex",gap:14,marginBottom:14,flexWrap:"wrap",fontSize:11,color:th.textMuted,alignItems:"center"}}>
        <span style={{fontWeight:700,color:th.textSub}}>สัญลักษณ์สถานะ:</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><div style={{width:7,height:7,borderRadius:"50%",background:"#10b981"}}/>นายกเสร็จแล้ว</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><div style={{width:7,height:7,borderRadius:"50%",background:"#7c3aed"}}/>สมาชิกเสร็จแล้ว</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><div style={{width:7,height:7,borderRadius:"50%",background:"#f59e0b"}}/>รอยืนยัน</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><div style={{width:7,height:7,borderRadius:"50%",background:"#3b82f6"}}/>ยืนยันแล้ว(ไม่ครบ)</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><div style={{width:7,height:7,borderRadius:"50%",background:"#6b7280"}}/>ยังไม่กรอก</span>
        <span style={{color:th.textMuted}}>(จุดซ้าย=นายก, จุดขวา=สมาชิก)</span>
      </div>

      {state.districts.map(d=>(
        <div key={d.id} style={{...S.card,marginBottom:14}}>
          <h3 style={{color:"#60a5fa",margin:"0 0 12px",fontSize:14}}>🗺️ {d.name}</h3>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(195px,1fr))",gap:10}}>
            {Array.from({length:d.units}).map((_,u)=>{
              const k=gk(d.id,u);const s=state.scores[k];const regV=d.totalVoters?.[u]||0;const v=s?.voters||0;
              const mayorTotal=mayorCountTotal(s);
              const isMayorDone=s?.reportedMayor;const isMayorPending=s?.pendingMayor&&!isMayorDone;
              const isMayorComplete=isUnitComplete(s);
              const isMemberDone=s?.reportedMember;const isMemberPending=s?.pendingMember&&!isMemberDone;
              const mayorDotColor=!v?"#6b7280":isMayorPending?"#f59e0b":(isMayorDone&&isMayorComplete)?"#10b981":isMayorDone?"#3b82f6":"#6b7280";
              const memberDotColor=!v?"#6b7280":isMemberPending?"#f59e0b":isMemberDone?"#7c3aed":"#6b7280";
              return (
                <div key={u} style={{background:th.bg3,borderRadius:12,padding:10,border:`1px solid ${(isMayorDone&&isMayorComplete)||isMemberDone?"#10b98144":th.border}`}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:6}}>
                    <div><div style={{color:th.text,fontWeight:700,fontSize:12}}>{getUnitName(state,d.id,u)}</div>{s?.reporter&&<div style={{color:"#60a5fa",fontSize:10}}>👤 {s.reporter}</div>}</div>
                    <div style={{display:"flex",gap:4}}>
                      <div title="สถานะนายก" style={{width:8,height:8,borderRadius:"50%",background:mayorDotColor,marginTop:3}}/>
                      <div title="สถานะสมาชิก" style={{width:8,height:8,borderRadius:"50%",background:memberDotColor,marginTop:3}}/>
                    </div>
                  </div>
                  <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:4,marginBottom:8}}>
                    <div style={{background:th.bg2,borderRadius:6,padding:"4px 7px",fontSize:10}}><div style={{color:th.textMuted}}>ผู้มีสิทธิ</div><div style={{color:"#60a5fa",fontWeight:700}}>{regV>0?fmt(regV):"—"}</div></div>
                    <div style={{background:th.bg2,borderRadius:6,padding:"4px 7px",fontSize:10}}><div style={{color:th.textMuted}}>ผู้มาใช้</div><div style={{color:v?th.text:th.textMuted,fontWeight:700}}>{v?fmt(v):"—"}</div></div>
                    {regV>0&&v>0&&<div style={{background:th.bg2,borderRadius:6,padding:"4px 7px",fontSize:10}}><div style={{color:th.textMuted}}>อัตรา</div><div style={{color:"#10b981",fontWeight:700}}>{pct(v,regV)}%</div></div>}
                    {v>0&&mayorTotal>0&&<div style={{background:th.bg2,borderRadius:6,padding:"4px 7px",fontSize:10}}><div style={{color:th.textMuted}}>นับนายก</div><div style={{color:isMayorDone?"#10b981":"#f59e0b",fontWeight:700}}>{pct(mayorTotal,v)}%</div></div>}
                  </div>
                  <div style={{display:"flex",gap:4,flexWrap:"wrap",marginBottom:8}}>
                    {isMayorPending&&<span style={{background:"#f59e0b22",color:"#f59e0b",borderRadius:4,padding:"0 5px",fontSize:9,fontWeight:700}}>⏳ นายกรอยืนยัน</span>}
                    {isMayorDone&&isMayorComplete&&<span style={{background:"#10b98122",color:"#10b981",borderRadius:4,padding:"0 5px",fontSize:9,fontWeight:700}}>✅ นายกเสร็จแล้ว</span>}
                    {isMayorDone&&!isMayorComplete&&<span style={{background:"#3b82f622",color:"#3b82f6",borderRadius:4,padding:"0 5px",fontSize:9,fontWeight:700}}>📊 นายกยืนยันแล้ว (ไม่ครบ)</span>}
                    {isMemberPending&&<span style={{background:"#f59e0b22",color:"#f59e0b",borderRadius:4,padding:"0 5px",fontSize:9,fontWeight:700}}>⏳ สมาชิกรอยืนยัน</span>}
                    {isMemberDone&&<span style={{background:"#7c3aed22",color:"#a78bfa",borderRadius:4,padding:"0 5px",fontSize:9,fontWeight:700}}>✅ สมาชิกเสร็จแล้ว</span>}
                  </div>
                  <button onClick={()=>setModal({did:d.id,u})} style={{...S.btn(v?"#334155":"#2563eb"),width:"100%",fontSize:11,padding:"6px",marginBottom:4}}>{v?"✏️ แก้ไข(Admin)":"➕ กรอก(Admin)"}</button>
                  {v&&!isMemberDone&&<button onClick={()=>approveMember(d.id,u)} style={{...S.btn("#7c3aed"),width:"100%",fontSize:11,padding:"5px"}}>✅ ยืนยันสมาชิกเสร็จแล้ว</button>}
                  {isMemberDone&&<div style={{textAlign:"center",color:"#a78bfa",fontSize:10,fontWeight:700}}>✅ สมาชิกยืนยันแล้ว</div>}
                </div>
              );
            })}
          </div>
        </div>
      ))}
    </div>
  );
}

function ResultsView({state,mayorResults,memberByDistrict,totalMayorVotes,team,S}) {
  const [tab,setTab]=useState("mayor");const th=S.th;
  return (
    <div>
      <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
        <button onClick={()=>setTab("mayor")} style={{...S.tab(tab==="mayor")}}>🏆 นายก</button>
        {state.districts.map(d=><button key={d.id} onClick={()=>setTab(d.id)} style={{...S.tab(tab===d.id)}}>{d.name}</button>)}
      </div>
      {tab==="mayor"&&mayorResults.map((m,i)=>{const t=team(m.teamId);const p=totalMayorVotes>0?(m.totalVotes/totalMayorVotes)*100:0;return(
        <div key={m.id} style={{...S.card,...teamCardStyle(t,i===0?t.color+"11":th.bg2),border:`1px solid ${i===0?t.color+"55":th.border}`,marginBottom:10}}>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            <span style={{fontSize:22,fontWeight:900,color:"#fbbf24",width:30}}>{i+1}</span>
            <div style={{width:46,height:46,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:24}}>{m.emoji}</div>
            <div style={{flex:1}}>
              <div style={{display:"flex",gap:7,alignItems:"center",marginBottom:3}}><span style={{color:th.text,fontSize:14,fontWeight:700}}>เบอร์ {m.no} {m.name}</span>{i===0&&<span style={{background:"#fbbf24",color:"#000",borderRadius:8,padding:"0 7px",fontSize:9,fontWeight:800}}>🥇 นำ</span>}</div>
              <Badge color={t.color}>{t.name}</Badge>
              {i>0&&m.totalVotes>0&&<span style={{color:"#f59e0b",fontSize:12,marginLeft:8}}>ตามอยู่ {fmt(mayorResults[0].totalVotes-m.totalVotes)} คะแนน</span>}
              <Bar pct={p} color={t.color} h={10} bg={th.progBg}/>
            </div>
            <div style={{textAlign:"right"}}><div style={{color:t.color,fontSize:20,fontWeight:900}}>{fmt(m.totalVotes)}</div><div style={{color:th.textMuted,fontSize:12}}>{p.toFixed(1)}%</div></div>
          </div>
        </div>
      );})}
      {state.districts.map(d=>tab===d.id&&(
        <div key={d.id}>{(memberByDistrict[d.id]||[]).map((c,i)=>{const t=team(c.teamId);const isW=i<state.maxSeats;const tot=(memberByDistrict[d.id]||[]).reduce((a,x)=>a+x.totalVotes,0);const p=tot>0?(c.totalVotes/tot)*100:0;return(
          <div key={c.id} style={{...S.cardSm,marginBottom:8,border:`1px solid ${isW?t.color+"44":th.border}`,opacity:isW?1:0.6}}>
            <div style={{display:"flex",alignItems:"center",gap:10}}>
              <span style={{color:isW?"#fbbf24":"#475569",fontWeight:900,width:22,fontSize:14}}>{i+1}</span>
              <div style={{width:32,height:32,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:16}}>{c.emoji}</div>
              <div style={{flex:1}}>
                <div style={{display:"flex",gap:5,alignItems:"center"}}><span style={{color:th.text,fontWeight:600,fontSize:13}}>เบอร์ {c.no} {c.name}</span>{isW&&<span style={{background:"#10b981",color:"#fff",borderRadius:6,padding:"0 5px",fontSize:9,fontWeight:800}}>✓ ชนะ</span>}</div>
                <Badge color={t.color}>{t.name}</Badge>
                <Bar pct={p} color={t.color} h={6} bg={th.progBg}/>
              </div>
              <div style={{textAlign:"right"}}><div style={{color:isW?t.color:th.textSub,fontWeight:800,fontSize:15}}>{fmt(c.totalVotes)}</div><div style={{color:th.textMuted,fontSize:11}}>{p.toFixed(1)}%</div></div>
            </div>
          </div>
        );})}
        </div>
      ))}
    </div>
  );
}

function CouncilView({state,mayorResults,memberByDistrict,team,S,setState}) {
  const th=S.th;const winner=mayorResults[0];const mayorData=state.mayorCandidates.find(m=>m.id===winner?.id)||winner;const t=winner?team(winner.teamId):{color:"#6b7280"};
  const positions=[["councilTitle","👑 นายกเทศมนตรี"],["deputy1","🤝 รองนายก 1"],["deputy2","🤝 รองนายก 2"],["secretary","📋 เลขานุการ"],["advisor","💡 ที่ปรึกษา"]];
  const [editing,setEditing]=useState(null);const [tmp,setTmp]=useState("");
  function edit(k,v){setEditing(k);setTmp(v||"");}
  function save(k){setState(p=>{const n=deepClone(p);const i=n.mayorCandidates.findIndex(m=>m.id===winner?.id);if(i>=0)n.mayorCandidates[i][k]=tmp;return n;});setEditing(null);}
  if(!winner) return <div style={{color:th.textMuted}}>ยังไม่มีข้อมูล</div>;
  return (
    <div>
      <h2 style={{color:th.text,marginTop:0}}>🏛️ ที่นั่งในสภาเทศบาล</h2>
      <div style={{...S.card,border:`1px solid ${t.color}44`,marginBottom:16}}>
        <div style={{color:"#fbbf24",fontSize:12,fontWeight:700,marginBottom:12}}>คณะผู้บริหาร — {t.name}</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(170px,1fr))",gap:10}}>
          {positions.map(([k,l])=>(
            <div key={k} style={{background:th.bg3,borderRadius:10,padding:12}}>
              <div style={{color:th.textMuted,fontSize:11,marginBottom:4}}>{l}</div>
              {editing===k?(<div><input value={tmp} onChange={e=>setTmp(e.target.value)} style={{...S.inp,marginBottom:6,fontSize:13}}/><div style={{display:"flex",gap:4}}><button onClick={()=>save(k)} style={{...S.btn("#10b981"),fontSize:11,padding:"3px 8px"}}>บันทึก</button><button onClick={()=>setEditing(null)} style={{...S.btn("#475569"),fontSize:11,padding:"3px 8px"}}>ยกเลิก</button></div></div>
              ):(<div><div style={{color:th.text,fontWeight:600,fontSize:13,marginBottom:4}}>{k==="councilTitle"?mayorData?.name:(mayorData?.[k]||"—")}</div>{k!=="councilTitle"&&<button onClick={()=>edit(k,mayorData?.[k])} style={{background:"none",border:`1px solid ${th.border}`,color:th.textMuted,borderRadius:5,padding:"2px 7px",cursor:"pointer",fontSize:10,fontFamily:"Sarabun,sans-serif"}}>✏️ แก้ไข</button>}</div>)}
            </div>
          ))}
        </div>
      </div>
      {state.districts.map(d=>(
        <div key={d.id} style={{...S.card,marginBottom:10}}>
          <div style={{color:"#60a5fa",fontWeight:700,fontSize:13,marginBottom:10}}>🗺️ {d.name} — สมาชิกสภา ({state.maxSeats} ที่นั่ง)</div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(150px,1fr))",gap:8}}>
            {(memberByDistrict[d.id]||[]).slice(0,state.maxSeats).map((c,i)=>{const t2=team(c.teamId);return(
              <div key={c.id} style={{background:th.bg3,borderRadius:10,padding:10,border:`1px solid ${t2.color}33`}}>
                <div style={{color:"#fbbf24",fontSize:10,marginBottom:3}}>อันดับ {i+1}</div>
                <div style={{width:26,height:26,borderRadius:"50%",background:t2.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:14,marginBottom:3}}>{c.emoji}</div>
                <div style={{color:th.text,fontSize:11,fontWeight:600}}>เบอร์ {c.no} {c.name}</div>
                <Badge color={t2.color}>{t2.name}</Badge>
                <div style={{color:t2.color,fontWeight:700,fontSize:13,marginTop:3}}>{fmt(c.totalVotes)}</div>
              </div>
            );})}
          </div>
        </div>
      ))}
    </div>
  );
}

function ManageView({state,setState,team,S,resetAll}) {
  const [sub,setSub]=useState("election");
  const tabs=[{id:"election",l:"🏛️ การเลือกตั้ง"},{id:"teams",l:"🎨 ทีม"},{id:"mayor",l:"👤 นายก"},{id:"members",l:"👥 สมาชิก"},{id:"districts",l:"🗺️ เขต/หน่วย"},{id:"unitusers",l:"🔑 ผู้กรอกหน่วย"},{id:"admins",l:"🛡️ ผู้ดูแลระบบ"},{id:"announce",l:"📣 ประกาศ"},{id:"notify",l:"🔔 แจ้งเตือน"},{id:"reset",l:"🔴 รีเซ็ต"}];
  return (
    <div>
      <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
        {tabs.map(t=><button key={t.id} onClick={()=>setSub(t.id)} style={{...S.tab(sub===t.id)}}>{t.l}</button>)}
      </div>
      {sub==="election"&&<ElectionSettings state={state} setState={setState} S={S}/>}
      {sub==="teams"&&<TeamManage state={state} setState={setState} S={S}/>}
      {sub==="mayor"&&<MayorManage state={state} setState={setState} team={team} S={S}/>}
      {sub==="members"&&<MemberManage state={state} setState={setState} team={team} S={S}/>}
      {sub==="districts"&&<DistrictManage state={state} setState={setState} S={S}/>}
      {sub==="unitusers"&&<UnitUserManage state={state} setState={setState} S={S}/>}
      {sub==="admins"&&<AdminAccountManage state={state} setState={setState} S={S}/>}
      {sub==="announce"&&<AnnouncementManage state={state} setState={setState} S={S}/>}
      {sub==="notify"&&<NotifySettings state={state} setState={setState} S={S}/>}
      {sub==="reset"&&<div style={{...S.card,border:"1px solid #7f1d1d"}}><h3 style={{color:"#ef4444",marginTop:0}}>⚠️ รีเซ็ตข้อมูล</h3><p style={{color:S.th.textMuted}}>ลบคะแนนทั้งหมด ไม่ลบผู้สมัครและการตั้งค่า</p><button onClick={resetAll} style={S.btn("#dc2626")}>🔴 รีเซ็ตคะแนนทั้งหมด</button></div>}
    </div>
  );
}

function AdminAccountManage({state,setState,S}) {
  const th=S.th;const [nu,setNu]=useState("");const [np,setNp]=useState("");
  function add(){
    if(!nu||!np){alert("กรุณากรอกชื่อผู้ใช้และรหัสผ่าน");return;}
    if(nu.toLowerCase()==="admin"){alert("ชื่อ 'admin' ถูกใช้สำหรับรหัสผ่านหลักแล้ว กรุณาใช้ชื่ออื่น");return;}
    if((state.adminAccounts||[]).some(a=>a.username===nu)){alert("มีชื่อผู้ใช้นี้อยู่แล้ว");return;}
    setState(p=>{const n=deepClone(p);if(!n.adminAccounts)n.adminAccounts=[];n.adminAccounts.push({id:`adm${Date.now()}`,username:nu,password:np,createdAt:new Date().toISOString()});return n;});
    setNu("");setNp("");
  }
  function del(id){if(confirm("ลบผู้ดูแลระบบนี้?"))setState(p=>{const n=deepClone(p);n.adminAccounts=(n.adminAccounts||[]).filter(a=>a.id!==id);return n;});}
  function updPass(id,pass){setState(p=>{const n=deepClone(p);const i=(n.adminAccounts||[]).findIndex(a=>a.id===id);if(i>=0)n.adminAccounts[i].password=pass;return n;});}
  return (
    <div style={S.card}>
      <h3 style={{color:th.text,marginTop:0}}>🛡️ จัดการผู้ดูแลระบบ (Admin)</h3>
      <p style={{color:th.textMuted,fontSize:13,marginBottom:14}}>เพิ่มผู้ดูแลระบบคนอื่นได้ โดยไม่ต้องใช้รหัสผ่านหลัก (เข้าด้วยชื่อผู้ใช้ + รหัสผ่านของตัวเอง)</p>
      <div style={{background:th.bg3,borderRadius:10,padding:12,marginBottom:14}}>
        <div style={{color:th.textSub,fontWeight:700,fontSize:13,marginBottom:8}}>รายชื่อผู้ดูแลเพิ่มเติม ({(state.adminAccounts||[]).length} คน)</div>
        {(state.adminAccounts||[]).length===0&&<div style={{color:th.textMuted,fontSize:13}}>ยังไม่มีผู้ดูแลเพิ่มเติม (ใช้รหัสผ่านหลักเท่านั้น)</div>}
        {(state.adminAccounts||[]).map(a=>(
          <div key={a.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:8,background:th.bg2,borderRadius:8,padding:"8px 12px"}}>
            <span style={{color:"#60a5fa",fontSize:13,fontWeight:600,flex:1}}>👤 {a.username}</span>
            <input type="password" defaultValue={a.password} onBlur={e=>updPass(a.id,e.target.value)} placeholder="รหัสผ่าน" style={{...S.inp,width:120,fontSize:12}}/>
            <button onClick={()=>del(a.id)} style={{...S.btn("#dc2626"),padding:"4px 8px",fontSize:12}}>🗑️</button>
          </div>
        ))}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr auto",gap:8}}>
        <input value={nu} onChange={e=>setNu(e.target.value)} placeholder="ชื่อผู้ใช้ใหม่" style={S.inp}/>
        <input type="password" value={np} onChange={e=>setNp(e.target.value)} placeholder="รหัสผ่าน" style={S.inp}/>
        <button onClick={add} style={S.btn("#10b981")}>➕ เพิ่ม Admin</button>
      </div>
    </div>
  );
}

function AnnouncementManage({state,setState,S}) {
  const th=S.th;const [text,setText]=useState("");const [color,setColor]=useState("#2563eb");
  function add(){
    if(!text.trim())return;
    setState(p=>{const n=deepClone(p);if(!n.announcements)n.announcements=[];n.announcements.push({id:`ann${Date.now()}`,text:text.trim(),color,active:true,createdAt:new Date().toISOString()});return n;});
    setText("");
  }
  function toggle(id){setState(p=>{const n=deepClone(p);const i=(n.announcements||[]).findIndex(a=>a.id===id);if(i>=0)n.announcements[i].active=!n.announcements[i].active;return n;});}
  function del(id){setState(p=>{const n=deepClone(p);n.announcements=(n.announcements||[]).filter(a=>a.id!==id);return n;});}
  return (
    <div style={S.card}>
      <h3 style={{color:th.text,marginTop:0}}>📣 ระบบประกาศ (แสดงทุกหน้า)</h3>
      <p style={{color:th.textMuted,fontSize:13,marginBottom:14}}>ข้อความที่เปิดใช้งาน (active) จะแสดงเป็นแบนเนอร์ด้านบนทุกหน้า ทั้งหน้า Admin และหน้าประชาชน</p>
      <div style={{display:"flex",gap:8,marginBottom:14}}>
        <input value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>e.key==="Enter"&&add()} placeholder="พิมพ์ข้อความประกาศ..." style={{...S.inp,flex:1}}/>
        <input type="color" value={color} onChange={e=>setColor(e.target.value)} style={{width:44,height:40,border:"none",borderRadius:6,cursor:"pointer"}}/>
        <button onClick={add} style={S.btn("#10b981")}>➕ เพิ่มประกาศ</button>
      </div>
      {(state.announcements||[]).length===0&&<div style={{color:th.textMuted,fontSize:13}}>ยังไม่มีประกาศ</div>}
      {(state.announcements||[]).map(a=>(
        <div key={a.id} style={{display:"flex",alignItems:"center",gap:10,marginBottom:8,background:th.bg3,borderRadius:10,padding:"10px 12px",border:`1px solid ${a.color}44`,opacity:a.active?1:0.5}}>
          <div style={{width:10,height:10,borderRadius:"50%",background:a.color,flexShrink:0}}/>
          <span style={{color:th.text,fontSize:13,flex:1}}>{a.text}</span>
          <span style={{color:th.textMuted,fontSize:11}}>{a.active?"🟢 เปิดใช้":"⚪ ปิดอยู่"}</span>
          <button onClick={()=>toggle(a.id)} style={{...S.btn(a.active?"#475569":"#10b981"),padding:"4px 10px",fontSize:11}}>{a.active?"ปิด":"เปิด"}</button>
          <button onClick={()=>del(a.id)} style={{...S.btn("#dc2626"),padding:"4px 8px",fontSize:11}}>🗑️</button>
        </div>
      ))}
    </div>
  );
}


function ElectionSettings({state,setState,S}) {
  const th=S.th;const [f,setF]=useState({electionName:state.electionName,municipality:state.municipality,province:state.province,electionDate:state.electionDate,maxSeats:state.maxSeats,adminPassword:state.adminPassword});
  return(<div style={S.card}><h3 style={{color:th.text,marginTop:0}}>ข้อมูลการเลือกตั้ง</h3>
    {[["ชื่อการเลือกตั้ง","electionName","text"],["เทศบาล","municipality","text"],["จังหวัด","province","text"],["วันที่","electionDate","date"],["ที่นั่งสมาชิก/เขต","maxSeats","number"],["รหัสผ่าน Admin","adminPassword","password"]].map(([l,k,t])=>(
      <div key={k} style={{marginBottom:10}}><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>{l}</label><input type={t} value={f[k]} onChange={e=>setF(p=>({...p,[k]:e.target.value}))} style={S.inp}/></div>
    ))}
    <button onClick={()=>{setState(p=>({...deepClone(p),...f,maxSeats:Number(f.maxSeats)}));alert("บันทึกแล้ว");}} style={S.btn("#10b981")}>💾 บันทึก</button>
  </div>);
}

function TeamManage({state,setState,S}) {
  const th=S.th;
  function upd(id,f,v){setState(p=>{const n=deepClone(p);const i=n.teams.findIndex(t=>t.id===id);if(i>=0)n.teams[i][f]=v;return n;});}
  function add(){setState(p=>{const n=deepClone(p);n.teams.push({id:`t${Date.now()}`,name:"ทีมใหม่",color:"#3b82f6",bgEnabled:false});return n;});}
  return(<div style={S.card}>
    <div style={{display:"flex",justifyContent:"space-between",marginBottom:12}}><h3 style={{color:th.text,margin:0}}>จัดการทีม & รูปแบบการแสดงผล</h3><button onClick={add} style={S.btn("#10b981")}>➕ เพิ่ม</button></div>
    <div style={{color:th.textMuted,fontSize:12,marginBottom:12}}>เปิด "ใช้สีพื้นหลัง" เพื่อให้ card ผู้สมัครมีพื้นหลังสีทีมในหน้าผลคะแนน</div>
    {state.teams.map(t=>(
      <div key={t.id} style={{display:"flex",alignItems:"center",gap:10,marginBottom:10,background:t.bgEnabled?t.color+"22":th.bg3,borderRadius:10,padding:"8px 12px",border:`1px solid ${t.bgEnabled?t.color+"55":th.border}`}}>
        <div style={{width:26,height:26,borderRadius:"50%",background:t.color,flexShrink:0}}/>
        <input value={t.name} onChange={e=>upd(t.id,"name",e.target.value)} style={{...S.inp,flex:1}}/>
        <input type="color" value={t.color} onChange={e=>upd(t.id,"color",e.target.value)} style={{width:42,height:34,border:"none",borderRadius:6,cursor:"pointer",flexShrink:0}}/>
        <label style={{display:"flex",alignItems:"center",gap:4,cursor:"pointer",flexShrink:0}}>
          <input type="checkbox" checked={!!t.bgEnabled} onChange={e=>upd(t.id,"bgEnabled",e.target.checked)} style={{width:14,height:14}}/>
          <span style={{color:th.textSub,fontSize:11,whiteSpace:"nowrap"}}>ใช้สีพื้นหลัง</span>
        </label>
        {t.id!=="ind"&&<button onClick={()=>setState(p=>{const n=deepClone(p);n.teams=n.teams.filter(x=>x.id!==t.id);return n;})} style={{...S.btn("#dc2626"),padding:"4px 8px",fontSize:12,flexShrink:0}}>ลบ</button>}
      </div>
    ))}
  </div>);
}

function MayorManage({state,setState,team,S}) {
  const th=S.th;
  function upd(id,f,v){setState(p=>{const n=deepClone(p);const i=n.mayorCandidates.findIndex(m=>m.id===id);if(i>=0)n.mayorCandidates[i][f]=v;return n;});}
  return(<div style={S.card}><div style={{display:"flex",justifyContent:"space-between",marginBottom:12}}><h3 style={{color:th.text,margin:0}}>ผู้สมัครนายก</h3><button onClick={()=>setState(p=>{const n=deepClone(p);n.mayorCandidates.push({id:`m${Date.now()}`,no:n.mayorCandidates.length+1,name:"ผู้สมัครใหม่",teamId:"ind",emoji:"🧑",deputy1:"",deputy2:"",secretary:"",advisor:""});return n;})} style={S.btn("#10b981")}>➕ เพิ่ม</button></div>
    {state.mayorCandidates.map(m=>{const t=team(m.teamId);return(<div key={m.id} style={{background:th.bg3,borderRadius:12,padding:12,marginBottom:10,border:`1px solid ${t.color}33`}}>
      <div style={{display:"grid",gridTemplateColumns:"60px 1fr 1fr 60px",gap:8,marginBottom:8}}>
        <div><label style={{color:th.textMuted,fontSize:11}}>เบอร์</label><NI value={m.no} onChange={v=>upd(m.id,"no",v)} style={{...S.inp,textAlign:"center"}}/></div>
        <div><label style={{color:th.textMuted,fontSize:11}}>ชื่อ</label><input value={m.name} onChange={e=>upd(m.id,"name",e.target.value)} style={S.inp}/></div>
        <div><label style={{color:th.textMuted,fontSize:11}}>สังกัด</label><select value={m.teamId} onChange={e=>upd(m.id,"teamId",e.target.value)} style={S.inp}>{state.teams.map(t=><option key={t.id} value={t.id}>{t.name}</option>)}</select></div>
        <div><label style={{color:th.textMuted,fontSize:11}}>Emoji</label><input value={m.emoji} onChange={e=>upd(m.id,"emoji",e.target.value)} style={{...S.inp,textAlign:"center"}}/></div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:8}}>
        {[["deputy1","รองนายก 1"],["deputy2","รองนายก 2"],["secretary","เลขา"],["advisor","ที่ปรึกษา"]].map(([k,l])=>(<div key={k}><label style={{color:th.textMuted,fontSize:11}}>{l}</label><input value={m[k]||""} onChange={e=>upd(m.id,k,e.target.value)} style={S.inp} placeholder={l}/></div>))}
      </div>
      <button onClick={()=>setState(p=>{const n=deepClone(p);n.mayorCandidates=n.mayorCandidates.filter(x=>x.id!==m.id);return n;})} style={{...S.btn("#dc2626"),marginTop:8,fontSize:12,padding:"4px 10px"}}>🗑️ ลบ</button>
    </div>);})}
  </div>);
}

function MemberManage({state,setState,team,S}) {
  const th=S.th;const [selD,setSelD]=useState(state.districts[0]?.id||"");
  function upd(id,f,v){setState(p=>{const n=deepClone(p);const i=n.memberCandidates.findIndex(c=>c.id===id);if(i>=0)n.memberCandidates[i][f]=v;return n;});}
  const filtered=state.memberCandidates.filter(c=>c.districtId===selD);
  return(<div>
    <div style={{display:"flex",gap:6,marginBottom:12,flexWrap:"wrap"}}>
      {state.districts.map(d=><button key={d.id} onClick={()=>setSelD(d.id)} style={{...S.tab(selD===d.id)}}>{d.name} ({state.memberCandidates.filter(c=>c.districtId===d.id).length})</button>)}
      <button onClick={()=>setState(p=>{const n=deepClone(p);const cnt=n.memberCandidates.filter(c=>c.districtId===selD).length;n.memberCandidates.push({id:`c${Date.now()}`,no:cnt+1,name:"ผู้สมัครใหม่",districtId:selD,teamId:"ind",emoji:"🧑"});return n;})} style={S.btn("#10b981")}>➕ เพิ่ม</button>
    </div>
    {state.teams.map(t=>{const members=filtered.filter(c=>c.teamId===t.id);return members.length>0?(
      <div key={t.id} style={{...S.card,marginBottom:10}}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:10}}><div style={{width:10,height:10,borderRadius:"50%",background:t.color}}/><span style={{color:t.color,fontWeight:700,fontSize:13}}>{t.name} ({members.length})</span></div>
        {members.map(c=>(<div key={c.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:7,background:S.th.bg3,borderRadius:10,padding:"7px 10px",border:`1px solid ${t.color}22`,flexWrap:"wrap"}}>
          <input type="number" value={c.no} onChange={e=>upd(c.id,"no",Number(e.target.value))} style={{...S.inp,width:54,textAlign:"center"}}/>
          <input value={c.emoji} onChange={e=>upd(c.id,"emoji",e.target.value)} style={{...S.inp,width:50,textAlign:"center"}}/>
          <input value={c.name} onChange={e=>upd(c.id,"name",e.target.value)} style={{...S.inp,flex:1,minWidth:130}}/>
          <select value={c.teamId} onChange={e=>upd(c.id,"teamId",e.target.value)} style={{...S.inp,minWidth:100}}>{state.teams.map(tt=><option key={tt.id} value={tt.id}>{tt.name}</option>)}</select>
          <button onClick={()=>setState(p=>{const n=deepClone(p);n.memberCandidates=n.memberCandidates.filter(x=>x.id!==c.id);return n;})} style={{...S.btn("#dc2626"),padding:"5px 8px",fontSize:12}}>🗑️</button>
        </div>))}
      </div>
    ):null;})}
  </div>);
}

function DistrictManage({state,setState,S}) {
  const th=S.th;const [open,setOpen]=useState(null);
  function updUnits(id,cnt){setState(p=>{const n=deepClone(p);const i=n.districts.findIndex(d=>d.id===id);if(i<0)return n;const d=n.districts[i];n.districts[i]={...d,units:cnt,unitNames:Array.from({length:cnt},(_,u)=>d.unitNames?.[u]||`หน่วยที่ ${u+1}`),totalVoters:Array.from({length:cnt},(_,u)=>d.totalVoters?.[u]||0)};return n;});}
  return(<div style={S.card}><div style={{display:"flex",justifyContent:"space-between",marginBottom:12}}><h3 style={{color:th.text,margin:0}}>จัดการเขต/หน่วย</h3><button onClick={()=>setState(p=>{const n=deepClone(p);const c=n.districts.length+1;n.districts.push({id:`d${Date.now()}`,name:`เขต ${c}`,units:5,unitNames:Array.from({length:5},(_,u)=>`หน่วยที่ ${u+1}`),totalVoters:Array(5).fill(0)});return n;})} style={S.btn("#10b981")}>➕ เพิ่มเขต</button></div>
    {state.districts.map(d=>(<div key={d.id} style={{background:th.bg3,borderRadius:12,marginBottom:12,overflow:"hidden",border:`1px solid ${th.border}`}}>
      <div style={{display:"flex",alignItems:"center",gap:8,padding:"10px 12px"}}>
        <div style={{flex:1}}><label style={{color:th.textMuted,fontSize:11}}>ชื่อเขต</label><input value={d.name} onChange={e=>setState(p=>{const n=deepClone(p);const i=n.districts.findIndex(x=>x.id===d.id);if(i>=0)n.districts[i].name=e.target.value;return n;})} style={S.inp}/></div>
        <div style={{width:88}}><label style={{color:th.textMuted,fontSize:11}}>หน่วย</label><input type="number" min={1} max={50} value={d.units} onChange={e=>updUnits(d.id,Number(e.target.value))} style={S.inp}/></div>
        <div style={{display:"flex",gap:6,marginTop:16}}>
          <button onClick={()=>setOpen(open===d.id?null:d.id)} style={{...S.btn(open===d.id?"#1e40af":"#334155"),fontSize:11,padding:"6px 10px"}}>✏️ ชื่อ/สิทธิ</button>
          {state.districts.length>1&&<button onClick={()=>setState(p=>{const n=deepClone(p);n.districts=n.districts.filter(x=>x.id!==d.id);return n;})} style={{...S.btn("#dc2626"),padding:"6px 8px",fontSize:12}}>🗑️</button>}
        </div>
      </div>
      {open===d.id&&(<div style={{borderTop:`1px solid ${th.border}`,padding:14,background:th.bg}}>
        <div style={{color:"#60a5fa",fontWeight:700,fontSize:12,marginBottom:10}}>✏️ ชื่อหน่วย & ผู้มีสิทธิ</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))",gap:7}}>
          {Array.from({length:d.units}).map((_,u)=>(<div key={u} style={{display:"flex",alignItems:"center",gap:6}}>
            <span style={{color:th.textMuted,fontSize:11,width:18,textAlign:"center"}}>{u+1}</span>
            <input value={d.unitNames?.[u]||`หน่วยที่ ${u+1}`} onChange={e=>setState(p=>{const n=deepClone(p);const i=n.districts.findIndex(x=>x.id===d.id);if(i>=0){if(!n.districts[i].unitNames)n.districts[i].unitNames=[];n.districts[i].unitNames[u]=e.target.value;}return n;})} style={{...S.inp,flex:1,fontSize:12}} placeholder={`หน่วยที่ ${u+1}`}/>
            <NI value={d.totalVoters?.[u]||0} onChange={v=>setState(p=>{const n=deepClone(p);const i=n.districts.findIndex(x=>x.id===d.id);if(i>=0){if(!n.districts[i].totalVoters)n.districts[i].totalVoters=[];n.districts[i].totalVoters[u]=v;}return n;})} style={{...S.inp,width:78,textAlign:"center",fontSize:12}} placeholder="สิทธิ"/>
          </div>))}
        </div>
        <button onClick={()=>setOpen(null)} style={{...S.btn("#10b981"),fontSize:12,marginTop:10}}>✅ เสร็จ</button>
      </div>)}
    </div>))}
  </div>);
}

function UnitUserManage({state,setState,S}) {
  const th=S.th;const [selD,setSelD]=useState(state.districts[0]?.id||"");const [selU,setSelU]=useState(0);const [nm,setNm]=useState("");const [pw,setPw]=useState("");
  const district=state.districts.find(d=>d.id===selD)||state.districts[0];
  const key=gk(selD,selU);const users=state.unitUsers?.[key]||[];
  function add(){if(!nm||!pw)return;setState(p=>{const n=deepClone(p);if(!n.unitUsers)n.unitUsers={};if(!n.unitUsers[key])n.unitUsers[key]=[];n.unitUsers[key].push({id:`u${Date.now()}`,name:nm,password:pw});return n;});setNm("");setPw("");}
  return(<div style={S.card}><h3 style={{color:th.text,marginTop:0}}>🔑 ผู้กรอกคะแนนรายหน่วย</h3>
    <p style={{color:th.textMuted,fontSize:13,marginBottom:14}}>กรอกคะแนนแล้วจะส่งรอ Admin ยืนยันก่อนแสดงผล</p>
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:14}}>
      <div><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>เขต</label><select value={selD} onChange={e=>{setSelD(e.target.value);setSelU(0);}} style={S.inp}>{state.districts.map(d=><option key={d.id} value={d.id}>{d.name}</option>)}</select></div>
      <div><label style={{color:th.textSub,fontSize:13,display:"block",marginBottom:4}}>หน่วย</label><select value={selU} onChange={e=>setSelU(Number(e.target.value))} style={S.inp}>{Array.from({length:district?.units||0}).map((_,u)=><option key={u} value={u}>{getUnitName(state,selD,u)}</option>)}</select></div>
    </div>
    <div style={{background:th.bg3,borderRadius:10,padding:12,marginBottom:12}}>
      <div style={{color:th.textSub,fontWeight:700,fontSize:13,marginBottom:8}}>{getUnitName(state,selD,selU)} — ผู้กรอกปัจจุบัน ({users.length} คน)</div>
      {users.length===0&&<div style={{color:th.textMuted,fontSize:13}}>ยังไม่มีผู้กรอก</div>}
      {users.map(u=>(<div key={u.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:8,background:th.bg2,borderRadius:8,padding:"8px 12px"}}>
        <span style={{color:"#60a5fa",fontSize:13,fontWeight:600,flex:1}}>👤 {u.name}</span>
        <input type="password" defaultValue={u.password} onBlur={e=>setState(p=>{const n=deepClone(p);const i=(n.unitUsers?.[key]||[]).findIndex(x=>x.id===u.id);if(i>=0)n.unitUsers[key][i].password=e.target.value;return n;})} placeholder="รหัสผ่าน" style={{...S.inp,width:120,fontSize:12}}/>
        <button onClick={()=>setState(p=>{const n=deepClone(p);if(n.unitUsers?.[key])n.unitUsers[key]=n.unitUsers[key].filter(x=>x.id!==u.id);return n;})} style={{...S.btn("#dc2626"),padding:"4px 8px",fontSize:12}}>🗑️</button>
      </div>))}
    </div>
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr auto",gap:8}}>
      <input value={nm} onChange={e=>setNm(e.target.value)} placeholder="ชื่อผู้กรอก" style={S.inp}/>
      <input type="password" value={pw} onChange={e=>setPw(e.target.value)} placeholder="รหัสผ่าน" style={S.inp}/>
      <button onClick={add} style={S.btn("#10b981")}>➕ เพิ่ม</button>
    </div>
  </div>);
}

function NotifySettings({state,setState,S}) {
  const th=S.th;const [n,setN]=useState(state.notifications||{});
  function save(){setState(p=>({...deepClone(p),notifications:{...n}}));alert("บันทึกแล้ว");}
  const Tog=({f,l})=>(<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"9px 0",borderBottom:`1px solid ${th.border}`}}><span style={{color:th.text,fontSize:13}}>{l}</span><button onClick={()=>setN(p=>({...p,[f]:!p[f]}))} style={{width:44,height:24,borderRadius:12,border:"none",cursor:"pointer",background:n[f]?"#10b981":"#334155",position:"relative"}}><div style={{width:18,height:18,borderRadius:"50%",background:"#fff",position:"absolute",top:3,left:n[f]?23:3,transition:"left .3s"}}/></button></div>);
  async function testLine(){if(!n.lineChannelToken||!n.lineUserId)return;try{const r=await fetch("https://api.line.me/v2/bot/message/push",{method:"POST",headers:{Authorization:`Bearer ${n.lineChannelToken}`,"Content-Type":"application/json"},body:JSON.stringify({to:n.lineUserId,messages:[{type:"text",text:"✅ ทดสอบ LINE Bot"}]})});if(r.ok){alert("✅ สำเร็จ");}else{const d=await r.json().catch(()=>({}));alert("❌ ล้มเหลว: "+(d.message||r.status));}}catch{alert("❌ เกิดข้อผิดพลาด");}}
  async function testTg(){if(!n.telegramBotToken||!n.telegramChatId)return;try{const r=await fetch(`https://api.telegram.org/bot${n.telegramBotToken}/sendMessage`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({chat_id:n.telegramChatId,text:"✅ ทดสอบ Telegram"})});const d=await r.json();alert(d.ok?"✅ สำเร็จ":"❌ "+d.description);}catch{alert("❌ เกิดข้อผิดพลาด");}}
  return(<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))",gap:14}}>
    <div style={S.card}>
      <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:12}}><div style={{width:34,height:34,borderRadius:8,background:"#00b900",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>💬</div><div><div style={{color:th.text,fontWeight:700}}>LINE Bot (Messaging API)</div><div style={{color:th.textMuted,fontSize:11}}>LINE Notify ยกเลิกแล้ว ใช้ LINE Bot แทน</div></div><div style={{marginLeft:"auto"}}><Tog f="lineEnabled" l=""/></div></div>
      <label style={{color:th.textSub,fontSize:12,display:"block",marginBottom:4}}>Channel Access Token</label>
      <input type="password" value={n.lineChannelToken||""} onChange={e=>setN(p=>({...p,lineChannelToken:e.target.value}))} style={{...S.inp,marginBottom:8}} placeholder="Channel access token (long-lived)"/>
      <label style={{color:th.textSub,fontSize:12,display:"block",marginBottom:4}}>User ID / Group ID</label>
      <input value={n.lineUserId||""} onChange={e=>setN(p=>({...p,lineUserId:e.target.value}))} style={{...S.inp,marginBottom:8}} placeholder="Uxxxxxxxx... หรือ Cxxxxxxxx..."/>
      <button onClick={testLine} style={{...S.btn("#00b900"),fontSize:12}}>🧪 ทดสอบ</button>
      <div style={{color:th.textMuted,fontSize:10,marginTop:8,lineHeight:1.6}}>
        วิธีตั้งค่า: สร้าง Messaging API channel ที่ LINE Developers Console → คัดลอก Channel access token → เพิ่มบอทเป็นเพื่อน/เข้ากลุ่ม → หา User/Group ID จาก Webhook event
      </div>
      <div style={{color:"#f59e0b",fontSize:10,marginTop:6,lineHeight:1.6}}>
        ⚠️ หมายเหตุ: LINE API อาจบล็อกการเรียกตรงจากเบราว์เซอร์ (CORS) แนะนำให้ตั้ง proxy/server กลางสำหรับส่งข้อความจริงในการใช้งานจริง
      </div>
    </div>
    <div style={S.card}>
      <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:12}}><div style={{width:34,height:34,borderRadius:8,background:"#2ca5e0",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>✈️</div><div><div style={{color:th.text,fontWeight:700}}>Telegram Bot</div></div><div style={{marginLeft:"auto"}}><Tog f="telegramEnabled" l=""/></div></div>
      <input type="password" value={n.telegramBotToken||""} onChange={e=>setN(p=>({...p,telegramBotToken:e.target.value}))} style={{...S.inp,marginBottom:6}} placeholder="Bot Token"/>
      <input value={n.telegramChatId||""} onChange={e=>setN(p=>({...p,telegramChatId:e.target.value}))} style={{...S.inp,marginBottom:8}} placeholder="Chat ID"/>
      <button onClick={testTg} style={{...S.btn("#2ca5e0"),fontSize:12}}>🧪 ทดสอบ</button>
    </div>
    <div style={S.card}>
      <h4 style={{color:th.text,margin:"0 0 8px"}}>⚙️ กฎแจ้งเตือน</h4>
      <Tog f="notifyOnEntry" l="แจ้งทุกครั้งที่กรอก"/>
      <Tog f="notifyOnLeaderChange" l="แจ้งเมื่อผู้นำเปลี่ยน"/>
      <div style={{paddingTop:10}}><label style={{color:th.textSub,fontSize:12}}>🔄 Auto-refresh (วินาที)</label>
        <div style={{display:"flex",gap:6,marginTop:6}}>{[10,30,60,120].map(s=><button key={s} onClick={()=>setN(p=>({...p,autoRefreshSec:s}))} style={{...S.tab(n.autoRefreshSec===s),padding:"5px 12px",fontSize:12}}>{s}s</button>)}</div>
      </div>
      <button onClick={save} style={{...S.btn("#10b981"),width:"100%",marginTop:12}}>💾 บันทึก</button>
    </div>
  </div>);
}

function ExportView({state,mayorResults,memberByDistrict,totalMayorVotes,voterStats,team,S}) {
  const th=S.th;
  const [busy,setBusy]=useState(false);
  const {totalReg,totalCame,totalUnits,doneUnits}=voterStats;

  // ===== Admin customization options =====
  const [opt,setOpt]=useState({
    summary:true,
    mayorOverall:true,
    mayorByDistrict:true,
    mayorByUnit:true,
    mayorByNumber:true,     // เรียงตามเบอร์ (นายก)
    memberOverall:true,
    memberByUnit:true,
    memberByNumber:true,    // เรียงตามเบอร์ (สมาชิก)
    districtCombined:true,  // รายเขต - นายก+สมาชิก เรียงตามเบอร์
    activityLog:true,
    showInvalidNoVote:true,
  });
  function toggleOpt(k){setOpt(p=>({...p,[k]:!p[k]}));}

  // Mayor invalid/no-vote rollups (overall + per-district)
  function mayorInvalidNoVoteOverall(){
    let inv=0,nv=0;
    state.districts.forEach(d=>{for(let u=0;u<d.units;u++){const s=state.scores[gk(d.id,u)];if(s?.reportedMayor){inv+=s.mayorInvalid||0;nv+=s.mayorNoVote||0;}}});
    return {inv,nv};
  }
  function mayorInvalidNoVoteByDistrict(d){
    let inv=0,nv=0;
    for(let u=0;u<d.units;u++){const s=state.scores[gk(d.id,u)];if(s?.reportedMayor){inv+=s.mayorInvalid||0;nv+=s.mayorNoVote||0;}}
    return {inv,nv};
  }
  function mayorPerDistrictTotals(d){
    const pm={};state.mayorCandidates.forEach(m=>{pm[m.id]=0;});
    for(let u=0;u<d.units;u++){const s=state.scores[gk(d.id,u)];if(s?.reportedMayor)state.mayorCandidates.forEach(m=>{pm[m.id]+=(s.mayorVotes?.[m.id]||0);});}
    return pm;
  }

  function exportExcel(){
    setBusy(true);
    try{
      const wb=XLSX.utils.book_new();
      const {inv:totalInv,nv:totalNv}=mayorInvalidNoVoteOverall();

      // === Sheet: Summary ===
      if(opt.summary){
        const summaryRows=[
          [state.electionName],
          [`${state.municipality} • ${state.province} • ${state.electionDate}`],
          ["ผลคะแนนนับอย่างไม่เป็นทางการ — จัดทำโดยเอกชน/ทีมงานติดตามผลส่วนตัว"],
          [],
          ["สรุปภาพรวม"],
          ["ผู้มีสิทธิทั้งหมด (คน)",totalReg],
          ["ผู้มาใช้สิทธิ (คน)",totalCame],
          ["อัตราใช้สิทธิ (%)",pct(totalCame,totalReg)],
          ["หน่วยนับเสร็จ",`${doneUnits}/${totalUnits}`],
          ["ความคืบหน้านับคะแนน (%)",pct(doneUnits,totalUnits)],
        ];
        if(opt.showInvalidNoVote){
          summaryRows.push(["บัตรเสีย (นายก) รวม",totalInv]);
          summaryRows.push(["ไม่ประสงค์ลงคะแนน (นายก) รวม",totalNv]);
        }
        if(opt.mayorOverall){
          summaryRows.push([]);
          summaryRows.push(["ผลคะแนนนายกเทศมนตรี (ภาพรวม)"]);
          summaryRows.push(["อันดับ","เบอร์","ชื่อ-สกุล","ทีม/สังกัด","คะแนน","% คะแนน"]);
          mayorResults.forEach((m,i)=>{
            const t=team(m.teamId);
            summaryRows.push([i+1,m.no,m.name,t.name,m.totalVotes,totalMayorVotes>0?pct(m.totalVotes,totalMayorVotes):"0.0"]);
          });
        }
        const ws1=XLSX.utils.aoa_to_sheet(summaryRows);
        ws1["!cols"]=[{wch:10},{wch:8},{wch:28},{wch:18},{wch:12},{wch:10}];
        XLSX.utils.book_append_sheet(wb,ws1,"สรุปภาพรวม");
      }

      // === Sheet: Mayor by district ===
      if(opt.mayorByDistrict){
        const rows=[["เขต","เบอร์","ชื่อ-สกุล","ทีม/สังกัด","คะแนนในเขต"]];
        if(opt.showInvalidNoVote) rows[0].push("บัตรเสีย","ไม่ประสงค์ลงคะแนน");
        state.districts.forEach(d=>{
          const pm=mayorPerDistrictTotals(d);
          const {inv,nv}=mayorInvalidNoVoteByDistrict(d);
          state.mayorCandidates.forEach(m=>{
            const row=[d.name,m.no,m.name,team(m.teamId).name,pm[m.id]||0];
            if(opt.showInvalidNoVote) row.push(inv,nv);
            rows.push(row);
          });
        });
        const wsMD=XLSX.utils.aoa_to_sheet(rows);
        wsMD["!cols"]=[{wch:12},{wch:8},{wch:28},{wch:18},{wch:14},{wch:10},{wch:14}];
        XLSX.utils.book_append_sheet(wb,wsMD,"นายก-รายเขต");
      }

      // === Sheet: Members overall (per district ranking) ===
      if(opt.memberOverall){
        const memberRows=[["เขต","อันดับ","เบอร์","ชื่อ-สกุล","ทีม/สังกัด","คะแนน","สถานะ"]];
        state.districts.forEach(d=>{
          const cs=memberByDistrict[d.id]||[];
          cs.forEach((c,i)=>{
            const t=team(c.teamId);
            memberRows.push([d.name,i+1,c.no,c.name,t.name,c.totalVotes,i<state.maxSeats?"ชนะ":""]);
          });
        });
        const ws2=XLSX.utils.aoa_to_sheet(memberRows);
        ws2["!cols"]=[{wch:12},{wch:8},{wch:8},{wch:28},{wch:18},{wch:10},{wch:8}];
        XLSX.utils.book_append_sheet(wb,ws2,"คะแนนสมาชิก");
      }

      // === Sheet: Per-unit detail (mayor) — every unit, every district ===
      if(opt.mayorByUnit){
        const header=["เขต","หน่วย","ผู้มีสิทธิ","ผู้มาใช้สิทธิ","อัตราใช้สิทธิ%",
          ...state.mayorCandidates.map(m=>`เบอร์${m.no} ${m.name}`)];
        if(opt.showInvalidNoVote) header.push("บัตรเสีย","ไม่ประสงค์ลงคะแนน");
        header.push("รวมนับ","สถานะ");
        const unitMayorRows=[header];
        state.districts.forEach(d=>{
          for(let u=0;u<d.units;u++){
            const s=state.scores[gk(d.id,u)];
            const regV=d.totalVoters?.[u]||0;
            const row=[d.name,getUnitName(state,d.id,u),regV,s?.voters||0,regV>0?pct(s?.voters||0,regV):"0.0"];
            state.mayorCandidates.forEach(m=>row.push(s?.reportedMayor?(s.mayorVotes?.[m.id]||0):""));
            if(opt.showInvalidNoVote){
              row.push(s?.reportedMayor?(s.mayorInvalid||0):"");
              row.push(s?.reportedMayor?(s.mayorNoVote||0):"");
            }
            row.push(s?.reportedMayor?mayorCountTotal(s):"");
            row.push(!s?.voters?"ยังไม่กรอก":s?.pendingMayor&&!s?.reportedMayor?"รอยืนยัน":s?.reportedMayor&&isUnitComplete(s)?"นับเสร็จ":s?.reportedMayor?"ยืนยันแล้ว(ไม่ครบ)":"กรอกแล้ว");
            unitMayorRows.push(row);
          }
        });
        const ws3=XLSX.utils.aoa_to_sheet(unitMayorRows);
        ws3["!cols"]=[{wch:10},{wch:14},{wch:10},{wch:12},{wch:12},...state.mayorCandidates.map(()=>({wch:16})),{wch:10},{wch:10},{wch:10},{wch:16}];
        XLSX.utils.book_append_sheet(wb,ws3,"รายหน่วย-นายก");
      }

      // === Sheets: Per-unit detail (members), one sub-table per district ===
      if(opt.memberByUnit){
        state.districts.forEach(d=>{
          const members=state.memberCandidates.filter(c=>c.districtId===d.id);
          const header=["หน่วย","ผู้มาใช้สิทธิ",...members.map(c=>`เบอร์${c.no} ${c.name}`)];
          if(opt.showInvalidNoVote) header.push("บัตรเสีย","ไม่ประสงค์ลงคะแนน");
          header.push("สถานะ");
          const rows=[header];
          for(let u=0;u<d.units;u++){
            const s=state.scores[gk(d.id,u)];
            const row=[getUnitName(state,d.id,u),s?.voters||0];
            members.forEach(c=>row.push(s?.reportedMember?(s.memberVotes?.[c.id]||0):""));
            if(opt.showInvalidNoVote){
              row.push(s?.reportedMember?(s.memberInvalid||0):"");
              row.push(s?.reportedMember?(s.memberNoVote||0):"");
            }
            row.push(!s?.voters?"ยังไม่กรอก":s?.pendingMember&&!s?.reportedMember?"รอยืนยัน":s?.reportedMember?"ยืนยันแล้ว":"ยังไม่ส่ง");
            rows.push(row);
          }
          const wsM=XLSX.utils.aoa_to_sheet(rows);
          wsM["!cols"]=[{wch:14},{wch:12},...members.map(()=>({wch:16})),{wch:10},{wch:10},{wch:16}];
          XLSX.utils.book_append_sheet(wb,wsM,`สมาชิก-${d.name}`.slice(0,31));
        });
      }

      }

      // === Sheet: นายก เรียงตามเบอร์ (ทุกหน่วย) ===
      if(opt.mayorByNumber){
        const mayorByNo=[...state.mayorCandidates].sort((a,b)=>a.no-b.no);
        const header=["เขต","หน่วย","ผู้มาใช้สิทธิ",...mayorByNo.map(m=>`เบอร์${m.no} ${m.name}`)];
        if(opt.showInvalidNoVote) header.push("บัตรเสีย","ไม่ประสงค์ลงคะแนน");
        header.push("รวมนับ","สถานะ");
        const rows=[header];
        state.districts.forEach(d=>{
          for(let u=0;u<d.units;u++){
            const s=state.scores[gk(d.id,u)];
            const row=[d.name,getUnitName(state,d.id,u),s?.voters||0];
            mayorByNo.forEach(m=>row.push(s?.reportedMayor?(s.mayorVotes?.[m.id]||0):""));
            if(opt.showInvalidNoVote){row.push(s?.reportedMayor?(s.mayorInvalid||0):"");row.push(s?.reportedMayor?(s.mayorNoVote||0):"");}
            row.push(s?.reportedMayor?mayorCountTotal(s):"");
            row.push(!s?.voters?"ยังไม่กรอก":s?.reportedMayor&&isUnitComplete(s)?"นับเสร็จ":s?.reportedMayor?"ยืนยัน(ไม่ครบ)":s?.pendingMayor?"รอยืนยัน":"กรอกแล้ว");
            rows.push(row);
          }
        });
        const wsN=XLSX.utils.aoa_to_sheet(rows);
        wsN["!cols"]=[{wch:10},{wch:14},{wch:12},...mayorByNo.map(()=>({wch:16})),{wch:10},{wch:10},{wch:10},{wch:16}];
        XLSX.utils.book_append_sheet(wb,wsN,"นายก-เรียงตามเบอร์");
      }

      // === Sheet: สมาชิก เรียงตามเบอร์ (ทุกหน่วย) ===
      if(opt.memberByNumber){
        state.districts.forEach(d=>{
          const membersByNo=[...state.memberCandidates.filter(c=>c.districtId===d.id)].sort((a,b)=>a.no-b.no);
          const header=["หน่วย","ผู้มาใช้สิทธิ",...membersByNo.map(c=>`เบอร์${c.no} ${c.name}`)];
          if(opt.showInvalidNoVote) header.push("บัตรเสีย","ไม่ประสงค์ลงคะแนน");
          header.push("สถานะ");
          const rows=[header];
          for(let u=0;u<d.units;u++){
            const s=state.scores[gk(d.id,u)];
            const row=[getUnitName(state,d.id,u),s?.voters||0];
            membersByNo.forEach(c=>row.push(s?.reportedMember?(s.memberVotes?.[c.id]||0):""));
            if(opt.showInvalidNoVote){row.push(s?.reportedMember?(s.memberInvalid||0):"");row.push(s?.reportedMember?(s.memberNoVote||0):"");}
            row.push(!s?.voters?"ยังไม่กรอก":s?.reportedMember?"ยืนยันแล้ว":s?.pendingMember?"รอยืนยัน":"ยังไม่ส่ง");
            rows.push(row);
          }
          const wsM=XLSX.utils.aoa_to_sheet(rows);
          wsM["!cols"]=[{wch:14},{wch:12},...membersByNo.map(()=>({wch:16})),{wch:10},{wch:10},{wch:16}];
          XLSX.utils.book_append_sheet(wb,wsM,`สมาชิกเบอร์-${d.name}`.slice(0,31));
        });
      }

      // === Sheet: รายเขต Combined (นายก+สมาชิก เรียงตามเบอร์ แสดงคะแนนรายหน่วย) ===
      if(opt.districtCombined){
        state.districts.forEach(d=>{
          const mayorByNo=[...state.mayorCandidates].sort((a,b)=>a.no-b.no);
          const membersByNo=[...state.memberCandidates.filter(c=>c.districtId===d.id)].sort((a,b)=>a.no-b.no);
          const unitNames=Array.from({length:d.units},(_,u)=>getUnitName(state,d.id,u));
          const rows=[];

          // Header
          rows.push([`${d.name} — นายกเทศมนตรี (เรียงตามเบอร์)`]);
          const mHeader=["เบอร์","ชื่อ-สกุล","สังกัด","รวม",...unitNames];
          rows.push(mHeader);

          // Mayor rows sorted by number
          mayorByNo.forEach(m=>{
            const t=team(m.teamId);
            const unitVotes=Array.from({length:d.units},(_,u)=>{const s=state.scores[gk(d.id,u)];return s?.reportedMayor?(s.mayorVotes?.[m.id]||0):"";});
            const total=unitVotes.reduce((a,v)=>a+(typeof v==="number"?v:0),0);
            rows.push([m.no,m.name,t.name,total,...unitVotes]);
          });

          // Invalid/no-vote rows for mayor
          if(opt.showInvalidNoVote){
            const invRow=["","บัตรเสีย","",""];invRow.push(...Array.from({length:d.units},(_,u)=>{const s=state.scores[gk(d.id,u)];return s?.reportedMayor?(s.mayorInvalid||0):"";}).reduce((a,v)=>[...a,v],[]));
            const nvRow=["","ไม่ประสงค์ลงคะแนน","",""];nvRow.push(...Array.from({length:d.units},(_,u)=>{const s=state.scores[gk(d.id,u)];return s?.reportedMayor?(s.mayorNoVote||0):"";}).reduce((a,v)=>[...a,v],[]));
            rows.push(invRow);rows.push(nvRow);
          }

          rows.push([]);
          rows.push([`${d.name} — สมาชิกสภาเทศบาล (เรียงตามเบอร์)`]);
          const cHeader=["เบอร์","ชื่อ-สกุล","สังกัด","รวม",...unitNames];
          rows.push(cHeader);

          // Member rows sorted by number
          membersByNo.forEach(c=>{
            const t=team(c.teamId);
            const unitVotes=Array.from({length:d.units},(_,u)=>{const s=state.scores[gk(d.id,u)];return s?.reportedMember?(s.memberVotes?.[c.id]||0):"";});
            const total=unitVotes.reduce((a,v)=>a+(typeof v==="number"?v:0),0);
            rows.push([c.no,c.name,t.name,total,...unitVotes]);
          });

          // Voter row at bottom
          rows.push([]);
          const voterRow=["","ผู้มาใช้สิทธิ","",""];voterRow.push(...Array.from({length:d.units},(_,u)=>state.scores[gk(d.id,u)]?.voters||0));
          rows.push(voterRow);

          const wsDC=XLSX.utils.aoa_to_sheet(rows);
          wsDC["!cols"]=[{wch:8},{wch:26},{wch:16},{wch:10},...Array.from({length:d.units},()=>({wch:12}))];
          XLSX.utils.book_append_sheet(wb,wsDC,`เขต-${d.name}`.slice(0,31));
        });
      }

      // === Sheet: Activity log ===
      if(opt.activityLog){
        const logRows=[["เวลา","เขต","หน่วย","การดำเนินการ","ผู้กรอก"]];
        state.scoreLog.forEach(l=>{
          const d=state.districts.find(x=>x.id===l.did);
          logRows.push([new Date(l.time).toLocaleString("th-TH"),d?.name||l.did,getUnitName(state,l.did,l.u),l.action,l.reporter||""]);
        });
        const wsLog=XLSX.utils.aoa_to_sheet(logRows);
        wsLog["!cols"]=[{wch:20},{wch:12},{wch:14},{wch:24},{wch:20}];
        XLSX.utils.book_append_sheet(wb,wsLog,"ประวัติการกรอก");
      }

      if(wb.SheetNames.length===0){alert("กรุณาเลือกอย่างน้อย 1 รายการที่จะ Export");setBusy(false);return;}

      const fname=`${state.electionName}_ผลคะแนน_${new Date().toISOString().slice(0,10)}.xlsx`;
      XLSX.writeFile(wb,fname);
    }catch(e){
      alert("เกิดข้อผิดพลาดในการสร้างไฟล์: "+e.message);
    }
    setBusy(false);
  }

  function printSummary(){
    window.print();
  }

  const Chk=({k,label})=>(
    <label style={{display:"flex",alignItems:"center",gap:8,padding:"7px 0",cursor:"pointer"}}>
      <input type="checkbox" checked={opt[k]} onChange={()=>toggleOpt(k)} style={{width:16,height:16,cursor:"pointer"}}/>
      <span style={{color:th.text,fontSize:13}}>{label}</span>
    </label>
  );

  return (
    <div>
      <h2 style={{color:th.text,marginTop:0,fontSize:17}}>📤 Export ผลคะแนน</h2>
      <div style={{background:"#1e3a5f33",border:"1px solid #1e3a5f",borderRadius:8,padding:"8px 14px",marginBottom:16,color:"#60a5fa",fontSize:12}}>
        📊 ไฟล์ที่ Export เป็นข้อมูลการนับคะแนนอย่างไม่เป็นทางการ
      </div>

      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))",gap:14,marginBottom:20}}>
        {/* Customization panel */}
        <div style={S.card}>
          <div style={{color:th.text,fontWeight:700,marginBottom:6,fontSize:14}}>⚙️ เลือกข้อมูลที่จะ Export</div>
          <div style={{color:th.textMuted,fontSize:11,marginBottom:8}}>ปรับแต่งได้ก่อนดาวน์โหลด Excel</div>
          <div style={{borderTop:`1px solid ${th.border}`,paddingTop:4}}>
            <Chk k="summary" label="สรุปภาพรวม + คะแนนนายกรวม"/>
            <Chk k="mayorByDistrict" label="คะแนนนายก แยกรายเขต"/>
            <Chk k="mayorByUnit" label="คะแนนนายก รายหน่วย (เรียงอันดับ)"/>
            <Chk k="mayorByNumber" label="คะแนนนายก รายหน่วย (เรียงตามเบอร์)"/>
            <Chk k="memberOverall" label="คะแนนสมาชิก ภาพรวมรายเขต"/>
            <Chk k="memberByUnit" label="คะแนนสมาชิก รายหน่วย (เรียงอันดับ)"/>
            <Chk k="memberByNumber" label="คะแนนสมาชิก รายหน่วย (เรียงตามเบอร์)"/>
            <Chk k="districtCombined" label="รายเขต Combined (นายก+สมาชิก เรียงตามเบอร์)"/>
            <Chk k="showInvalidNoVote" label="แสดงบัตรเสีย / ไม่ประสงค์ลงคะแนน"/>
            <Chk k="activityLog" label="ประวัติการกรอกคะแนน"/>
          </div>
        </div>

        <div style={S.card}>
          <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
            <div style={{width:38,height:38,borderRadius:8,background:"#10b981",display:"flex",alignItems:"center",justifyContent:"center",fontSize:20}}>📊</div>
            <div><div style={{color:th.text,fontWeight:700}}>Excel (.xlsx)</div><div style={{color:th.textMuted,fontSize:11}}>ตามรายการที่เลือกไว้ด้านซ้าย</div></div>
          </div>
          <ul style={{color:th.textSub,fontSize:12,margin:"0 0 14px",paddingLeft:18,lineHeight:1.7}}>
            <li>คะแนนนายก: ภาพรวม / รายเขต / รายหน่วย</li>
            <li>คะแนนสมาชิก: ภาพรวมรายเขต / รายหน่วยทุกหน่วย</li>
            <li>บัตรเสีย + ไม่ประสงค์ลงคะแนน (นายก และสมาชิก)</li>
            <li>ประวัติการกรอกคะแนนทั้งหมด</li>
          </ul>
          <button onClick={exportExcel} disabled={busy} style={{...S.btn("#10b981"),width:"100%",padding:"12px",fontSize:15,opacity:busy?0.6:1}}>
            {busy?"⏳ กำลังสร้างไฟล์...":"📥 ดาวน์โหลด Excel"}
          </button>
        </div>

        <div style={S.card}>
          <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
            <div style={{width:38,height:38,borderRadius:8,background:"#2563eb",display:"flex",alignItems:"center",justifyContent:"center",fontSize:20}}>🖨️</div>
            <div><div style={{color:th.text,fontWeight:700}}>พิมพ์สรุปคะแนน</div><div style={{color:th.textMuted,fontSize:11}}>เอกสารติดตามผลภายใน (ไม่ใช่เอกสารราชการ)</div></div>
          </div>
          <p style={{color:th.textSub,fontSize:12,marginBottom:14}}>เปิดหน้าต่างพิมพ์ของเบราว์เซอร์ สามารถเลือก "บันทึกเป็น PDF" ได้ที่ปลายทางเครื่องพิมพ์</p>
          <button onClick={printSummary} style={{...S.btn("#2563eb"),width:"100%",padding:"12px",fontSize:15}}>🖨️ พิมพ์ / บันทึกเป็น PDF</button>
        </div>
      </div>

      {/* Printable summary (visible only when printing via CSS, but also shown on screen for preview) */}
      <div id="print-summary" style={{...S.card,background:"#fff",color:"#000"}}>
        <div style={{textAlign:"center",marginBottom:16,borderBottom:"2px solid #000",paddingBottom:12}}>
          <div style={{fontSize:18,fontWeight:800}}>{state.electionName}</div>
          <div style={{fontSize:13}}>{state.municipality} • {state.province} • {state.electionDate}</div>
          <div style={{fontSize:11,color:"#b91c1c",marginTop:6,fontWeight:700}}>⚠️ เอกสารนี้จัดทำโดยเอกชน/ทีมงานติดตามผลส่วนตัว ไม่ใช่เอกสารทางราชการ ไม่ใช่ผลการเลือกตั้งที่เป็นทางการ</div>
          <div style={{fontSize:11,color:"#666",marginTop:4}}>ข้อมูลเป็นการนับอย่างไม่เป็นทางการ — พิมพ์เมื่อ {new Date().toLocaleString("th-TH")}</div>
        </div>

        <div style={{marginBottom:16}}>
          <div style={{fontWeight:700,fontSize:14,marginBottom:6}}>สรุปภาพรวม</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <tbody>
              <tr><td style={{padding:"4px 8px",border:"1px solid #ccc"}}>ผู้มีสิทธิทั้งหมด</td><td style={{padding:"4px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(totalReg)} คน</td></tr>
              <tr><td style={{padding:"4px 8px",border:"1px solid #ccc"}}>ผู้มาใช้สิทธิ</td><td style={{padding:"4px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(totalCame)} คน ({pct(totalCame,totalReg)}%)</td></tr>
              <tr><td style={{padding:"4px 8px",border:"1px solid #ccc"}}>หน่วยนับเสร็จ</td><td style={{padding:"4px 8px",border:"1px solid #ccc",textAlign:"right"}}>{doneUnits}/{totalUnits} หน่วย ({pct(doneUnits,totalUnits)}%)</td></tr>
              {(()=>{const {inv,nv}=mayorInvalidNoVoteOverall();return(<>
                <tr><td style={{padding:"4px 8px",border:"1px solid #ccc"}}>บัตรเสีย (นายก)</td><td style={{padding:"4px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(inv)} ใบ</td></tr>
                <tr><td style={{padding:"4px 8px",border:"1px solid #ccc"}}>ไม่ประสงค์ลงคะแนน (นายก)</td><td style={{padding:"4px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(nv)} ใบ</td></tr>
              </>);})()}
            </tbody>
          </table>
        </div>

        <div style={{marginBottom:16}}>
          <div style={{fontWeight:700,fontSize:14,marginBottom:6}}>ผลคะแนนนายกเทศมนตรี (ภาพรวม)</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr style={{background:"#eee"}}>{["อันดับ","เบอร์","ชื่อ-สกุล","สังกัด","คะแนน","%"].map(h=><th key={h} style={{padding:"5px 8px",border:"1px solid #ccc"}}>{h}</th>)}</tr></thead>
            <tbody>
              {mayorResults.map((m,i)=>{const t=team(m.teamId);const p=totalMayorVotes>0?pct(m.totalVotes,totalMayorVotes):"0.0";return(
                <tr key={m.id}>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"center"}}>{i+1}</td>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"center"}}>{m.no}</td>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc"}}>{m.name}</td>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc"}}>{t.name}</td>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(m.totalVotes)}</td>
                  <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"right"}}>{p}%</td>
                </tr>
              );})}
            </tbody>
          </table>
        </div>

        {/* Mayor by district with invalid/no-vote */}
        <div style={{marginBottom:16}}>
          <div style={{fontWeight:700,fontSize:14,marginBottom:6}}>ผลคะแนนนายกเทศมนตรี — แยกรายเขต</div>
          {state.districts.map(d=>{
            const pm=mayorPerDistrictTotals(d);
            const {inv,nv}=mayorInvalidNoVoteByDistrict(d);
            const distTotal=Object.values(pm).reduce((a,b)=>a+b,0);
            return (
              <div key={d.id} style={{marginBottom:10}}>
                <div style={{fontWeight:600,fontSize:12,marginBottom:4}}>{d.name} (รวม {fmt(distTotal)} คะแนน • บัตรเสีย {fmt(inv)} • ไม่ประสงค์ {fmt(nv)})</div>
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:11}}>
                  <thead><tr style={{background:"#f5f5f5"}}>{["เบอร์","ชื่อ-สกุล","สังกัด","คะแนน"].map(h=><th key={h} style={{padding:"4px 6px",border:"1px solid #ddd"}}>{h}</th>)}</tr></thead>
                  <tbody>
                    {state.mayorCandidates.map(m=>{const t=team(m.teamId);return(
                      <tr key={m.id}>
                        <td style={{padding:"4px 6px",border:"1px solid #ddd",textAlign:"center"}}>{m.no}</td>
                        <td style={{padding:"4px 6px",border:"1px solid #ddd"}}>{m.name}</td>
                        <td style={{padding:"4px 6px",border:"1px solid #ddd"}}>{t.name}</td>
                        <td style={{padding:"4px 6px",border:"1px solid #ddd",textAlign:"right"}}>{fmt(pm[m.id]||0)}</td>
                      </tr>
                    );})}
                  </tbody>
                </table>
              </div>
            );
          })}
        </div>

        {state.districts.map(d=>{
          const cs=memberByDistrict[d.id]||[];
          return (
            <div key={d.id} style={{marginBottom:16}}>
              <div style={{fontWeight:700,fontSize:14,marginBottom:6}}>คะแนนสมาชิก — {d.name}</div>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr style={{background:"#eee"}}>{["อันดับ","เบอร์","ชื่อ-สกุล","สังกัด","คะแนน","สถานะ"].map(h=><th key={h} style={{padding:"5px 8px",border:"1px solid #ccc"}}>{h}</th>)}</tr></thead>
                <tbody>
                  {cs.map((c,i)=>{const t=team(c.teamId);return(
                    <tr key={c.id}>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"center"}}>{i+1}</td>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"center"}}>{c.no}</td>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc"}}>{c.name}</td>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc"}}>{t.name}</td>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"right"}}>{fmt(c.totalVotes)}</td>
                      <td style={{padding:"5px 8px",border:"1px solid #ccc",textAlign:"center"}}>{i<state.maxSeats?"✓ ชนะ":""}</td>
                    </tr>
                  );})}
                </tbody>
              </table>
            </div>
          );
        })}

        <div style={{marginTop:24,paddingTop:12,borderTop:"1px solid #ccc",fontSize:11,color:"#666"}}>
          เอกสารนี้สร้างจากระบบติดตามคะแนนภายใน (เอกชน) เพื่อใช้อ้างอิงเบื้องต้นเท่านั้น ผลการเลือกตั้งที่เป็นทางการต้องรอประกาศจากหน่วยงานที่มีอำนาจตามกฎหมาย
        </div>
      </div>

      <style>{`
        @media print {
          body * { visibility: hidden; }
          #print-summary, #print-summary * { visibility: visible; }
          #print-summary { position: absolute; left: 0; top: 0; width: 100%; }
        }
      `}</style>
    </div>
  );
}


function LogView({state,S}) {
  const th=S.th;
  return(<div style={S.card}><h3 style={{color:th.text,marginTop:0}}>📋 ประวัติ ({state.scoreLog.length} รายการ)</h3>
    {state.scoreLog.length===0&&<div style={{color:th.textMuted}}>ยังไม่มีประวัติ</div>}
    {[...state.scoreLog].reverse().map((l,i)=>{const d=state.districts.find(x=>x.id===l.did);return(
      <div key={i} style={{background:th.bg3,borderRadius:8,padding:"8px 12px",marginBottom:6,display:"flex",justifyContent:"space-between",flexWrap:"wrap",gap:6}}>
        <div><span style={{color:th.text,fontSize:13}}>{l.action} — {d?.name||l.did} / {getUnitName(state,l.did,l.u)}</span>{l.reporter&&<span style={{color:"#60a5fa",fontSize:12,marginLeft:8}}>👤 {l.reporter}</span>}</div>
        <span style={{color:th.textMuted,fontSize:11}}>{new Date(l.time).toLocaleString("th-TH")}</span>
      </div>
    );})}
  </div>);
}

function PublicView({state,tab,setTab,mayorResults,memberByDistrict,totalMayorVotes,voterStats,team,S}) {
  const th=S.th;
  const [countdown,setCd]=useState(state.notifications?.autoRefreshSec||30);
  const [now,setNow]=useState(Date.now());
  const rs=state.notifications?.autoRefreshSec||30;
  useEffect(()=>{setCd(rs);const t=setInterval(()=>{setCd(c=>c<=1?rs:c-1);setNow(Date.now());},1000);return()=>clearInterval(t);},[rs]);
  const {totalReg,totalCame,totalUnits,doneUnits,doneUnitsMember,lastUpdated}=voterStats;
  const progPct=totalUnits>0?(doneUnits/totalUnits)*100:0;
  const progPctMember=totalUnits>0?(doneUnitsMember/totalUnits)*100:0;
  const leader=mayorResults[0],second=mayorResults[1];
  const lt=leader?team(leader.teamId):{color:"#3b82f6"};
  const tabs=[{id:"overview",l:"📋 ภาพรวม"},{id:"mayor",l:"🏆 นายก"},...state.districts.map(d=>({id:d.id,l:`🗺️ ${d.name}`})),{id:"council",l:"🏛️ สภา"},{id:"units",l:"📍 รายหน่วย"}];

  function timeAgo(){
    if(!lastUpdated) return "ยังไม่มีการอัปเดต";
    const diff=Math.max(0,Math.floor((now-lastUpdated)/1000));
    if(diff<60) return `${diff} วินาทีที่แล้ว`;
    if(diff<3600) return `${Math.floor(diff/60)} นาทีที่แล้ว`;
    if(diff<86400) return `${Math.floor(diff/3600)} ชั่วโมงที่แล้ว`;
    return new Date(lastUpdated).toLocaleString("th-TH");
  }

  return(<div>
    <AnnouncementBanner state={state} S={S}/>
    <div style={{background:th.hdrBg,borderBottom:`1px solid ${th.border}`,padding:"14px 20px"}}>
      <h1 style={{color:"#60a5fa",margin:0,fontSize:16,fontWeight:800}}>🗳️ {state.electionName}</h1>
      <div style={{color:th.textMuted,fontSize:11}}>{state.municipality} • {state.province} • {state.electionDate}</div>
      <div style={{color:"#60a5fa",fontSize:10,marginTop:4}}>🕐 อัปเดตล่าสุด: {timeAgo()}</div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8,marginTop:10}}>
        <div style={{background:`${th.bg}99`,borderRadius:10,padding:"8px 10px"}}><div style={{color:"#60a5fa",fontWeight:800,fontSize:16}}>{fmt(totalReg)}</div><div style={{color:th.textMuted,fontSize:9}}>ผู้มีสิทธิทั้งตำบล</div></div>
        <div style={{background:`${th.bg}99`,borderRadius:10,padding:"8px 10px"}}><div style={{color:"#10b981",fontWeight:800,fontSize:16}}>{fmt(totalCame)}</div><div style={{color:th.textMuted,fontSize:9}}>ผู้มาใช้สิทธิ ({pct(totalCame,totalReg)}%)</div></div>
        <div style={{background:`${th.bg}99`,borderRadius:10,padding:"8px 10px"}}><div style={{color:"#fbbf24",fontWeight:800,fontSize:16}}>{doneUnits}/{totalUnits}</div><div style={{color:th.textMuted,fontSize:9}}>หน่วยนับเสร็จ ({progPct.toFixed(0)}%)</div></div>
      </div>
      <div style={{marginTop:9}}>
        <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{color:th.textMuted,fontSize:10}}>🏆 นับนายกเสร็จ</span><span style={{color:"#10b981",fontSize:10,fontWeight:700}}>{doneUnits}/{totalUnits} หน่วย ({progPct.toFixed(1)}%)</span></div>
        <Bar pct={progPct} color="#10b981" h={7} bg={th.progBg}/>
      </div>
      <div style={{marginTop:7}}>
        <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{color:th.textMuted,fontSize:10}}>👤 นับสมาชิกเสร็จ</span><span style={{color:"#a78bfa",fontSize:10,fontWeight:700}}>{doneUnitsMember}/{totalUnits} หน่วย ({progPctMember.toFixed(1)}%) • 🔄 {countdown}s</span></div>
        <Bar pct={progPctMember} color="#7c3aed" h={7} bg={th.progBg}/>
      </div>
      <div style={{background:"#1e3a5f55",border:"1px solid #1e3a5f",borderRadius:8,padding:"5px 10px",marginTop:8,color:"#60a5fa",fontSize:10,textAlign:"center"}}>
        📊 ผลคะแนนที่แสดงในระบบนี้เป็นการนับอย่างไม่เป็นทางการ
      </div>
    </div>
    {leader&&leader.totalVotes>0&&(
      <div style={{background:`linear-gradient(135deg,${lt.color}33,${th.bg})`,padding:"11px 18px",borderBottom:`2px solid ${lt.color}44`}}>
        <div style={{fontSize:10,color:"#fbbf24",fontWeight:700,marginBottom:4}}>🥇 ผู้นำนายกอันดับ 1</div>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          <div style={{width:42,height:42,borderRadius:"50%",background:lt.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:22}}>{leader.emoji}</div>
          <div style={{flex:1}}><div style={{color:th.text,fontSize:15,fontWeight:800}}>เบอร์ {leader.no} {leader.name}</div><div style={{color:th.textSub,fontSize:11}}>{fmt(leader.totalVotes)} คะแนน • {totalMayorVotes>0?pct(leader.totalVotes,totalMayorVotes):0}%</div>{second&&second.totalVotes>0&&<span style={{color:"#10b981",fontSize:10,fontWeight:700}}>นำห่าง {fmt(leader.totalVotes-second.totalVotes)} คะแนน</span>}</div>
        </div>
      </div>
    )}
    <div style={{display:"flex",gap:6,padding:"9px 14px",overflowX:"auto",background:th.bg,borderBottom:`1px solid ${th.border}`}}>
      {tabs.map(t=><button key={t.id} onClick={()=>setTab(t.id)} style={{...S.tab(tab===t.id),whiteSpace:"nowrap",fontSize:11}}>{t.l}</button>)}
    </div>
    <div style={{padding:"12px 16px",maxWidth:960,margin:"0 auto"}}>
      {tab==="overview"&&<PubOverview state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} totalMayorVotes={totalMayorVotes} voterStats={voterStats} team={team} S={S}/>}
      {tab==="mayor"&&<PubMayor state={state} mayorResults={mayorResults} totalMayorVotes={totalMayorVotes} team={team} S={S}/>}
      {state.districts.map(d=>tab===d.id&&<PubMember key={d.id} district={d} state={state} memberByDistrict={memberByDistrict} team={team} S={S}/>)}
      {tab==="council"&&<CouncilView state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} team={team} S={S} setState={()=>{}}/>}
      {tab==="units"&&<PubUnits state={state} mayorResults={mayorResults} memberByDistrict={memberByDistrict} team={team} S={S}/>}
    </div>
  </div>);
}

function PubOverview({state,mayorResults,memberByDistrict,totalMayorVotes,voterStats,team,S}) {
  const th=S.th;const ms=state.maxSeats;
  return(<div>
    <div style={{color:"#fbbf24",fontSize:11,fontWeight:800,marginBottom:10,letterSpacing:1}}>🏆 คะแนนนายก</div>
    <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(210px,1fr))",gap:10,marginBottom:18}}>
      {mayorResults.map((m,i)=>{const t=team(m.teamId);const p=totalMayorVotes>0?(m.totalVotes/totalMayorVotes)*100:0;const isL=i===0;return(
        <div key={m.id} style={{background:isL?t.color+"18":th.bg2,borderRadius:14,padding:13,border:`2px solid ${isL?t.color+"66":th.border}`}}>
          <div style={{display:"flex",alignItems:"center",gap:9,marginBottom:7}}>
            <div style={{width:40,height:40,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:20}}>{m.emoji}</div>
            <div><div style={{display:"flex",gap:5,alignItems:"center"}}><span style={{color:"#fbbf24",fontWeight:900,fontSize:15}}>{i+1}</span>{isL&&<span style={{background:"#fbbf24",color:"#000",borderRadius:6,padding:"0 5px",fontSize:9,fontWeight:800}}>🥇 นำ</span>}</div><div style={{color:th.text,fontWeight:700,fontSize:12}}>เบอร์ {m.no} {m.name}</div><Badge color={t.color}>{t.name}</Badge></div>
          </div>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"baseline",marginBottom:4}}><span style={{color:t.color,fontWeight:900,fontSize:18}}>{fmt(m.totalVotes)}</span><span style={{color:th.textMuted,fontSize:11}}>{p.toFixed(1)}%</span></div>
          <Bar pct={p} color={t.color} h={7} bg={th.progBg}/>
          {!isL&&m.totalVotes>0&&<div style={{color:"#f59e0b",fontSize:10,marginTop:4}}>📊 ตามอยู่ {fmt(mayorResults[0].totalVotes-m.totalVotes)} คะแนน</div>}
        </div>
      );})}
    </div>
    <div style={{color:"#fbbf24",fontSize:11,fontWeight:800,marginBottom:10,letterSpacing:1}}>👥 ภาพรวมสมาชิก รายเขต</div>
    {state.districts.map(d=>{const cs=memberByDistrict[d.id]||[];const tot=cs.reduce((a,c)=>a+c.totalVotes,0);return(
      <div key={d.id} style={{...S.card,marginBottom:10}}>
        <div style={{display:"flex",justifyContent:"space-between",marginBottom:9}}><span style={{color:"#60a5fa",fontWeight:700,fontSize:13}}>🗺️ {d.name}</span><span style={{color:th.textMuted,fontSize:11}}>ที่นั่ง {ms} / {cs.length} คน</span></div>
        {cs.map((c,i)=>{const t=team(c.teamId);const isW=i<ms;const p=tot>0?(c.totalVotes/tot)*100:0;return(
          <div key={c.id} style={{display:"flex",alignItems:"center",gap:7,marginBottom:6,opacity:isW?1:0.55}}>
            <span style={{color:isW?"#fbbf24":"#334155",fontWeight:900,width:18,fontSize:11}}>{i+1}</span>
            <div style={{width:24,height:24,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12}}>{c.emoji}</div>
            <div style={{flex:1}}><div style={{display:"flex",alignItems:"center",gap:4,marginBottom:2}}><span style={{color:th.text,fontSize:10,fontWeight:600}}>เบอร์ {c.no} {c.name}</span>{isW&&<span style={{background:"#10b981",color:"#fff",borderRadius:4,padding:"0 4px",fontSize:8,fontWeight:800}}>✓</span>}</div><Bar pct={p} color={isW?t.color:t.color+"77"} h={4} bg={th.progBg}/></div>
            <span style={{color:isW?t.color:th.textMuted,fontWeight:700,fontSize:11,width:42,textAlign:"right"}}>{fmt(c.totalVotes)}</span>
          </div>
        );})}
      </div>
    );})}
  </div>);
}

function PubMayor({state,mayorResults,totalMayorVotes,team,S}) {
  const th=S.th;const [mode,setMode]=useState("overall");const [chart,setChart]=useState("bar");
  const distD=state.districts.map(d=>{const pm={};state.mayorCandidates.forEach(m=>{pm[m.id]=0;});for(let u=0;u<d.units;u++){const s=state.scores[gk(d.id,u)];if(s?.reportedMayor)state.mayorCandidates.forEach(m=>{pm[m.id]+=(s.mayorVotes?.[m.id]||0);});}return{d,pm,tot:Object.values(pm).reduce((a,b)=>a+b,0)};});
  return(<div>
    <h2 style={{color:th.text,marginTop:0,fontSize:16}}>🏆 รายงานคะแนนนายก</h2>
    <div style={{display:"flex",gap:6,marginBottom:10,flexWrap:"wrap"}}>
      {[["overall","ภาพรวม"],["district","รายเขต"],["unit","รายหน่วย"]].map(([m,l])=><button key={m} onClick={()=>setMode(m)} style={{...S.tab(mode===m),fontSize:11}}>📊 {l}</button>)}
      <div style={{marginLeft:"auto",display:"flex",gap:4}}><button onClick={()=>setChart("bar")} style={{...S.tab(chart==="bar"),fontSize:10}}>แท่ง</button><button onClick={()=>setChart("pie")} style={{...S.tab(chart==="pie"),fontSize:10}}>กลม</button></div>
    </div>
    {mode==="overall"&&(chart==="bar"?(
      <div style={S.card}>{mayorResults.map((m,i)=>{const t=team(m.teamId);const p=totalMayorVotes>0?(m.totalVotes/totalMayorVotes)*100:0;const maxV=mayorResults[0]?.totalVotes||1;return(
        <div key={m.id} style={{marginBottom:13}}>
          <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
            <div style={{width:32,height:32,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:17}}>{m.emoji}</div>
            <div style={{flex:1}}><div style={{color:th.text,fontWeight:700,fontSize:12}}>เบอร์ {m.no} {m.name}</div><Badge color={t.color}>{t.name}</Badge></div>
            <div style={{textAlign:"right"}}><div style={{color:t.color,fontWeight:900,fontSize:17}}>{fmt(m.totalVotes)}</div><div style={{color:th.textMuted,fontSize:10}}>{p.toFixed(1)}%</div></div>
          </div>
          <Bar pct={maxV>0?(m.totalVotes/maxV)*100:0} color={t.color} h={11} bg={th.progBg}/>
          {i>0&&m.totalVotes>0&&<div style={{color:"#f59e0b",fontSize:10,marginTop:3}}>📊 ตามอยู่ {fmt(mayorResults[0].totalVotes-m.totalVotes)} คะแนน</div>}
        </div>
      );})}</div>
    ):<div style={S.card}><PieChart data={mayorResults.map(m=>({label:`เบอร์${m.no} ${m.name}`,value:m.totalVotes,color:team(m.teamId).color}))} th={th}/></div>)}
    {mode==="district"&&(chart==="bar"?distD.map(({d,pm,tot})=>(
      <div key={d.id} style={{...S.card,marginBottom:10}}>
        <div style={{color:"#60a5fa",fontWeight:700,marginBottom:9,fontSize:13}}>🗺️ {d.name} — รวม {fmt(tot)}</div>
        {state.mayorCandidates.map(m=>{const t=team(m.teamId);const v=pm[m.id]||0;const p=tot>0?(v/tot)*100:0;return(
          <div key={m.id} style={{display:"flex",alignItems:"center",gap:7,marginBottom:7}}>
            <span style={{color:th.textSub,fontSize:10,width:48}}>เบอร์ {m.no}</span>
            <div style={{flex:1}}><Bar pct={p} color={t.color} h={10} bg={th.progBg}/></div>
            <span style={{color:t.color,fontWeight:700,fontSize:10,width:62,textAlign:"right"}}>{fmt(v)} ({p.toFixed(0)}%)</span>
          </div>
        );})}
      </div>
    )):(<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:10}}>{distD.map(({d,pm})=><div key={d.id} style={S.card}><div style={{color:"#60a5fa",fontWeight:700,fontSize:12,marginBottom:5,textAlign:"center"}}>{d.name}</div><PieChart data={state.mayorCandidates.map(m=>({label:`เบอร์${m.no}`,value:pm[m.id]||0,color:team(m.teamId).color}))} compact th={th}/></div>)}</div>))}
    {mode==="unit"&&state.districts.map(d=>(
      <div key={d.id} style={{...S.card,marginBottom:10}}>
        <div style={{color:"#60a5fa",fontWeight:700,marginBottom:9,fontSize:13}}>🗺️ {d.name}</div>
        {chart==="bar"?(
          <div style={{overflowX:"auto"}}><div style={{display:"flex",gap:5,minWidth:d.units*92}}>
            {Array.from({length:d.units}).map((_,u)=>{const s=state.scores[gk(d.id,u)];const maxV=Math.max(...state.mayorCandidates.map(m=>s?.reportedMayor?(s.mayorVotes?.[m.id]||0):0),1);const tot=state.mayorCandidates.reduce((a,m)=>a+(s?.reportedMayor?(s.mayorVotes?.[m.id]||0):0),0);return(
              <div key={u} style={{flex:1,background:th.bg3,borderRadius:8,padding:7,minWidth:78,textAlign:"center"}}>
                <div style={{color:th.text,fontSize:8,fontWeight:700,marginBottom:4,lineHeight:1.2}}>{getUnitName(state,d.id,u)}</div>
                <div style={{display:"flex",gap:2,alignItems:"flex-end",height:54,justifyContent:"center"}}>
                  {state.mayorCandidates.map(m=>{const t=team(m.teamId);const v=s?.reportedMayor?(s.mayorVotes?.[m.id]||0):0;const h=maxV>0?Math.max((v/maxV)*48,v>0?3:0):0;return(<div key={m.id} style={{display:"flex",flexDirection:"column",alignItems:"center",gap:1}}><span style={{color:t.color,fontSize:6,fontWeight:700}}>{v>0?v:""}</span><div style={{width:12,height:h,background:t.color,borderRadius:"2px 2px 0 0"}}/></div>);})}
                </div>
                <div style={{color:th.textMuted,fontSize:7,marginTop:3}}>รวม {tot}</div>
              </div>
            );})}
          </div></div>
        ):(<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(110px,1fr))",gap:8}}>{Array.from({length:d.units}).map((_,u)=>{const s=state.scores[gk(d.id,u)];return(<div key={u}><div style={{color:th.textSub,fontSize:9,textAlign:"center",marginBottom:2}}>{getUnitName(state,d.id,u)}</div><PieChart data={state.mayorCandidates.map(m=>({label:`${m.no}`,value:s?.reportedMayor?(s.mayorVotes?.[m.id]||0):0,color:team(m.teamId).color}))} compact th={th}/></div>);})}</div>)}
      </div>
    ))}
  </div>);
}

function PubMember({district,state,memberByDistrict,team,S}) {
  const th=S.th;const [mode,setMode]=useState("overall");const [chart,setChart]=useState("bar");
  const cs=memberByDistrict[district.id]||[];const ms=state.maxSeats;const tot=cs.reduce((a,c)=>a+c.totalVotes,0);
  const unitData=Array.from({length:district.units}).map((_,u)=>{const s=state.scores[gk(district.id,u)];const mv=state.memberCandidates.filter(c=>c.districtId===district.id).map(c=>({...c,votes:s?.reportedMember?(s.memberVotes?.[c.id]||0):0})).sort((a,b)=>b.votes-a.votes);return{u,unitName:getUnitName(state,district.id,u),mv,tot:mv.reduce((a,c)=>a+c.votes,0),done:s?.reportedMember};});
  return(<div>
    <h2 style={{color:th.text,marginTop:0,fontSize:16}}>🗺️ {district.name} — คะแนนสมาชิก</h2>
    <div style={{display:"flex",gap:6,marginBottom:10,flexWrap:"wrap"}}>
      {[["overall","ภาพรวม"],["unit","รายหน่วย"]].map(([m,l])=><button key={m} onClick={()=>setMode(m)} style={{...S.tab(mode===m),fontSize:11}}>📊 {l}</button>)}
      <div style={{marginLeft:"auto",display:"flex",gap:4}}><button onClick={()=>setChart("bar")} style={{...S.tab(chart==="bar"),fontSize:10}}>แท่ง</button><button onClick={()=>setChart("pie")} style={{...S.tab(chart==="pie"),fontSize:10}}>กลม</button></div>
    </div>
    {mode==="overall"&&(chart==="bar"?(
      <div style={S.card}>{cs.map((c,i)=>{const t=team(c.teamId);const isW=i<ms;const p=tot>0?(c.totalVotes/tot)*100:0;const maxV=cs[0]?.totalVotes||1;return(
        <div key={c.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:9,opacity:isW?1:0.6}}>
          <span style={{color:isW?"#fbbf24":"#334155",fontWeight:900,width:18,fontSize:11}}>{i+1}</span>
          <div style={{width:26,height:26,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:13}}>{c.emoji}</div>
          <div style={{flex:1}}><div style={{display:"flex",gap:4,alignItems:"center",marginBottom:2}}><span style={{color:th.text,fontSize:11,fontWeight:600}}>เบอร์ {c.no} {c.name}</span>{isW&&<span style={{background:"#10b981",color:"#fff",borderRadius:4,padding:"0 4px",fontSize:8,fontWeight:800}}>✓ ชนะ</span>}</div><Bar pct={maxV>0?(c.totalVotes/maxV)*100:0} color={t.color} h={6} bg={th.progBg}/></div>
          <div style={{textAlign:"right"}}><div style={{color:isW?t.color:th.textSub,fontWeight:800,fontSize:13}}>{fmt(c.totalVotes)}</div><div style={{color:th.textMuted,fontSize:9}}>{p.toFixed(1)}%</div></div>
        </div>
      );})}</div>
    ):<div style={S.card}><PieChart data={cs.map(c=>({label:`เบอร์${c.no} ${c.name}`,value:c.totalVotes,color:team(c.teamId).color}))} th={th}/></div>)}
    {mode==="unit"&&(chart==="bar"?(
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))",gap:9}}>
        {unitData.map(({u,unitName,mv,tot:ut,done})=>(
          <div key={u} style={S.cardSm}>
            <div style={{color:"#60a5fa",fontSize:11,fontWeight:700,marginBottom:5}}>{unitName}{!done&&<span style={{color:th.textMuted,fontSize:8,marginLeft:5}}>(รอยืนยัน)</span>}</div>
            {mv.filter(c=>c.votes>0).map((c,i)=>{const t=team(c.teamId);const isW=i<ms;const maxV=mv[0]?.votes||1;return(
              <div key={c.id} style={{display:"flex",alignItems:"center",gap:5,marginBottom:4,opacity:isW?1:0.55}}>
                <span style={{color:isW?"#fbbf24":"#334155",fontWeight:800,width:13,fontSize:9}}>{i+1}</span>
                <div style={{width:16,height:16,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:8}}>{c.emoji}</div>
                <div style={{flex:1}}><div style={{display:"flex",alignItems:"center",gap:2}}><span style={{color:th.text,fontSize:8,fontWeight:600}}>เบอร์{c.no}</span>{isW&&<span style={{background:"#fbbf24",color:"#000",borderRadius:2,padding:"0 2px",fontSize:6,fontWeight:800}}>ชนะ</span>}</div><Bar pct={maxV>0?(c.votes/maxV)*100:0} color={t.color} h={2} bg={th.progBg}/></div>
                <span style={{color:isW?t.color:th.textMuted,fontWeight:700,fontSize:9}}>{c.votes}</span>
              </div>
            );})}
            {mv.filter(c=>c.votes>0).length===0&&<div style={{color:th.textMuted,fontSize:10}}>ยังไม่มีข้อมูล</div>}
          </div>
        ))}
      </div>
    ):(<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(130px,1fr))",gap:9}}>{unitData.map(({u,unitName,mv})=><div key={u}><div style={{color:"#60a5fa",fontSize:9,fontWeight:700,textAlign:"center",marginBottom:2}}>{unitName}</div><PieChart data={mv.map(c=>({label:`${c.no}`,value:c.votes,color:team(c.teamId).color}))} compact th={th}/></div>)}</div>))}
  </div>);
}

function PubUnits({state,mayorResults,memberByDistrict,team,S}) {
  const th=S.th;const [selType,setSelType]=useState("status");const ms=state.maxSeats;
  const isMayor=selType==="mayor";const isStatus=selType==="status";
  const selD=(!isMayor&&!isStatus)?state.districts.find(d=>d.id===selType):null;
  function MayorRank(did,u){const s=state.scores[gk(did,u)];if(!s?.reportedMayor)return[];return state.mayorCandidates.map(m=>({...m,votes:s.mayorVotes?.[m.id]||0})).sort((a,b)=>b.votes-a.votes).filter(m=>m.votes>0);}
  function MemRank(did,u){const s=state.scores[gk(did,u)];if(!s?.reportedMember)return[];return state.memberCandidates.filter(c=>c.districtId===did).map(c=>({...c,votes:s.memberVotes?.[c.id]||0})).sort((a,b)=>b.votes-a.votes).filter(c=>c.votes>0);}

  function UCard({did,u,ranked,isDone,isPending,hasData,isWFn}) {
    const s=state.scores[gk(did,u)];const regV=state.districts.find(d=>d.id===did)?.totalVoters?.[u]||0;
    const sc=!hasData?"#6b7280":isDone?"#10b981":isPending?"#f59e0b":"#3b82f6";
    return(
      <div style={{background:th.bg3,borderRadius:12,padding:9,border:`2px solid ${sc}44`}}>
        <div style={{display:"flex",alignItems:"flex-start",gap:4,marginBottom:6,borderBottom:`1px solid ${th.border}`,paddingBottom:6}}>
          <div style={{width:7,height:7,borderRadius:"50%",background:sc,marginTop:3,flexShrink:0}}/>
          <div style={{flex:1}}>
            <div style={{color:th.text,fontWeight:700,fontSize:10}}>{getUnitName(state,did,u)}</div>
            {isDone&&<span style={{background:"#10b98122",color:"#10b981",borderRadius:3,padding:"0 3px",fontSize:7,fontWeight:700}}>✅ ยืนยัน</span>}
            {isPending&&<span style={{background:"#f59e0b22",color:"#f59e0b",borderRadius:3,padding:"0 3px",fontSize:7,fontWeight:700}}>⏳ รอ</span>}
            {hasData&&<div style={{color:th.textMuted,fontSize:7}}>ใช้สิทธิ {s?.voters||0}{regV>0?` / ${regV} (${pct(s?.voters||0,regV)}%)`:""}</div>}
          </div>
        </div>
        {ranked.length>0?ranked.map((item,i)=>{const t=team(item.teamId);const isW=isWFn(i);const tot=ranked.reduce((a,x)=>a+x.votes,0);const p=tot>0?((item.votes/tot)*100).toFixed(0):0;return(
          <div key={item.id} style={{display:"flex",alignItems:"center",gap:4,marginBottom:3,opacity:isW?1:0.5}}>
            <span style={{color:isW?"#fbbf24":"#475569",fontWeight:800,width:11,fontSize:8}}>{i+1}</span>
            <div style={{width:14,height:14,borderRadius:"50%",background:t.color,display:"flex",alignItems:"center",justifyContent:"center",fontSize:7}}>{item.emoji}</div>
            <div style={{flex:1}}>
              <div style={{display:"flex",alignItems:"center",gap:2}}><span style={{color:th.text,fontSize:8,fontWeight:600}}>เบอร์ {item.no}</span>{isW&&<span style={{background:"#fbbf24",color:"#000",borderRadius:2,padding:"0 2px",fontSize:6,fontWeight:800}}>ชนะ</span>}</div>
              <Bar pct={p} color={t.color} h={2} bg={th.border}/>
            </div>
            <span style={{color:isW?t.color:"#64748b",fontWeight:700,fontSize:8}}>{item.votes}</span>
          </div>
        );}):(!hasData?<div style={{color:"#334155",fontSize:9,textAlign:"center"}}>ยังไม่มีข้อมูล</div>:<div style={{color:"#334155",fontSize:9,textAlign:"center"}}>รอยืนยัน</div>)}
      </div>
    );
  }

  // Combined status card: shows mayor + member dots side by side, no candidate rankings (lighter weight)
  function StatusCard({d,u}) {
    const s=state.scores[gk(d.id,u)];
    const regV=d.totalVoters?.[u]||0;
    const hasData=s?.voters>0;
    const isMayorDone=s?.reportedMayor;const isMayorPending=s?.pendingMayor&&!isMayorDone;
    const isMayorComplete=isUnitComplete(s);
    const isMemberDone=isMemberConfirmed(s);const isMemberPending=s?.pendingMember&&!isMemberDone;
    const mayorColor=!hasData?"#6b7280":isMayorPending?"#f59e0b":(isMayorDone&&isMayorComplete)?"#10b981":isMayorDone?"#3b82f6":"#6b7280";
    const memberColor=!hasData?"#6b7280":isMemberPending?"#f59e0b":isMemberDone?"#7c3aed":"#6b7280";
    return (
      <div style={{background:th.bg3,borderRadius:12,padding:10,border:`1px solid ${(isMayorDone&&isMayorComplete)||isMemberDone?"#10b98144":th.border}`}}>
        <div style={{color:th.text,fontWeight:700,fontSize:11,marginBottom:6}}>{d.name} — {getUnitName(state,d.id,u)}</div>
        {hasData&&<div style={{color:th.textMuted,fontSize:9,marginBottom:6}}>ใช้สิทธิ {fmt(s.voters)}{regV>0?` / ${fmt(regV)} (${pct(s.voters,regV)}%)`:""}</div>}
        <div style={{display:"flex",gap:8}}>
          <div style={{flex:1,display:"flex",alignItems:"center",gap:5}}>
            <div style={{width:8,height:8,borderRadius:"50%",background:mayorColor,flexShrink:0}}/>
            <span style={{color:th.textSub,fontSize:9}}>🏆 นายก</span>
          </div>
          <div style={{flex:1,display:"flex",alignItems:"center",gap:5}}>
            <div style={{width:8,height:8,borderRadius:"50%",background:memberColor,flexShrink:0}}/>
            <span style={{color:th.textSub,fontSize:9}}>👤 สมาชิก</span>
          </div>
        </div>
        <div style={{display:"flex",gap:4,flexWrap:"wrap",marginTop:6}}>
          {isMayorDone&&isMayorComplete&&<span style={{background:"#10b98122",color:"#10b981",borderRadius:3,padding:"0 4px",fontSize:8,fontWeight:700}}>✅ นายกเสร็จแล้ว</span>}
          {isMayorPending&&<span style={{background:"#f59e0b22",color:"#f59e0b",borderRadius:3,padding:"0 4px",fontSize:8,fontWeight:700}}>⏳ นายกรอยืนยัน</span>}
          {isMemberDone&&<span style={{background:"#7c3aed22",color:"#a78bfa",borderRadius:3,padding:"0 4px",fontSize:8,fontWeight:700}}>✅ สมาชิกเสร็จแล้ว</span>}
          {isMemberPending&&<span style={{background:"#f59e0b22",color:"#f59e0b",borderRadius:3,padding:"0 4px",fontSize:8,fontWeight:700}}>⏳ สมาชิกรอยืนยัน</span>}
          {!hasData&&<span style={{color:th.textMuted,fontSize:8}}>ยังไม่กรอกข้อมูล</span>}
        </div>
      </div>
    );
  }

  return(<div>
    <h2 style={{color:th.text,marginTop:0,fontSize:16}}>📍 สถานะคะแนนรายหน่วย</h2>
    <div style={{display:"flex",gap:6,marginBottom:10,flexWrap:"wrap"}}>
      <button onClick={()=>setSelType("status")} style={{...S.tab(isStatus),fontSize:11}}>📊 สถานะรวม</button>
      <button onClick={()=>setSelType("mayor")} style={{...S.tab(isMayor),fontSize:11}}>🏆 นายก</button>
      {state.districts.map(d=><button key={d.id} onClick={()=>setSelType(d.id)} style={{...S.tab(selType===d.id),fontSize:11}}>{d.name}</button>)}
    </div>

    {isStatus&&(
      <div>
        <div style={{display:"flex",gap:9,marginBottom:10,flexWrap:"wrap",fontSize:10,color:th.textMuted,alignItems:"center"}}>
          <span style={{fontWeight:700,color:th.textSub}}>สัญลักษณ์:</span>
          <span style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:"#10b981"}}/>นายกเสร็จแล้ว</span>
          <span style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:"#7c3aed"}}/>สมาชิกเสร็จแล้ว</span>
          <span style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:"#f59e0b"}}/>รอยืนยัน</span>
          <span style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:"#6b7280"}}/>ยังไม่กรอก</span>
        </div>
        {state.districts.map(d=>(
          <div key={d.id} style={{...S.card,marginBottom:12}}>
            <div style={{color:"#60a5fa",fontWeight:700,fontSize:12,marginBottom:9}}>🗺️ {d.name}</div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(170px,1fr))",gap:7}}>
              {Array.from({length:d.units}).map((_,u)=><StatusCard key={u} d={d} u={u}/>)}
            </div>
          </div>
        ))}
      </div>
    )}

    {isMayor&&(<div>
    <div style={{display:"flex",gap:9,marginBottom:10,flexWrap:"wrap",fontSize:10,color:th.textMuted}}>
      {[["#10b981","✅ ยืนยัน"],["#f59e0b","⏳ รอยืนยัน"],["#3b82f6","กรอกแล้ว"],["#6b7280","ยังไม่กรอก"]].map(([c,l])=><div key={l} style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:c}}/>{l}</div>)}
    </div>
    {state.districts.map(d=>(
      <div key={d.id} style={{...S.card,marginBottom:12}}>
        <div style={{color:"#60a5fa",fontWeight:700,fontSize:12,marginBottom:9}}>🗺️ {d.name}</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(155px,1fr))",gap:7}}>
          {Array.from({length:d.units}).map((_,u)=>{const s=state.scores[gk(d.id,u)];return <UCard key={u} did={d.id} u={u} ranked={MayorRank(d.id,u)} isDone={s?.reportedMayor} isPending={s?.pendingMayor&&!s?.reportedMayor} hasData={s?.voters>0} isWFn={()=>false}/>;})}
        </div>
      </div>
    ))}
    </div>)}

    {selD&&(<div>
      <div style={{display:"flex",gap:9,marginBottom:10,flexWrap:"wrap",fontSize:10,color:th.textMuted}}>
        {[["#10b981","✅ ยืนยัน"],["#f59e0b","⏳ รอยืนยัน"],["#3b82f6","กรอกแล้ว"],["#6b7280","ยังไม่กรอก"]].map(([c,l])=><div key={l} style={{display:"flex",alignItems:"center",gap:3}}><div style={{width:7,height:7,borderRadius:"50%",background:c}}/>{l}</div>)}
        <span style={{color:"#fbbf24"}}>🏅 = ชนะ {ms} อันดับแรก</span>
      </div>
      <div style={{...S.card,marginBottom:10,background:th.bg3}}>
        <div style={{color:"#60a5fa",fontWeight:700,fontSize:11,marginBottom:7}}>🏅 คะแนนรวม {selD.name}</div>
        <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
          {(memberByDistrict[selD.id]||[]).map((c,i)=>{const t=team(c.teamId);const isW=i<ms;return(
            <div key={c.id} style={{background:isW?t.color+"22":th.bg,border:`1px solid ${isW?t.color+"55":th.border}`,borderRadius:7,padding:"4px 7px",display:"flex",alignItems:"center",gap:3}}>
              <span style={{color:isW?"#fbbf24":"#475569",fontWeight:800,fontSize:9}}>{i+1}</span>
              <span style={{fontSize:11}}>{c.emoji}</span>
              <div><div style={{color:th.text,fontSize:8,fontWeight:600}}>เบอร์ {c.no}</div>{isW&&<span style={{background:"#fbbf24",color:"#000",borderRadius:2,padding:"0 2px",fontSize:6,fontWeight:800}}>ชนะ</span>}</div>
              <span style={{color:isW?t.color:"#64748b",fontWeight:700,fontSize:9}}>{c.totalVotes}</span>
            </div>
          );})}
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(155px,1fr))",gap:7}}>
        {Array.from({length:selD.units}).map((_,u)=>{const s=state.scores[gk(selD.id,u)];return <UCard key={u} did={selD.id} u={u} ranked={MemRank(selD.id,u)} isDone={s?.reportedMember} isPending={s?.pendingMember&&!s?.reportedMember} hasData={s?.voters>0} isWFn={i=>i<ms}/>;})}
      </div>
    </div>)}
  </div>);
}
