// @ts-ignore
import { useState, useCallback, useRef, useMemo, useEffect } from "react";
// @ts-ignore
import * as XLSX from "xlsx";
// @ts-ignore
import { LineChart, Line, XAxis, YAxis, Tooltip, ResponsiveContainer, CartesianGrid } from "recharts";

/* ════════════════════════════════════════════════════════
   ⚙️  CONFIGURAÇÃO — edite aqui
════════════════════════════════════════════════════════ */
const ADMIN_PASSWORD = "admin2025"; // ← sua senha de gestor

/* ════════════════════════════════════════════════════════
   THEME
════════════════════════════════════════════════════════ */
const T = {
  bg:"#05070F", surface:"#090C18", card:"#0D1120",
  border:"#161D30", borderHi:"#1E2940",
  text:"#E8EEFF", textMid:"#5A6882", textDim:"#252E42",
  green:"#00D68F", greenLo:"rgba(0,214,143,0.10)",
  red:"#FF4D6A",   redLo:"rgba(255,77,106,0.10)",
  yellow:"#FFB547",yellowLo:"rgba(255,181,71,0.09)",
  blue:"#4D9FFF",  pink:"#FF6AC1", teal:"#00C2CB",
};

const CLIENT_COLORS = ["#4D9FFF","#00D68F","#FFB547","#FF6AC1","#00C2CB","#A78BFA","#FB923C","#34D399"];
const CLIENT_LOGOS  = ["🏢","🏪","🏥","⚖️","🏫","🏡","🍽️","💼","💆","🏋️"];

/* ════════════════════════════════════════════════════════
   STORAGE HELPERS  (window.storage API — persistent)
════════════════════════════════════════════════════════ */
const CLIENTS_KEY = "adm:clients";
const dataKey = id => `adm:data:${id}`;

async function loadClients() {
  try {
    const r = await window.storage.get(CLIENTS_KEY, true);
    return r ? JSON.parse(r.value) : [];
  } catch { return []; }
}
async function saveClients(list) {
  try { await window.storage.set(CLIENTS_KEY, JSON.stringify(list), true); } catch {}
}
async function loadClientData(id) {
  try {
    const r = await window.storage.get(dataKey(id), true);
    return r ? JSON.parse(r.value) : null;
  } catch { return null; }
}
async function saveClientData(id, rows) {
  try { await window.storage.set(dataKey(id), JSON.stringify(rows), true); } catch {}
}
async function deleteClientData(id) {
  try { await window.storage.delete(dataKey(id), true); } catch {}
}

/* ════════════════════════════════════════════════════════
   FORMATTERS
════════════════════════════════════════════════════════ */
const fmt = {
  brl:  v => v==null?"—":`R$\u00A0${Number(v).toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2})}`,
  brlS: v => { if(v==null)return"—"; if(Math.abs(v)>=1000)return`R$${(v/1000).toFixed(1)}k`; return`R$${Number(v).toFixed(0)}`; },
  pct:  v => v==null?"—":`${Number(v).toFixed(2)}%`,
  num:  v => v==null?"—":Number(v).toLocaleString("pt-BR"),
  numS: v => { if(v==null)return"—"; if(v>=1e6)return`${(v/1e6).toFixed(1)}M`; if(v>=1000)return`${(v/1000).toFixed(1)}k`; return String(Math.round(v)); },
  clean:v => { if(v==null||v===""||v==="-")return null; const n=parseFloat(String(v).replace(/[^\d.,-]/g,"").replace(",",".")); return isNaN(n)?null:n; },
  date: d => d?`${String(d.getDate()).padStart(2,"0")}/${String(d.getMonth()+1).padStart(2,"0")}`:"—",
  dateFull: d => d?`${String(d.getDate()).padStart(2,"0")}/${String(d.getMonth()+1).padStart(2,"0")}/${d.getFullYear()}`:"—",
};

/* ════════════════════════════════════════════════════════
   DATE UTILS
════════════════════════════════════════════════════════ */
function parseDate(v) {
  if(!v) return null;
  if(typeof v==="number"){const d=new Date(Math.round((v-25569)*86400*1000));return isNaN(d.getTime())?null:d;}
  const s=String(v).trim();
  const dmY=s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if(dmY){const d=new Date(+dmY[3],+dmY[2]-1,+dmY[1]);return isNaN(d.getTime())?null:d;}
  const Ymd=s.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
  if(Ymd){const d=new Date(+Ymd[1],+Ymd[2]-1,+Ymd[3]);return isNaN(d.getTime())?null:d;}
  const d=new Date(s);return isNaN(d.getTime())?null:d;
}
const startOfDay=d=>{const n=new Date(d);n.setHours(0,0,0,0);return n;};
const endOfDay  =d=>{const n=new Date(d);n.setHours(23,59,59,999);return n;};
const toISO     =d=>d?`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`:null;

function getPreset(key){
  const now=new Date(),today=startOfDay(now);
  const ago=n=>{const d=new Date(today);d.setDate(d.getDate()-n);return d;};
  switch(key){
    case"today":    return{from:today,to:endOfDay(now)};
    case"yesterday":return{from:ago(1),to:endOfDay(ago(1))};
    case"last7":    return{from:ago(6),to:endOfDay(now)};
    case"last14":   return{from:ago(13),to:endOfDay(now)};
    case"last30":   return{from:ago(29),to:endOfDay(now)};
    case"thisMonth":return{from:new Date(now.getFullYear(),now.getMonth(),1),to:endOfDay(now)};
    case"lastMonth":{const f=new Date(now.getFullYear(),now.getMonth()-1,1);const t=new Date(now.getFullYear(),now.getMonth(),0);return{from:f,to:endOfDay(t)};}
    default:        return{from:null,to:null};
  }
}
const PRESETS=[
  {key:"all",label:"Tudo"},{key:"last7",label:"7 dias"},{key:"last14",label:"14 dias"},
  {key:"last30",label:"30 dias"},{key:"thisMonth",label:"Este mês"},{key:"lastMonth",label:"Mês passado"},
  {key:"yesterday",label:"Ontem"},{key:"today",label:"Hoje"},
];

/* ════════════════════════════════════════════════════════
   COLUMN MAP
════════════════════════════════════════════════════════ */
const COL_MAP={
  "nome da campanha":"campaign","campaign name":"campaign",
  "nome do conjunto de anúncios":"adset","ad set name":"adset",
  "nome do anúncio":"ad","ad name":"ad",
  "valor usado (brl)":"spend","valor gasto (brl)":"spend","amount spent (brl)":"spend",
  "amount spent":"spend","valor usado":"spend","investimento":"spend","spend":"spend","valor gasto":"spend",
  "impressões":"impressions","impressions":"impressions",
  "cliques no link":"clicks","link clicks":"clicks","cliques (todos)":"clicks","clicks":"clicks",
  "ctr (taxa de cliques no link)":"ctr","ctr (link click-through rate)":"ctr","ctr":"ctr",
  "cpm (custo por 1.000 impressões)":"cpm","cpm (cost per 1,000 impressions)":"cpm","cpm":"cpm",
  "cpc (custo por clique no link)":"cpc","cpc (cost per link click)":"cpc","cpc":"cpc",
  "alcance":"reach","reach":"reach","frequência":"frequency","frequency":"frequency",
  "leads":"leads","cadastros de lead":"leads",
  "resultados":"results","results":"results",
  "cliques em mensagem":"wpp","cliques no botão de mensagem":"wpp","messaging conversations started":"wpp",
  "visitas ao perfil":"ig_visits","instagram profile visits":"ig_visits",
  "curtidas na página":"page_likes","post engagement":"engagement","engajamento com a publicação":"engagement",
  "valor de conversão de compras":"revenue",
  "custo por lead":"cpl","cost per lead":"cpl",
  "custo por resultado":"cpa","cost per result":"cpa",
  "dia":"date","day":"date","date":"date","data":"date","período de tempo":"date","reporting starts":"date",
};
const normKey=s=>s.trim().toLowerCase().replace(/\s+/g," ");
function buildHeaderMap(h){const m={};h.forEach(k=>{const v=COL_MAP[normKey(k)];if(v)m[k]=v;});return m;}

function processRaw(raw){
  if(!raw.length)return[];
  const hMap=buildHeaderMap(Object.keys(raw[0]));
  return raw.map(r=>{
    const o={};
    for(const[col,key]of Object.entries(hMap))o[key]=r[col];
    o.name=o.ad||o.adset||o.campaign||"—";
    o.date=o.date?parseDate(o.date):null;
    // serialise date so it survives JSON round-trip
    o.dateISO=o.date?toISO(o.date):null;
    ["spend","impressions","clicks","ctr","cpm","cpc","reach","frequency",
     "leads","results","wpp","ig_visits","page_likes","engagement","revenue","cpl","cpa"]
      .forEach(f=>{if(o[f]!==undefined)o[f]=fmt.clean(o[f]);});
    o.results=o.results??o.leads??null;
    if(!o.cpl&&o.leads&&o.spend)o.cpl=o.spend/o.leads;
    if(!o.cpa&&o.results&&o.spend)o.cpa=o.spend/o.results;
    o.ctr=o.ctr??(o.clicks&&o.impressions?(o.clicks/o.impressions)*100:null);
    return o;
  }).filter(r=>r.spend!=null||r.impressions!=null);
}

// restore dates after JSON parse
function hydrateRows(rows){
  return rows.map(r=>({...r, date: r.dateISO ? parseDate(r.dateISO) : null}));
}

function aggregate(rows){
  const s=k=>rows.reduce((a,r)=>a+(r[k]||0),0);
  const spend=s("spend"),impressions=s("impressions"),clicks=s("clicks"),
    reach=s("reach"),leads=s("leads"),results=s("results"),
    wpp=s("wpp"),ig=s("ig_visits"),eng=s("engagement"),revenue=s("revenue");
  return{
    spend,impressions,clicks,reach,
    leads:leads||null,results:results||null,wpp:wpp||null,
    ig_visits:ig||null,engagement:eng||null,revenue:revenue||null,
    ctr:impressions?(clicks/impressions)*100:null,
    cpm:impressions?(spend/impressions)*1000:null,
    cpc:clicks?spend/clicks:null,
    cpl:leads&&spend?spend/leads:null,
    cpa:results&&spend?spend/results:null,
    frequency:reach?impressions/reach:null,
  };
}

function buildTrendData(rows,metrics){
  const byDate={};
  rows.forEach(r=>{
    if(!r.date)return;
    const key=toISO(r.date);
    if(!byDate[key]){byDate[key]={date:r.date,label:fmt.date(r.date)};}
    metrics.forEach(m=>{byDate[key][m]=(byDate[key][m]||0)+(r[m]||0);});
  });
  return Object.values(byDate).sort((a,b)=>a.date-b.date);
}

/* ════════════════════════════════════════════════════════
   SHARED UI COMPONENTS
════════════════════════════════════════════════════════ */
const GLOBAL_CSS = `
  @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:ital,wght@0,400;0,500;0,600;0,700;0,800;1,400&family=JetBrains+Mono:wght@400;500&display=swap');
  *{box-sizing:border-box;margin:0;padding:0;}
  body{background:#05070F;}
  ::-webkit-scrollbar{width:5px;height:5px;}
  ::-webkit-scrollbar-track{background:#05070F;}
  ::-webkit-scrollbar-thumb{background:#161D30;border-radius:3px;}
  button{transition:opacity .15s,transform .1s;}
  button:hover{opacity:.84;}
  button:active{transform:scale(.97);}
  input:focus,select:focus{outline:none;}
  input[type="date"]::-webkit-calendar-picker-indicator{filter:invert(.4);cursor:pointer;}
  select option{background:#090C18;}
  tbody tr:hover td{background:rgba(255,255,255,0.012);}
  @keyframes fadeUp{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:translateY(0)}}
  @keyframes shake{0%,100%{transform:translateX(0)}25%,75%{transform:translateX(-7px)}50%{transform:translateX(7px)}}
  .fade-up{animation:fadeUp .4s ease forwards;}
`;

function Btn({children,onClick,variant="default",size="md",disabled,style={}}){
  const base={border:"none",cursor:disabled?"not-allowed":"pointer",fontFamily:"inherit",fontWeight:700,borderRadius:9,display:"inline-flex",alignItems:"center",justifyContent:"center",gap:6,opacity:disabled?.5:1};
  const sizes={sm:{padding:"5px 12px",fontSize:11},md:{padding:"8px 18px",fontSize:13},lg:{padding:"12px 26px",fontSize:14}};
  const variants={
    default:{background:T.card,border:`1px solid ${T.border}`,color:T.textMid},
    primary:{background:"linear-gradient(135deg,#1877F2,#4D9FFF)",color:"#fff",boxShadow:"0 4px 18px rgba(77,159,255,0.3)"},
    danger:{background:T.redLo,border:`1px solid ${T.red}50`,color:T.red},
    ghost:{background:"transparent",border:`1px solid ${T.border}`,color:T.textMid},
  };
  return <button onClick={onClick} disabled={disabled} style={{...base,...sizes[size],...variants[variant],...style}}>{children}</button>;
}

function KpiCard({label,value,icon,color,sub,rawV,good,hi,lo,budget}){
  const c=useMemo(()=>{
    if(!good||rawV==null||hi==null||lo==null)return color||T.textMid;
    if(good==="high")return rawV>=hi?T.green:rawV<lo?T.red:T.yellow;
    return rawV<=lo?T.green:rawV>hi?T.red:T.yellow;
  },[good,rawV,hi,lo,color]);
  const bPct=budget!=null&&rawV!=null?Math.min((rawV/budget)*100,100):null;
  return(
    <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:14,padding:"18px 20px",position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",inset:0,background:`radial-gradient(ellipse at top left,${c}09,transparent 60%)`,pointerEvents:"none"}}/>
      <div style={{position:"absolute",top:0,left:0,right:0,height:2,background:c,opacity:.8}}/>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:9}}>
        <span style={{fontSize:9,fontWeight:700,letterSpacing:".09em",color:T.textMid,textTransform:"uppercase"}}>{label}</span>
        <span style={{fontSize:16,opacity:.3}}>{icon}</span>
      </div>
      <div style={{fontSize:24,fontWeight:800,color:T.text,letterSpacing:"-.03em",lineHeight:1}}>{value}</div>
      {sub&&<div style={{fontSize:11,color:T.textMid,marginTop:5}}>{sub}</div>}
      {bPct!=null&&(
        <div style={{marginTop:9}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}>
            <span style={{fontSize:9,color:T.textDim}}>Orçamento utilizado</span>
            <span style={{fontSize:9,color:bPct>90?T.red:bPct>70?T.yellow:T.textMid,fontWeight:700}}>{bPct.toFixed(0)}%</span>
          </div>
          <div style={{height:2,background:T.border,borderRadius:2}}>
            <div style={{height:"100%",width:`${bPct}%`,background:bPct>90?T.red:bPct>70?T.yellow:T.green,borderRadius:2}}/>
          </div>
        </div>
      )}
    </div>
  );
}

function FunnelBar({label,value,max,color,fmtFn}){
  const pct=max?Math.min((value/max)*100,100):0;
  return(
    <div style={{marginBottom:11}}>
      <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
        <span style={{fontSize:12,color:T.textMid}}>{label}</span>
        <span style={{fontSize:13,fontWeight:700,color:T.text}}>{fmtFn?fmtFn(value):fmt.num(value)}</span>
      </div>
      <div style={{height:6,background:T.border,borderRadius:3}}>
        <div style={{height:"100%",width:`${pct}%`,background:color,borderRadius:3,boxShadow:`0 0 6px ${color}50`}}/>
      </div>
    </div>
  );
}

const TREND_LINES=[
  {key:"spend",label:"Valor Gasto",color:"#4D9FFF"},
  {key:"leads",label:"Leads",color:"#00D68F"},
  {key:"results",label:"Resultados",color:"#00C2CB"},
  {key:"wpp",label:"Cliques WPP",color:"#25D366"},
  {key:"clicks",label:"Cliques",color:"#FFB547"},
  {key:"impressions",label:"Impressões",color:"#8B6FE8"},
  {key:"reach",label:"Alcance",color:"#FF6AC1"},
  {key:"ig_visits",label:"Visitas IG",color:"#FF4D6A"},
  {key:"cpl",label:"CPL",color:"#00D68F"},
  {key:"cpc",label:"CPC",color:"#FFB547"},
];

const LineTip=({active,payload,label})=>{
  if(!active||!payload?.length)return null;
  return(
    <div style={{background:T.surface,border:`1px solid ${T.borderHi}`,borderRadius:10,padding:"10px 14px",fontSize:12}}>
      <div style={{color:T.textMid,fontWeight:700,marginBottom:5}}>{label}</div>
      {payload.map((p,i)=>(
        <div key={i} style={{color:p.color,fontWeight:600,marginBottom:2}}>{p.name}: {p.value?.toLocaleString("pt-BR")??""}</div>
      ))}
    </div>
  );
};

function DateFilter({allRows,preset,setPreset,customFrom,setCustomFrom,customTo,setCustomTo,dateRange,color}){
  const hasDate=allRows.some(r=>r.date);
  if(!hasDate)return null;
  const min=allRows.reduce((m,r)=>r.date&&(!m||r.date<m)?r.date:m,null);
  const max=allRows.reduce((m,r)=>r.date&&(!m||r.date>m)?r.date:m,null);
  return(
    <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:13,padding:"12px 16px",marginBottom:18,display:"flex",alignItems:"center",gap:9,flexWrap:"wrap"}}>
      <span style={{fontSize:10,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",flexShrink:0}}>📅 Período</span>
      <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
        {PRESETS.map(p=>(
          <button key={p.key} onClick={()=>{setPreset(p.key);setCustomFrom("");setCustomTo("");}}
            style={{padding:"3px 9px",fontSize:11,fontWeight:600,borderRadius:5,cursor:"pointer",border:`1px solid ${preset===p.key?color:T.border}`,background:preset===p.key?`${color}18`:"transparent",color:preset===p.key?color:T.textMid}}>
            {p.label}
          </button>
        ))}
      </div>
      <div style={{display:"flex",alignItems:"center",gap:5,flexWrap:"wrap"}}>
        <span style={{fontSize:11,color:T.textMid}}>De</span>
        <input type="date" value={customFrom} onChange={e=>{setCustomFrom(e.target.value);setPreset("custom");}}
          style={{padding:"3px 7px",borderRadius:5,border:`1px solid ${preset==="custom"&&customFrom?color:T.border}`,background:T.surface,color:T.text,fontSize:11,fontFamily:"inherit"}}/>
        <span style={{fontSize:11,color:T.textMid}}>até</span>
        <input type="date" value={customTo} onChange={e=>{setCustomTo(e.target.value);setPreset("custom");}}
          style={{padding:"3px 7px",borderRadius:5,border:`1px solid ${preset==="custom"&&customTo?color:T.border}`,background:T.surface,color:T.text,fontSize:11,fontFamily:"inherit"}}/>
      </div>
      {min&&max&&<span style={{marginLeft:"auto",fontSize:10,color:T.textDim,whiteSpace:"nowrap"}}>Dados: {fmt.dateFull(min)} – {fmt.dateFull(max)}</span>}
    </div>
  );
}

/* ════════════════════════════════════════════════════════
   DASHBOARD VIEW (shared by admin preview + client view)
════════════════════════════════════════════════════════ */
function DashboardView({rows:allRows,color,clientName}){
  const [preset,setPreset]=useState("all");
  const [customFrom,setCustomFrom]=useState("");
  const [customTo,setCustomTo]=useState("");
  const [budget,setBudget]=useState("");
  const [activeTrends,setActiveTrends]=useState(["spend","leads","wpp"]);

  const dateRange=useMemo(()=>{
    if(preset==="custom")return{from:customFrom?startOfDay(new Date(customFrom)):null,to:customTo?endOfDay(new Date(customTo)):null};
    return getPreset(preset);
  },[preset,customFrom,customTo]);

  const rows=useMemo(()=>{
    if(!dateRange.from&&!dateRange.to)return allRows;
    return allRows.filter(r=>{
      if(!r.date)return true;
      if(dateRange.from&&r.date<dateRange.from)return false;
      if(dateRange.to&&r.date>dateRange.to)return false;
      return true;
    });
  },[allRows,dateRange]);

  const summary=useMemo(()=>rows.length?aggregate(rows):null,[rows]);
  const budgetNum=fmt.clean(budget)||null;
  const trendMetrics=activeTrends.filter(k=>rows.some(r=>r[k]!=null));
  const trendData=useMemo(()=>buildTrendData(rows,trendMetrics),[rows,trendMetrics]);
  const hasDateData=allRows.some(r=>r.date);

  if(!allRows.length)return(
    <div style={{textAlign:"center",padding:"60px 24px",color:T.textMid}}>
      <div style={{fontSize:40,marginBottom:12}}>📭</div>
      <div style={{fontSize:15,fontWeight:700,color:T.text}}>Aguardando dados</div>
      <div style={{fontSize:13,color:T.textDim,marginTop:6}}>O seu gestor ainda não importou a planilha.</div>
    </div>
  );

  return(
    <div>
      {/* Budget input */}
      <div style={{display:"flex",gap:12,marginBottom:16,flexWrap:"wrap",alignItems:"center"}}>
        <div style={{display:"flex",alignItems:"center",gap:8,background:T.card,border:`1px solid ${T.border}`,borderRadius:10,padding:"7px 13px"}}>
          <span style={{fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>💰 Orçamento do período:</span>
          <input value={budget} onChange={e=>setBudget(e.target.value)} placeholder="R$ 0,00"
            style={{width:110,padding:"3px 8px",borderRadius:6,background:T.surface,border:`1px solid ${T.border}`,color:T.text,fontSize:12,fontFamily:"JetBrains Mono"}}/>
        </div>
        {rows.length<allRows.length&&(
          <div style={{fontSize:11,color:color,background:`${color}12`,border:`1px solid ${color}30`,borderRadius:8,padding:"5px 11px"}}>
            📅 {rows.length} de {allRows.length} linhas
          </div>
        )}
      </div>

      {/* Date filter */}
      <DateFilter allRows={allRows} preset={preset} setPreset={setPreset}
        customFrom={customFrom} setCustomFrom={setCustomFrom}
        customTo={customTo} setCustomTo={setCustomTo}
        dateRange={dateRange} color={color}/>

      {rows.length===0?(
        <div style={{textAlign:"center",padding:"50px",color:T.textMid}}>
          <div style={{fontSize:32,marginBottom:10}}>📭</div>
          <div style={{fontWeight:700}}>Nenhum dado no período selecionado</div>
        </div>
      ):summary&&(
        <>
          {/* KPIs */}
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(150px,1fr))",gap:10,marginBottom:20}}>
            <KpiCard label="Valor Gasto"  value={fmt.brl(summary.spend)}        icon="💰" color={color} rawV={summary.spend} budget={budgetNum}/>
            <KpiCard label="Alcance"      value={fmt.numS(summary.reach)}       icon="🌐" color={T.blue}/>
            <KpiCard label="Impressões"   value={fmt.numS(summary.impressions)} icon="👁" color={T.textMid}
              sub={summary.frequency?`Freq. ${summary.frequency.toFixed(1)}x`:null}/>
            <KpiCard label="Cliques"      value={fmt.num(summary.clicks)}       icon="👆" color={T.yellow}/>
            <KpiCard label="CTR"          value={fmt.pct(summary.ctr)}          icon="🎯" color={T.yellow} rawV={summary.ctr} good="high" hi={2} lo={0.5}/>
            <KpiCard label="CPC"          value={fmt.brl(summary.cpc)}          icon="🖱" color={T.yellow}/>
            <KpiCard label="CPM"          value={fmt.brl(summary.cpm)}          icon="📢" color={T.textMid}/>
            {summary.leads!=null   &&<KpiCard label="Leads"       value={fmt.num(summary.leads)}   icon="✉️" color={T.green}/>}
            {summary.results!=null &&<KpiCard label="Resultados"  value={fmt.num(summary.results)} icon="🏆" color={T.green}/>}
            {summary.cpl!=null     &&<KpiCard label="CPL"         value={fmt.brl(summary.cpl)}     icon="💬" color={T.green} rawV={summary.cpl} good="low" hi={200} lo={30}/>}
            {summary.cpa!=null     &&<KpiCard label="Custo/Result."value={fmt.brl(summary.cpa)}    icon="🏷" color={T.teal}/>}
            {summary.wpp!=null     &&<KpiCard label="Cliques WPP" value={fmt.num(summary.wpp)}     icon="💬" color="#25D366"/>}
            {summary.ig_visits!=null&&<KpiCard label="Visitas IG" value={fmt.num(summary.ig_visits)} icon="📸" color={T.pink}/>}
            {summary.engagement!=null&&<KpiCard label="Engajamento" value={fmt.numS(summary.engagement)} icon="❤️" color={T.pink}/>}
          </div>

          {/* Funnel + Efficiency */}
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginBottom:18}}>
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:14,padding:"18px 22px"}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:16}}>🔽 Funil de Resultados</div>
              {[
                {label:"Alcance",         v:summary.reach,      color:T.blue,    fmtFn:fmt.numS},
                {label:"Impressões",      v:summary.impressions,color:"#8B6FE8", fmtFn:fmt.numS},
                {label:"Cliques no link", v:summary.clicks,     color:T.yellow,  fmtFn:fmt.numS},
                {label:"Leads / Form.",   v:summary.leads,      color:T.green,   fmtFn:fmt.numS},
                {label:"Cliques WhatsApp",v:summary.wpp,        color:"#25D366", fmtFn:fmt.numS},
                {label:"Visitas Perfil IG",v:summary.ig_visits, color:T.pink,    fmtFn:fmt.numS},
              ].filter(f=>f.v!=null&&f.v>0).map((f,i)=>(
                <FunnelBar key={i} label={f.label} value={f.v} max={summary.reach||summary.impressions||1} color={f.color} fmtFn={f.fmtFn}/>
              ))}
            </div>
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:14,padding:"18px 22px"}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:16}}>📐 Eficiência</div>
              {[
                {label:"CTR",       v:summary.ctr,       fmtFn:fmt.pct, max:5,                        color:T.yellow},
                {label:"CPC",       v:summary.cpc,       fmtFn:fmt.brl, max:(summary.cpc||0)*2||10,   color:T.yellow,inv:true},
                {label:"CPL",       v:summary.cpl,       fmtFn:fmt.brl, max:(summary.cpl||0)*2||100,  color:T.green, inv:true},
                {label:"CPM",       v:summary.cpm,       fmtFn:fmt.brl, max:(summary.cpm||0)*2||50,   color:T.blue,  inv:true},
                {label:"Frequência",v:summary.frequency, fmtFn:v=>`${v.toFixed(2)}x`,max:10,          color:T.teal},
              ].filter(f=>f.v!=null).map((f,i)=>(
                <FunnelBar key={i} label={f.label} value={f.v} max={f.max} color={f.color} fmtFn={f.fmtFn}/>
              ))}
            </div>
          </div>

          {/* Trend chart */}
          {hasDateData&&trendData.length>1&&(
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:14,padding:"18px 22px",marginBottom:18}}>
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:8,marginBottom:16}}>
                <div style={{fontSize:13,fontWeight:700}}>📈 Evolução Diária</div>
                <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
                  {TREND_LINES.filter(l=>allRows.some(r=>r[l.key]!=null)).map(l=>(
                    <button key={l.key} onClick={()=>setActiveTrends(prev=>prev.includes(l.key)?prev.filter(x=>x!==l.key):[...prev,l.key])}
                      style={{padding:"3px 9px",fontSize:11,fontWeight:600,borderRadius:5,cursor:"pointer",
                        border:`1px solid ${activeTrends.includes(l.key)?l.color:T.border}`,
                        background:activeTrends.includes(l.key)?`${l.color}18`:"transparent",
                        color:activeTrends.includes(l.key)?l.color:T.textMid}}>
                      {l.label}
                    </button>
                  ))}
                </div>
              </div>
              <ResponsiveContainer width="100%" height={260}>
                <LineChart data={trendData} margin={{top:4,right:20,left:0,bottom:0}}>
                  <CartesianGrid strokeDasharray="3 3" stroke={T.border} vertical={false}/>
                  <XAxis dataKey="label" tick={{fill:T.textDim,fontSize:10}} axisLine={false} tickLine={false} interval="preserveStartEnd"/>
                  <YAxis tick={{fill:T.textDim,fontSize:10}} axisLine={false} tickLine={false} width={38}/>
                  <Tooltip content={<LineTip/>}/>
                  {trendMetrics.map(k=>{
                    const m=TREND_LINES.find(l=>l.key===k);
                    return m?<Line key={k} type="monotone" dataKey={k} name={m.label} stroke={m.color} strokeWidth={2} dot={false} activeDot={{r:4}}/>:null;
                  })}
                </LineChart>
              </ResponsiveContainer>
            </div>
          )}

          {/* Table */}
          <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:14,overflow:"hidden"}}>
            <div style={{padding:"12px 18px",borderBottom:`1px solid ${T.border}`,fontSize:12,fontWeight:700}}>
              Campanhas — <span style={{color}}>{rows.length}</span> linhas
            </div>
            <div style={{overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse"}}>
                <thead style={{background:T.surface}}>
                  <tr>
                    {["Campanha","Data","Gasto","Alcance","Impressões","Cliques","CTR","CPC","CPM","Leads","Result.","CPL","WPP","Visitas IG"].map(h=>(
                      <th key={h} style={{padding:"7px 11px",fontSize:9,fontWeight:700,letterSpacing:".07em",textTransform:"uppercase",color:T.textDim,textAlign:h==="Campanha"||h==="Data"?"left":"right",whiteSpace:"nowrap"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {[...rows].sort((a,b)=>(b.spend||0)-(a.spend||0)).map((row,i)=>(
                    <tr key={i} style={{borderBottom:`1px solid ${T.border}`}}>
                      <td style={{padding:"7px 11px",maxWidth:170,minWidth:120}}><div style={{overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontSize:12,color:T.text,fontWeight:500}} title={row.name}>{row.name}</div></td>
                      <td style={{padding:"7px 11px",fontSize:11,color:T.textMid,whiteSpace:"nowrap",fontFamily:"JetBrains Mono"}}>{fmt.dateFull(row.date)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:12,color:T.text,fontWeight:600,whiteSpace:"nowrap"}}>{fmt.brl(row.spend)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.numS(row.reach)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.numS(row.impressions)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.numS(row.clicks)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,whiteSpace:"nowrap"}}>
                        {row.ctr!=null?<span style={{color:row.ctr>=2?T.green:row.ctr>=0.5?T.yellow:T.red,fontWeight:600}}>{fmt.pct(row.ctr)}</span>:<span style={{color:T.textDim}}>—</span>}
                      </td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpc)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpm)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:row.leads?T.green:T.textDim,fontWeight:row.leads?700:400,whiteSpace:"nowrap"}}>{fmt.num(row.leads)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:row.results?T.green:T.textDim,fontWeight:row.results?700:400,whiteSpace:"nowrap"}}>{fmt.num(row.results)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:T.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpl)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:row.wpp?"#25D366":T.textDim,fontWeight:row.wpp?700:400,whiteSpace:"nowrap"}}>{fmt.num(row.wpp)}</td>
                      <td style={{padding:"7px 11px",textAlign:"right",fontSize:11,color:row.ig_visits?T.pink:T.textDim,whiteSpace:"nowrap"}}>{fmt.num(row.ig_visits)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

/* ════════════════════════════════════════════════════════
   ADMIN PANEL
════════════════════════════════════════════════════════ */
function AdminPanel({onLogout}){
  const [clients,setClients]=useState([]);
  const [loading,setLoading]=useState(true);
  const [selected,setSelected]=useState(null); // client id being viewed/managed
  const [view,setView]=useState("list"); // "list" | "preview" | "add"
  const [uploadError,setUploadError]=useState(null);
  const [uploading,setUploading]=useState(false);
  const [saving,setSaving]=useState(false);
  const [clientRows,setClientRows]=useState({});
  const [showDeleteConfirm,setShowDeleteConfirm]=useState(null);

  // Add client form
  const [newName,setNewName]=useState("");
  const [newPassword,setNewPassword]=useState("");
  const [newColor,setNewColor]=useState(CLIENT_COLORS[0]);
  const [newLogo,setNewLogo]=useState(CLIENT_LOGOS[0]);

  const fileRef=useRef();
  const uploadingFor=useRef(null);

  useEffect(()=>{
    loadClients().then(list=>{
      setClients(list);
      setLoading(false);
    });
  },[]);

  const selectedClient=clients.find(c=>c.id===selected);

  const addClient=async()=>{
    if(!newName.trim()||!newPassword.trim())return;
    const id=`client_${Date.now()}`;
    const c={id,name:newName.trim(),password:newPassword.trim(),color:newColor,logo:newLogo,createdAt:new Date().toISOString()};
    const updated=[...clients,c];
    setSaving(true);
    await saveClients(updated);
    setSaving(false);
    setClients(updated);
    setNewName("");setNewPassword("");setNewColor(CLIENT_COLORS[0]);setNewLogo(CLIENT_LOGOS[0]);
    setView("list");
  };

  const deleteClient=async(id)=>{
    const updated=clients.filter(c=>c.id!==id);
    await saveClients(updated);
    await deleteClientData(id);
    setClients(updated);
    setClientRows(prev=>{const n={...prev};delete n[id];return n;});
    if(selected===id){setSelected(null);setView("list");}
    setShowDeleteConfirm(null);
  };

  const parseFile=useCallback((file,clientId)=>{
    setUploadError(null);
    setUploading(true);
    const reader=new FileReader();
    reader.onload=async e=>{
      try{
        const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
        const raw=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""});
        if(!raw.length)throw new Error("Planilha vazia.");
        const processed=processRaw(raw);
        if(!processed.length)throw new Error("Nenhuma linha válida encontrada.");
        await saveClientData(clientId,processed);
        setClientRows(prev=>({...prev,[clientId]:processed}));
        setUploading(false);
      }catch(err){setUploadError(err.message);setUploading(false);}
    };
    reader.readAsArrayBuffer(file);
  },[]);

  const openPreview=async(client)=>{
    setSelected(client.id);
    if(!clientRows[client.id]){
      const stored=await loadClientData(client.id);
      if(stored) setClientRows(prev=>({...prev,[client.id]:hydrateRows(stored)}));
    }
    setView("preview");
  };

  if(loading)return(
    <div style={{minHeight:"100vh",background:T.bg,display:"flex",alignItems:"center",justifyContent:"center",color:T.textMid,fontFamily:"Plus Jakarta Sans"}}>
      <div style={{textAlign:"center"}}>
        <div style={{fontSize:28,marginBottom:10}}>⏳</div>
        <div>Carregando clientes...</div>
      </div>
    </div>
  );

  return(
    <div style={{minHeight:"100vh",background:T.bg,color:T.text,fontFamily:"'Plus Jakarta Sans','Helvetica Neue',sans-serif"}}>
      <style>{GLOBAL_CSS}</style>

      {/* HEADER */}
      <div style={{background:T.surface,borderBottom:`1px solid ${T.border}`,padding:"0 28px",height:56,display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:50}}>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          {view!=="list"&&(
            <button onClick={()=>{setView("list");setSelected(null);}} style={{background:"none",border:"none",color:T.textMid,cursor:"pointer",fontSize:18,padding:"0 6px 0 0"}}>←</button>
          )}
          <div style={{width:30,height:30,borderRadius:8,background:"linear-gradient(135deg,#1877F2,#4D9FFF)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:14,fontWeight:900,color:"#fff"}}>⚡</div>
          <div>
            <div style={{fontSize:13,fontWeight:800,letterSpacing:"-.02em"}}>
              {view==="list"?"Painel do Gestor":view==="add"?"Novo Cliente":selectedClient?.name+" — Preview"}
            </div>
            <div style={{fontSize:10,color:T.textMid}}>Acesso administrativo</div>
          </div>
        </div>
        <Btn onClick={onLogout} size="sm" variant="ghost">Sair</Btn>
      </div>

      <div style={{maxWidth:1200,margin:"0 auto",padding:"28px 24px 80px"}}>

        {/* ── LIST VIEW ── */}
        {view==="list"&&(
          <div className="fade-up">
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:24}}>
              <div>
                <div style={{fontSize:20,fontWeight:800,letterSpacing:"-.02em"}}>Seus Clientes</div>
                <div style={{fontSize:12,color:T.textMid,marginTop:3}}>{clients.length} cliente{clients.length!==1?"s":""} cadastrado{clients.length!==1?"s":""}</div>
              </div>
              <Btn onClick={()=>setView("add")} variant="primary">+ Novo Cliente</Btn>
            </div>

            {clients.length===0?(
              <div style={{textAlign:"center",padding:"80px 24px",border:`2px dashed ${T.border}`,borderRadius:20}}>
                <div style={{fontSize:44,marginBottom:14}}>👥</div>
                <div style={{fontSize:17,fontWeight:700,marginBottom:8}}>Nenhum cliente ainda</div>
                <div style={{fontSize:13,color:T.textMid,marginBottom:24}}>Adicione seu primeiro cliente para começar</div>
                <Btn onClick={()=>setView("add")} variant="primary">+ Adicionar Cliente</Btn>
              </div>
            ):(
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(300px,1fr))",gap:14}}>
                {clients.map(c=>(
                  <div key={c.id} style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:16,overflow:"hidden",position:"relative"}}>
                    <div style={{height:3,background:c.color}}/>
                    <div style={{padding:"18px 20px"}}>
                      <div style={{display:"flex",alignItems:"center",gap:12,marginBottom:14}}>
                        <div style={{width:42,height:42,borderRadius:12,background:`${c.color}18`,border:`1px solid ${c.color}30`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:20,flexShrink:0}}>{c.logo}</div>
                        <div style={{flex:1,minWidth:0}}>
                          <div style={{fontSize:15,fontWeight:700,color:T.text,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{c.name}</div>
                          <div style={{fontSize:11,color:T.textMid,fontFamily:"JetBrains Mono",marginTop:2}}>Senha: {c.password}</div>
                        </div>
                      </div>

                      {/* Upload zone */}
                      <div
                        onDragOver={e=>e.preventDefault()}
                        onDrop={e=>{e.preventDefault();const f=e.dataTransfer.files[0];if(f){uploadingFor.current=c.id;parseFile(f,c.id);}}}
                        onClick={()=>{uploadingFor.current=c.id;fileRef.current.click();}}
                        style={{background:T.surface,border:`1px dashed ${T.borderHi}`,borderRadius:10,padding:"14px",textAlign:"center",cursor:"pointer",marginBottom:12}}>
                        {uploading&&uploadingFor.current===c.id?(
                          <div style={{fontSize:12,color:T.textMid}}>⏳ Processando...</div>
                        ):clientRows[c.id]||true?(
                          <div>
                            <div style={{fontSize:11,color:T.textMid}}>📂 {clientRows[c.id]?`${clientRows[c.id].length} linhas carregadas — clique para atualizar`:"Clique ou arraste a planilha"}</div>
                          </div>
                        ):null}
                      </div>

                      {uploadError&&uploadingFor.current===c.id&&(
                        <div style={{fontSize:11,color:T.red,marginBottom:10,padding:"6px 10px",background:T.redLo,borderRadius:6}}>⚠ {uploadError}</div>
                      )}

                      <div style={{display:"flex",gap:8}}>
                        <Btn onClick={()=>openPreview(c)} size="sm" style={{flex:1,background:`${c.color}18`,border:`1px solid ${c.color}40`,color:c.color}}>👁 Ver Dashboard</Btn>
                        <Btn onClick={()=>setShowDeleteConfirm(c.id)} size="sm" variant="danger">🗑</Btn>
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* ── ADD CLIENT VIEW ── */}
        {view==="add"&&(
          <div className="fade-up" style={{maxWidth:500,margin:"0 auto"}}>
            <div style={{fontSize:18,fontWeight:800,marginBottom:24}}>Adicionar Novo Cliente</div>
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:16,padding:28,display:"flex",flexDirection:"column",gap:18}}>
              <div>
                <label style={{fontSize:11,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",display:"block",marginBottom:7}}>Nome do Cliente *</label>
                <input value={newName} onChange={e=>setNewName(e.target.value)} placeholder="Ex: Clínica Estética Silva"
                  style={{width:"100%",padding:"11px 13px",borderRadius:9,background:T.surface,border:`1px solid ${T.border}`,color:T.text,fontSize:14,fontFamily:"inherit"}}/>
              </div>
              <div>
                <label style={{fontSize:11,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",display:"block",marginBottom:7}}>Senha de Acesso *</label>
                <input value={newPassword} onChange={e=>setNewPassword(e.target.value)} placeholder="Crie uma senha para o cliente"
                  style={{width:"100%",padding:"11px 13px",borderRadius:9,background:T.surface,border:`1px solid ${T.border}`,color:T.text,fontSize:14,fontFamily:"JetBrains Mono"}}/>
                <div style={{fontSize:11,color:T.textDim,marginTop:5}}>O cliente usará essa senha para acessar o dashboard</div>
              </div>
              <div>
                <label style={{fontSize:11,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",display:"block",marginBottom:7}}>Cor do Tema</label>
                <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                  {CLIENT_COLORS.map(col=>(
                    <button key={col} onClick={()=>setNewColor(col)}
                      style={{width:32,height:32,borderRadius:8,background:col,border:`2px solid ${newColor===col?"#fff":"transparent"}`,cursor:"pointer",boxShadow:newColor===col?`0 0 10px ${col}60`:"none"}}/>
                  ))}
                </div>
              </div>
              <div>
                <label style={{fontSize:11,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",display:"block",marginBottom:7}}>Ícone</label>
                <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                  {CLIENT_LOGOS.map(logo=>(
                    <button key={logo} onClick={()=>setNewLogo(logo)}
                      style={{width:36,height:36,borderRadius:9,border:`1px solid ${newLogo===logo?newColor:T.border}`,background:newLogo===logo?`${newColor}18`:T.surface,fontSize:18,cursor:"pointer"}}>
                      {logo}
                    </button>
                  ))}
                </div>
              </div>

              {/* Preview */}
              <div style={{background:T.surface,border:`1px solid ${T.border}`,borderRadius:10,padding:"12px 16px",display:"flex",alignItems:"center",gap:12}}>
                <div style={{width:38,height:38,borderRadius:10,background:`${newColor}18`,border:`1px solid ${newColor}40`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>{newLogo}</div>
                <div>
                  <div style={{fontSize:14,fontWeight:700,color:newName?T.text:T.textDim}}>{newName||"Nome do cliente"}</div>
                  <div style={{fontSize:11,color:T.textMid,marginTop:1}}>Dashboard de Performance</div>
                </div>
                <div style={{marginLeft:"auto",height:3,width:40,borderRadius:2,background:newColor}}/>
              </div>

              <div style={{display:"flex",gap:10,justifyContent:"flex-end"}}>
                <Btn onClick={()=>setView("list")} variant="ghost">Cancelar</Btn>
                <Btn onClick={addClient} variant="primary" disabled={!newName.trim()||!newPassword.trim()||saving}>
                  {saving?"Salvando...":"✓ Criar Cliente"}
                </Btn>
              </div>
            </div>
          </div>
        )}

        {/* ── PREVIEW VIEW ── */}
        {view==="preview"&&selectedClient&&(
          <div className="fade-up">
            <div style={{display:"flex",alignItems:"center",gap:12,marginBottom:20,background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:"12px 18px"}}>
              <div style={{width:36,height:36,borderRadius:10,background:`${selectedClient.color}18`,border:`1px solid ${selectedClient.color}40`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>{selectedClient.logo}</div>
              <div>
                <div style={{fontSize:14,fontWeight:700}}>{selectedClient.name}</div>
                <div style={{fontSize:11,color:T.textMid}}>Visualização do cliente · senha: <span style={{fontFamily:"JetBrains Mono",color:selectedClient.color}}>{selectedClient.password}</span></div>
              </div>
              <div style={{marginLeft:"auto",display:"flex",gap:8}}>
                <Btn size="sm" onClick={()=>{uploadingFor.current=selectedClient.id;fileRef.current.click();}} style={{background:`${selectedClient.color}18`,border:`1px solid ${selectedClient.color}40`,color:selectedClient.color}}>
                  📂 Atualizar planilha
                </Btn>
              </div>
            </div>
            <DashboardView rows={clientRows[selectedClient.id]||[]} color={selectedClient.color} clientName={selectedClient.name}/>
          </div>
        )}

      </div>

      {/* hidden file input */}
      <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" style={{display:"none"}}
        onChange={e=>{if(e.target.files[0]&&uploadingFor.current)parseFile(e.target.files[0],uploadingFor.current);e.target.value="";}}/>

      {/* Delete confirm modal */}
      {showDeleteConfirm&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,.7)",backdropFilter:"blur(4px)",zIndex:200,display:"flex",alignItems:"center",justifyContent:"center",padding:24}}>
          <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:16,padding:28,maxWidth:380,width:"100%",textAlign:"center"}}>
            <div style={{fontSize:32,marginBottom:12}}>🗑️</div>
            <div style={{fontSize:16,fontWeight:700,marginBottom:8}}>Excluir cliente?</div>
            <div style={{fontSize:13,color:T.textMid,marginBottom:24}}>
              Todos os dados de <strong style={{color:T.text}}>{clients.find(c=>c.id===showDeleteConfirm)?.name}</strong> serão removidos permanentemente.
            </div>
            <div style={{display:"flex",gap:10,justifyContent:"center"}}>
              <Btn onClick={()=>setShowDeleteConfirm(null)} variant="ghost">Cancelar</Btn>
              <Btn onClick={()=>deleteClient(showDeleteConfirm)} variant="danger">Confirmar exclusão</Btn>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* ════════════════════════════════════════════════════════
   CLIENT VIEW
════════════════════════════════════════════════════════ */
function ClientView({client,onLogout}){
  const [rows,setRows]=useState(null);
  const [loading,setLoading]=useState(true);

  useEffect(()=>{
    loadClientData(client.id).then(stored=>{
      setRows(stored?hydrateRows(stored):[]);
      setLoading(false);
    });
  },[client.id]);

  if(loading)return(
    <div style={{minHeight:"100vh",background:T.bg,display:"flex",alignItems:"center",justifyContent:"center",color:T.textMid,fontFamily:"Plus Jakarta Sans"}}>
      <div style={{textAlign:"center"}}>
        <div style={{fontSize:28,marginBottom:10}}>⏳</div>
        <div>Carregando seus dados...</div>
      </div>
    </div>
  );

  return(
    <div style={{minHeight:"100vh",background:T.bg,color:T.text,fontFamily:"'Plus Jakarta Sans','Helvetica Neue',sans-serif"}}>
      <style>{GLOBAL_CSS}</style>
      {/* Header */}
      <div style={{background:T.surface,borderBottom:`1px solid ${T.border}`,padding:"0 28px",height:56,display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:50}}>
        <div style={{display:"flex",alignItems:"center",gap:11}}>
          <div style={{width:30,height:30,borderRadius:8,background:`linear-gradient(135deg,${client.color},${client.color}99)`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:14,boxShadow:`0 0 12px ${client.color}40`}}>{client.logo}</div>
          <div>
            <div style={{fontSize:13,fontWeight:800,letterSpacing:"-.02em"}}>{client.name}</div>
            <div style={{fontSize:10,color:T.textMid}}>Dashboard de Performance · Mídia Paga</div>
          </div>
        </div>
        <Btn onClick={onLogout} size="sm" variant="ghost">Sair</Btn>
      </div>
      <div style={{maxWidth:1300,margin:"0 auto",padding:"28px 24px 80px"}}>
        <DashboardView rows={rows||[]} color={client.color} clientName={client.name}/>
      </div>
    </div>
  );
}

/* ════════════════════════════════════════════════════════
   LOGIN SCREEN
════════════════════════════════════════════════════════ */
function LoginScreen({onAdminLogin,onClientLogin}){
  const [pw,setPw]=useState("");
  const [err,setErr]=useState("");
  const [shake,setShake]=useState(false);
  const [loading,setLoading]=useState(false);

  const attempt=async()=>{
    setErr("");
    if(pw===ADMIN_PASSWORD){ onAdminLogin(); return; }
    setLoading(true);
    const clients=await loadClients();
    const match=clients.find(c=>c.password===pw);
    setLoading(false);
    if(match){ onClientLogin(match); }
    else{ setErr("Senha incorreta."); setShake(true); setTimeout(()=>setShake(false),500); setPw(""); }
  };

  return(
    <div style={{minHeight:"100vh",background:T.bg,display:"flex",alignItems:"center",justifyContent:"center",padding:24,fontFamily:"'Plus Jakarta Sans','Helvetica Neue',sans-serif"}}>
      <style>{GLOBAL_CSS}</style>
      <div style={{position:"fixed",inset:0,background:"radial-gradient(ellipse at 50% -10%,rgba(77,159,255,0.13),transparent 65%)",pointerEvents:"none"}}/>
      <div style={{position:"fixed",inset:0,backgroundImage:`radial-gradient(${T.border} 1px,transparent 1px)`,backgroundSize:"32px 32px",opacity:.35,pointerEvents:"none"}}/>

      <div style={{width:"100%",maxWidth:400,position:"relative",zIndex:1,animation:"fadeUp .5s ease forwards"}}>
        {/* Logo */}
        <div style={{textAlign:"center",marginBottom:32}}>
          <div style={{width:58,height:58,borderRadius:18,background:"linear-gradient(135deg,#1877F2,#4D9FFF)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:26,fontWeight:900,color:"#fff",margin:"0 auto 16px",boxShadow:"0 0 28px rgba(77,159,255,0.35)"}}>f</div>
          <div style={{fontSize:22,fontWeight:800,color:T.text,letterSpacing:"-.03em"}}>Performance Dashboard</div>
          <div style={{fontSize:13,color:T.textMid,marginTop:5}}>Gestão de Mídia Paga</div>
        </div>

        <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:20,padding:28,animation:shake?"shake .4s ease":undefined}}>
          <div style={{fontSize:11,fontWeight:700,color:T.textMid,letterSpacing:".08em",textTransform:"uppercase",marginBottom:8}}>Senha de acesso</div>
          <input type="password" value={pw} onChange={e=>{setPw(e.target.value);setErr("");}}
            onKeyDown={e=>e.key==="Enter"&&attempt()}
            placeholder="Digite sua senha" autoFocus
            style={{width:"100%",padding:"12px 14px",borderRadius:10,background:T.surface,border:`1px solid ${err?T.red:T.border}`,color:T.text,fontSize:15,fontFamily:"JetBrains Mono",marginBottom:err?8:16}}/>
          {err&&<div style={{fontSize:12,color:T.red,padding:"8px 12px",background:T.redLo,borderRadius:7,border:`1px solid ${T.red}30`,marginBottom:14}}>⚠ {err}</div>}
          <Btn onClick={attempt} variant="primary" size="lg" disabled={loading} style={{width:"100%"}}>
            {loading?"Verificando...":"Acessar →"}
          </Btn>
        </div>

        <div style={{marginTop:18,background:T.surface,border:`1px solid ${T.border}`,borderRadius:12,padding:"12px 16px",fontSize:12,color:T.textMid,lineHeight:1.8}}>
          <div style={{marginBottom:4,color:T.textDim,fontWeight:700,fontSize:10,letterSpacing:".08em",textTransform:"uppercase"}}>Como funciona</div>
          <div>⚡ <strong style={{color:T.text}}>Gestor:</strong> usa a senha admin para gerenciar clientes e subir planilhas</div>
          <div>👤 <strong style={{color:T.text}}>Cliente:</strong> usa a senha exclusiva para ver seus dados</div>
        </div>

        <div style={{textAlign:"center",marginTop:16,fontSize:10,color:T.textDim}}>Acesso restrito · Dados confidenciais</div>
      </div>
    </div>
  );
}

/* ════════════════════════════════════════════════════════
   ROOT APP
════════════════════════════════════════════════════════ */
export default function App(){
  const [session,setSession]=useState(null); // null | {role:"admin"} | {role:"client",client}

  if(!session) return <LoginScreen onAdminLogin={()=>setSession({role:"admin"})} onClientLogin={c=>setSession({role:"client",client:c})}/>;
  if(session.role==="admin") return <AdminPanel onLogout={()=>setSession(null)}/>;
  return <ClientView client={session.client} onLogout={()=>setSession(null)}/>;
}
