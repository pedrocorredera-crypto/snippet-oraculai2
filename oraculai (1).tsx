import { useState, useRef } from "react";
import * as XLSX from "xlsx";

const C = {
  bg:"#F8F9FB", card:"#FFF", border:"#E5E7EB", sep:"#F1F3F5",
  text:"#111827", muted:"#6B7280", accent:"#6366F1", accent2:"#818CF8",
  sp:"#6366F1", od:"#F59E0B", ok:"#10B981", err:"#EF4444",
  fs:"#0EA5E9", btf:"#10B981", fssp:"#F97316",
};
const LC = ["#6366F1","#F59E0B","#10B981"];

// ── helpers ──────────────────────────────────────────────────────────────────
const toN = v => parseFloat(String(v??0).replace(/[€$£%,\s]/g,"").replace(",",".")) || 0;
const eur = v => toN(v).toLocaleString("es-ES",{minimumFractionDigits:2,maximumFractionDigits:2}) + " €";
const pct = v => toN(v).toFixed(2) + "%";
const int = v => Math.round(toN(v)).toLocaleString("es-ES");
const dec = v => toN(v).toFixed(2);
const fmtM = (lbl,val) => {
  const n=toN(val);
  if(/CTR|Conv|cvr/i.test(lbl)) return pct(n);
  if(/Gasto|^Ventas$|CPA|Asist/i.test(lbl)) return eur(n);
  if(/ROAS|Frec/i.test(lbl)) return dec(n);
  return int(n);
};

function fk(rows,...pts){
  if(!rows.length) return null;
  const ks=Object.keys(rows[0]);
  for(const p of pts){const f=ks.find(k=>new RegExp(p,"i").test(k));if(f)return f;}
  return null;
}
const sumK=(rows,k)=>k?rows.reduce((a,r)=>a+toN(r[k]),0):0;
const avgK=(rows,k)=>k&&rows.length?sumK(rows,k)/rows.length:0;

function kpis(rows,label){
  if(!rows.length) return null;
  const kI=fk(rows,"impresion","impression"), kC=fk(rows,"^clic","^click");
  const kRev=fk(rows,"venta","revenue","sales"), kSp=fk(rows,"gasto","spend","cost","budget");
  const kU=fk(rows,"unidades$","unidad(?!.*asist)"), kCTR=fk(rows,"ctr"), kCPC=fk(rows,"cpc");
  const kROAS=fk(rows,"roas"), kCVR=fk(rows,"conv.rate","cvr","conversion");
  const kVis=fk(rows,"visitante","unique.visit"), kFrq=fk(rows,"frecuen","frequency"), kCPA=fk(rows,"cpa");
  const im=sumK(rows,kI), cl=sumK(rows,kC), rv=sumK(rows,kRev), sp=sumK(rows,kSp), un=sumK(rows,kU);
  return {
    label, impressions:im, clicks:cl, revenue:rv, spend:sp, units:un,
    ctr: kCTR?avgK(rows,kCTR):im>0?(cl/im)*100:0,
    cpc: kCPC?avgK(rows,kCPC):cl>0?sp/cl:0,
    roas:kROAS?avgK(rows,kROAS):sp>0?rv/sp:0,
    cvr: kCVR?avgK(rows,kCVR):cl>0&&un>0?(un/cl)*100:0,
    visitors:sumK(rows,kVis), freq:avgK(rows,kFrq),
    cpa: kCPA?avgK(rows,kCPA):un>0&&sp>0?sp/un:0,
  };
}

function merge(a,b){
  if(!a&&!b) return null; if(!a) return {...b}; if(!b) return {...a};
  const cl=a.clicks+b.clicks, im=a.impressions+b.impressions;
  const rv=a.revenue+b.revenue, sp=a.spend+b.spend, un=(a.units||0)+(b.units||0);
  return {label:"Total",impressions:im,clicks:cl,revenue:rv,spend:sp,units:un,
    ctr:im>0?(cl/im)*100:0, cpc:cl>0?sp/cl:0, roas:sp>0?rv/sp:0,
    cvr:cl>0&&un>0?(un/cl)*100:0};
}

// ── date parsing ──────────────────────────────────────────────────────────────
function pDate(v){
  if(!v) return null;
  if(typeof v==="number"){try{const d=XLSX.SSF.parse_date_code(v);if(d)return new Date(d.y,d.m-1,d.d);}catch{}}
  const s=String(v).trim(), m=s.match(/(\d{1,4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,4})/);
  if(m){const[,a,b,c]=m;if(+a>31)return new Date(+a,+b-1,+c);return new Date(+c<100?2000+ +c:+c,+b-1,+a);}
  const d=new Date(s);return isNaN(d)?null:d;
}
const dFmt=d=>d.toLocaleDateString("es-ES",{day:"2-digit",month:"2-digit"});

function timeSeries(spR,odR){
  function build(rows){
    const kD=fk(rows,"fecha","date","day","dia");
    if(!kD) return [];
    const kRev=fk(rows,"venta","revenue","sales"), kI=fk(rows,"impresion","impression");
    const kC=fk(rows,"^clic","^click"), kCTR=fk(rows,"ctr"), kCPC=fk(rows,"cpc");
    const kROAS=fk(rows,"roas"), kCVR=fk(rows,"conv.rate","cvr","conversion");
    const mp={};
    rows.forEach(r=>{
      const d=pDate(r[kD]); if(!d) return;
      const key=d.toISOString().slice(0,10);
      if(!mp[key]) mp[key]={date:d,v:0,i:0,c:0,cs:0,cn:0,ps:0,pn:0,rs:0,rn:0,xs:0,xn:0};
      const m=mp[key];
      if(kRev) m.v+=toN(r[kRev]); if(kI) m.i+=toN(r[kI]); if(kC) m.c+=toN(r[kC]);
      if(kCTR){m.cs+=toN(r[kCTR]);m.cn++;} if(kCPC){m.ps+=toN(r[kCPC]);m.pn++;}
      if(kROAS){m.rs+=toN(r[kROAS]);m.rn++;} if(kCVR){m.xs+=toN(r[kCVR]);m.xn++;}
    });
    return Object.values(mp).sort((a,b)=>a.date-b.date).map(m=>({
      ds:dFmt(m.date), ventas:m.v, impresiones:m.i, clics:m.c,
      ctr:m.cn?m.cs/m.cn:m.i?m.c/m.i*100:0,
      cpc:m.pn?m.ps/m.pn:0, roas:m.rn?m.rs/m.rn:0, cvr:m.xn?m.xs/m.xn:0,
    }));
  }
  return {sp:build(spR), od:build(odR)};
}

// ── table build (agg by line item) ────────────────────────────────────────────
const MCOLS=[
  {l:"Impresiones",p:["impresion","impression"]},{l:"Clics",p:["^clic","^click"]},
  {l:"CTR",p:["ctr"]},{l:"Visitantes",p:["visitante","unique.visit"]},
  {l:"Frecuencia",p:["frecuen","frequency"]},{l:"Gasto",p:["gasto","spend","cost","budget"]},
  {l:"Unid.Asist",p:["unidades.asist","assisted.unit"]},{l:"Ventas Asist",p:["ventas.asist","assisted.sale"]},
  {l:"Unidades",p:["unidades$","unidad(?!.*asist)"]},{l:"Ventas",p:["venta","revenue","sales"]},
  {l:"ROAS",p:["roas"]},{l:"CPA",p:["cpa"]},{l:"Conv.Rate",p:["conv.rate","cvr","conversion"]},
];
const isAvg=l=>/CTR|Conv|ROAS|Frec/i.test(l);

function buildTbl(rows){
  if(!rows.length) return {id:[],mc:[],data:[]};
  const kItem=fk(rows,"line.item","lineitem","linea","item","nombre","name");
  const mc=MCOLS.map(c=>({l:c.l,k:fk(rows,...c.p)})).filter(c=>c.k);
  const id=kItem?[{l:"Line Item",k:kItem}]:[];
  const agg={};
  rows.forEach(r=>{
    const key=kItem?String(r[kItem]||"Sin nombre"):"Total";
    if(!agg[key]){agg[key]={_k:key};mc.forEach(c=>{agg[key][c.l+"s"]=0;agg[key][c.l+"n"]=0;});}
    mc.forEach(c=>{agg[key][c.l+"s"]+=toN(r[c.k]);agg[key][c.l+"n"]++;});
  });
  const data=Object.values(agg).map(a=>{
    const o={};
    if(kItem) o["Line Item"]=a._k;
    mc.forEach(c=>{const raw=isAvg(c.l)&&a[c.l+"n"]?a[c.l+"s"]/a[c.l+"n"]:a[c.l+"s"];o[c.l]=fmtM(c.l,raw);if(c.l==="Ventas")o._v=a[c.l+"s"];});
    return o;
  });
  return {id, mc, data};
}

// ── conclusion ────────────────────────────────────────────────────────────────
function conclude(ksp,kod){
  const c=merge(ksp,kod); if(!c) return "";
  const {roas,ctr,cvr,cpc}=c;
  let sc=0;
  if(roas>=6)sc+=2;else if(roas>=3)sc+=1;
  if(ctr>=0.4)sc+=2;else if(ctr>=0.2)sc+=1;
  if(cvr>=5)sc+=2;else if(cvr>=2)sc+=1;
  if(cpc<=0.5)sc+=1;
  const ev=sc>=6?"Buena":sc>=3?"Estándar":"Mejorable";
  const str=[],imp=[];
  if(roas>=5) str.push("un **ROAS de "+dec(roas)+"x** que refleja alta eficiencia de la inversión");
  else if(roas>=3) str.push("un **ROAS de "+dec(roas)+"x** que confirma el retorno positivo");
  else imp.push("el **ROAS ("+dec(roas)+"x)** muestra margen de crecimiento en la eficiencia");
  if(ctr>=0.35) str.push("un **CTR del "+pct(ctr)+"** que demuestra alta relevancia del mensaje");
  else if(ctr<0.15) imp.push("el **CTR ("+pct(ctr)+")** indica recorrido de mejora en el impacto del formato");
  if(cvr>=4) str.push("una **Conv. Rate del "+pct(cvr)+"** que evidencia una experiencia de compra eficiente");
  else if(cvr<1.5) imp.push("la **Conv. Rate ("+pct(cvr)+")** refleja oportunidad de crecimiento en el cierre de ventas");
  const spPart=ksp&&kod?" **Sponsored Product** ha generado "+eur(ksp.revenue)+" en ventas (ROAS "+dec(ksp.roas)+"x), y **Onsite Display** ha reforzado la visibilidad de marca en momentos clave del journey de compra.":"";
  const sT=str.length?"La campaña destaca por "+str.join(" y ")+".":"";
  const iT=imp.length?"Al mismo tiempo, "+imp.join(" y ")+", lo que abre la puerta a seguir escalando con mayor inversión en Retail Media.":"";
  const cl=roas>=5?"Los resultados demuestran el valor de mantener una estrategia activa en Retail Media como palanca de crecimiento sostenible.":roas>=3?"La activación en Retail Media está generando un impacto real y medible en ventas, con una base sólida para seguir construyendo.":"La presencia en Retail Media genera aprendizajes valiosos que, con continuidad, se traducirán en mayor eficiencia y retorno.";
  return "["+ev+"] "+sT+spPart+" "+iT+" "+cl;
}

// ── format detection ──────────────────────────────────────────────────────────
function fmtData(rows){
  const ac={SP:{r:0,ro:[],c:C.sp},FS:{r:0,ro:[],c:C.fs},BTF:{r:0,ro:[],c:C.btf},FSSP:{r:0,ro:[],c:C.fssp}};
  const kN=fk(rows,"item","nombre","name","campaign","campana","linea","line");
  const kR=fk(rows,"venta","revenue","sales"),kRO=fk(rows,"roas"),kS=fk(rows,"gasto","spend","cost");
  rows.forEach(r=>{
    const nm=kN?String(r[kN]||"").toUpperCase():"";
    const f=/FSSP/.test(nm)?"FSSP":/BTF|BUTTERFLY/.test(nm)?"BTF":/\bFS\b|FLAGSHIP/.test(nm)?"FS":"SP";
    const rv=kR?toN(r[kR]):0, ro=kRO?toN(r[kRO]):(kS&&toN(r[kS])>0?rv/toN(r[kS]):0);
    ac[f].r+=rv; if(ro>0)ac[f].ro.push(ro);
  });
  return Object.entries(ac).filter(([,v])=>v.r>0||v.ro.length>0)
    .map(([k,v])=>({label:k,revenue:v.r,color:v.c,roas:v.ro.length?v.ro.reduce((a,b)=>a+b,0)/v.ro.length:0}));
}

// ── parse xlsx ────────────────────────────────────────────────────────────────
const parseXLSX=file=>new Promise((res,rej)=>{
  const rd=new FileReader();
  rd.onload=e=>{try{const wb=XLSX.read(e.target.result,{type:"array"});res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""}));}catch{rej(new Error("Error al leer"));}};
  rd.onerror=()=>rej(new Error("Error de lectura"));
  rd.readAsArrayBuffer(file);
});

// ── export ────────────────────────────────────────────────────────────────────
function exportHTML(ksp,kod,spT,odT,conc,fname){
  const cm=merge(ksp,kod), name=fname||"OraculAI_Report";
  const date=new Date().toLocaleDateString("es-ES",{day:"2-digit",month:"long",year:"numeric"});
  const t=(tag,cls,st,body)=>"<"+tag+(cls?" class='"+cls+"'":"")+(st?" style='"+st+"'":"")+">"+(body||"")+"<\/"+tag+">";
  const cards=k=>!k?"":[[" Impresiones",int(k.impressions)],["Clics",int(k.clicks)],["CTR",pct(k.ctr)],["CPC",eur(k.cpc)],["Ventas",eur(k.revenue)],["ROAS",dec(k.roas)+"x"],["Conv. Rate",pct(k.cvr)]].map(([l,v])=>t("div","kcard","",t("div","kl","",l)+t("div","kv","",v))).join("");
  const sec=(k,lbl,col)=>!k?"":t("div","st","color:"+col,lbl)+t("div","kg","",cards(k));
  const tbl=(tb,lbl)=>{if(!tb||!tb.data.length)return"";const cols=[...tb.id,...tb.mc];const rows=tb.data.slice().sort((a,b)=>toN(b.Ventas||0)-toN(a.Ventas||0));return t("div","st","",lbl)+"<table>"+t("thead","","",t("tr","","",cols.map(c=>t("th","","",c.l)).join("")))+t("tbody","","",rows.slice(0,15).map((r,i)=>t("tr",i%2?"alt":"","",cols.map(c=>t("td","","",String(r[c.l]||"-"))).join(""))).join(""))+"<\/table>";};
  const ch=(conc||"").replace(/\*\*([^*]+)\*\*/g,"<strong>$1<\/strong>").replace(/\[Buena\]/g,"<span class='tg gr'>Buena<\/span>").replace(/\[Estándar\]/g,"<span class='tg am'>Estándar<\/span>").replace(/\[Mejorable\]/g,"<span class='tg re'>Mejorable<\/span>");
  const css="body{font-family:Arial,sans-serif;padding:28px;font-size:12px;margin:0;color:#111}h1{font-size:18px;color:#6366F1;margin:0 0 2px}.sub{color:#6B7280;font-size:11px;margin-bottom:18px}.st{font-size:10px;font-weight:700;text-transform:uppercase;color:#6B7280;margin:14px 0 7px;border-bottom:2px solid #E5E7EB;padding-bottom:4px}.kg{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px}.kcard{background:#F8F9FB;border:1px solid #E5E7EB;border-radius:6px;padding:8px 11px;min-width:84px;flex:1}.kl{font-size:9px;color:#9CA3AF;text-transform:uppercase;margin-bottom:2px}.kv{font-size:14px;font-weight:800}table{width:100%;border-collapse:collapse;font-size:10px;margin-bottom:6px}th{background:#F1F3F5;padding:5px 7px;text-align:left;color:#6B7280;font-weight:700;border-bottom:1px solid #E5E7EB}td{padding:4px 7px;border-bottom:1px solid #F1F3F5}tr.alt td{background:#F9FAFB}.cn{background:#F5F3FF;border-left:4px solid #6366F1;padding:12px 14px;margin-top:6px;font-size:12px;line-height:1.8}.tg{font-weight:800;border-radius:4px;padding:1px 5px}.tg.gr{color:#10B981;background:#D1FAE5}.tg.am{color:#D97706;background:#FEF3C7}.tg.re{color:#EF4444;background:#FEE2E2}.ft{margin-top:20px;color:#9CA3AF;font-size:9px;text-align:center;border-top:1px solid #E5E7EB;padding-top:8px}@media print{@page{margin:12mm}body{padding:0}}";
  const gl=cm?t("div","st","","KPIs Globales")+t("div","kg","",cards(cm)):"";
  const body="<h1>OraculAI - Campaign Report<\/h1>"+t("div","sub","","Generado el "+date+" — "+name)+gl+sec(ksp,"Sponsored Product","#6366F1")+sec(kod,"Onsite Display","#F59E0B")+tbl(spT,"Datos — Sponsored Product")+tbl(odT,"Datos — Onsite Display")+t("div","st","","Conclusión Estratégica")+t("div","cn","",ch)+t("div","ft","","OraculAI — "+name);
  const html="<!DOCTYPE html><html><head><meta charset='utf-8'><title>"+name+"<\/title><style>"+css+"<\/style><\/head><body>"+body+"<\/body><\/html>";
  try{
    const b64=btoa(unescape(encodeURIComponent(html)));
    const a=document.createElement("a");
    a.href="data:text/html;base64,"+b64;
    a.download=name+".html";
    a.style.display="none";
    document.body.appendChild(a);
    a.click();
    setTimeout(()=>document.body.removeChild(a),1000);
  }catch(e){const w=window.open("","_blank");if(w){w.document.write(html);w.document.close();}}
}

// ── UI components ─────────────────────────────────────────────────────────────
function SLabel({t}){return <div style={{fontSize:10,fontWeight:700,color:C.muted,textTransform:"uppercase",letterSpacing:"0.06em",marginBottom:10,borderBottom:"1px solid "+C.border,paddingBottom:6}}>{t}</div>;}

function KCard({icon,label,value}){
  return <div style={{background:C.card,border:"1px solid "+C.border,borderRadius:12,padding:"12px 14px",flex:"1 1 100px",minWidth:0,boxShadow:"0 1px 4px rgba(0,0,0,0.04)"}}>
    <div style={{fontSize:15,marginBottom:3}}>{icon}</div>
    <div style={{fontSize:9,color:C.muted,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:2}}>{label}</div>
    <div style={{fontSize:16,fontWeight:800,color:C.text}}>{value}</div>
  </div>;
}

function UpZone({label,color,file,onFile,onClear}){
  const [drag,setDrag]=useState(false);const ref=useRef();
  const h=f=>f?.name.endsWith(".xlsx")?onFile(f):alert("Solo .xlsx");
  return <div style={{flex:1,minWidth:200}}>
    <div style={{fontSize:11,fontWeight:700,color:C.muted,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>{label}</div>
    <div style={{border:"2px dashed "+(drag?color:file?C.ok:C.border),borderRadius:12,padding:"18px 14px",textAlign:"center",background:drag?color+"11":file?"#F0FDF4":C.bg,cursor:"pointer"}}
      onDragOver={e=>{e.preventDefault();setDrag(true);}} onDragLeave={()=>setDrag(false)}
      onDrop={e=>{e.preventDefault();setDrag(false);h(e.dataTransfer.files[0]);}}
      onClick={()=>!file&&ref.current.click()}>
      <input ref={ref} type="file" accept=".xlsx" style={{display:"none"}} onChange={e=>h(e.target.files[0])}/>
      {file
        ? <><div style={{fontSize:12,fontWeight:700,color:C.ok,marginBottom:6}}>✅ {file.name}</div><button onClick={e=>{e.stopPropagation();onClear();}} style={{background:"none",border:"1px solid "+C.err,color:C.err,borderRadius:6,padding:"3px 12px",cursor:"pointer",fontSize:11}}>Quitar</button></>
        : <><div style={{fontSize:24,marginBottom:5}}>{label.includes("Sponsored")?"📦":"🖥️"}</div><div style={{fontSize:12,color:C.muted}}>Arrastra o haz clic</div><div style={{fontSize:10,color:color+"BB",marginTop:3}}>Solo .xlsx</div></>
      }
    </div>
  </div>;
}

function Concl({text}){
  if(!text) return <div style={{color:C.muted,fontSize:12}}>Generando conclusión...</div>;
  const parts=text.split(/(\*\*[^*]+\*\*|\[Buena\]|\[Estándar\]|\[Mejorable\])/g);
  return <div style={{fontSize:13,lineHeight:1.85,color:C.text,background:"#F5F3FF",borderLeft:"4px solid "+C.accent,padding:"13px 16px",borderRadius:"0 8px 8px 0"}}>
    {parts.map((p,i)=>{
      if(/^\*\*(.+)\*\*$/.test(p)) return <strong key={i}>{p.replace(/\*\*/g,"")}</strong>;
      if(p==="[Buena]")   return <span key={i} style={{fontWeight:800,color:C.ok,background:"#D1FAE5",borderRadius:5,padding:"1px 7px"}}>Buena</span>;
      if(p==="[Estándar]")return <span key={i} style={{fontWeight:800,color:"#D97706",background:"#FEF3C7",borderRadius:5,padding:"1px 7px"}}>Estándar</span>;
      if(p==="[Mejorable]")return <span key={i} style={{fontWeight:800,color:C.err,background:"#FEE2E2",borderRadius:5,padding:"1px 7px"}}>Mejorable</span>;
      return <span key={i}>{p}</span>;
    })}
  </div>;
}

function BarChart({data,title}){
  if(!data?.length) return null;
  const max=Math.max(...data.map(d=>d.v),1);
  const W=380,H=180,pL=8,pR=8,pB=32,pT=14,iW=W-pL-pR,iH=H-pT-pB,bw=Math.min(46,iW/data.length-10);
  return <div>
    <div style={{fontSize:12,fontWeight:700,color:C.text,marginBottom:8}}>{title}</div>
    <svg viewBox={"0 0 "+W+" "+H} style={{width:"100%"}}>
      {data.map((d,i)=>{const bh=(d.v/max)*iH,x=pL+(i+0.5)*(iW/data.length)-bw/2,y=pT+iH-bh;return <g key={i}>
        <rect x={x} y={y} width={bw} height={bh} rx={4} fill={d.c} opacity={0.88}/>
        <text x={x+bw/2} y={y-3} textAnchor="middle" fontSize="8" fill={C.muted} fontWeight="600">{d.v2}</text>
        <text x={x+bw/2} y={H-pB+12} textAnchor="middle" fontSize="8" fill={C.muted}>{d.l}</text>
      </g>;})}
      <line x1={pL} y1={pT+iH} x2={W-pR} y2={pT+iH} stroke={C.border} strokeWidth="1"/>
    </svg>
  </div>;
}

function PieChart({data,title}){
  if(!data?.length||data.every(d=>d.v===0)) return null;
  const tot=data.reduce((a,d)=>a+d.v,0)||1;let cum=0;
  const cx=70,cy=70,r=54;
  const sl=data.map(d=>{const p=d.v/tot,s=cum*2*Math.PI-Math.PI/2;cum+=p;const e=cum*2*Math.PI-Math.PI/2;
    const x1=cx+r*Math.cos(s),y1=cy+r*Math.sin(s),x2=cx+r*Math.cos(e),y2=cy+r*Math.sin(e);
    const path=p>0.999?"M"+(cx-r)+","+cy+" A"+r+","+r+" 0 1,1 "+(cx+r)+","+cy+" A"+r+","+r+" 0 1,1 "+(cx-r)+","+cy+" Z":"M"+cx+","+cy+" L"+x1+","+y1+" A"+r+","+r+" 0 "+(p>0.5?1:0)+",1 "+x2+","+y2+" Z";
    return{...d,path,p};});
  return <div>
    <div style={{fontSize:12,fontWeight:700,color:C.text,marginBottom:8}}>{title}</div>
    <div style={{display:"flex",alignItems:"center",gap:12}}>
      <svg viewBox="0 0 140 140" style={{width:110,flexShrink:0}}>
        {sl.map((s,i)=><path key={i} d={s.path} fill={s.c} opacity={0.9}/>)}
        <circle cx={cx} cy={cy} r={21} fill="white"/>
      </svg>
      <div style={{display:"flex",flexDirection:"column",gap:5}}>
        {sl.map((s,i)=><div key={i} style={{display:"flex",alignItems:"center",gap:5}}>
          <div style={{width:9,height:9,borderRadius:2,background:s.c,flexShrink:0}}/>
          <span style={{fontSize:11,color:C.muted}}>{s.l}</span>
          <span style={{fontSize:11,fontWeight:700,color:C.text,marginLeft:2}}>{(s.p*100).toFixed(1)}%</span>
        </div>)}
      </div>
    </div>
  </div>;
}

const MOPTS=[{k:"ventas",l:"Ventas"},{k:"impresiones",l:"Impresiones"},{k:"clics",l:"Clics"},{k:"ctr",l:"CTR"},{k:"cpc",l:"CPC"},{k:"roas",l:"ROAS"},{k:"cvr",l:"Conv. Rate"}];

function EvoPanel({ts}){
  const [sm,setSm]=useState(["ventas"]);
  const [ss,setSs]=useState(["sp","od"]);
  const [mo,setMo]=useState(false);
  const [so,setSo]=useState(false);
  const togM=k=>{setSm(p=>p.includes(k)?p.length>1?p.filter(x=>x!==k):p:p.length>=3?p:[...p,k]);};
  const togS=k=>{setSs(p=>p.includes(k)?p.length>1?p.filter(x=>x!==k):p:[...p,k]);};
  const hasSP=ts.sp.length>0, hasOD=ts.od.length>0;

  const allDates=[...new Set([...(ss.includes("sp")?ts.sp.map(d=>d.ds):[]),...(ss.includes("od")?ts.od.map(d=>d.ds):[]),])];
  if(!allDates.length) return <div style={{color:C.muted,fontSize:12,padding:"12px 0"}}>No se detectaron fechas en los archivos cargados.</div>;

  const spM=Object.fromEntries(ts.sp.map(d=>[d.ds,d])),odM=Object.fromEntries(ts.od.map(d=>[d.ds,d]));
  const series=[];
  sm.forEach((mk,mi)=>{
    if(ss.includes("sp")&&hasSP) series.push({l:"SP · "+MOPTS.find(m=>m.k===mk).l,c:LC[mi],dash:false,pts:allDates.map(d=>spM[d]?spM[d][mk]:null)});
    if(ss.includes("od")&&hasOD) series.push({l:"OD · "+MOPTS.find(m=>m.k===mk).l,c:LC[mi],dash:true,pts:allDates.map(d=>odM[d]?odM[d][mk]:null)});
  });

  const W=540,H=205,pL=48,pR=12,pT=12,pB=42,iW=W-pL-pR,iH=H-pT-pB;
  const all=series.flatMap(s=>s.pts.filter(v=>v!=null));
  const mn=Math.min(...all,0),mx=Math.max(...all,1),rng=mx-mn||1;
  const px=i=>pL+i*(iW/Math.max(allDates.length-1,1));
  const py=v=>pT+iH-((v-mn)/rng)*iH;
  const step=Math.max(1,Math.floor(allDates.length/7));

  const DD=({label,open,setOpen,children})=>(
    <div style={{position:"relative"}}>
      <button onClick={()=>setOpen(p=>!p)} style={{background:C.card,border:"1px solid "+C.border,borderRadius:8,padding:"5px 11px",fontSize:11,fontWeight:600,color:C.text,cursor:"pointer",display:"flex",alignItems:"center",gap:5}}>
        {label} <span style={{fontSize:8,opacity:0.5}}>{open?"▲":"▼"}</span>
      </button>
      {open && <div style={{position:"absolute",right:0,top:"110%",background:C.card,border:"1px solid "+C.border,borderRadius:10,padding:"4px 0",zIndex:99,minWidth:160,boxShadow:"0 4px 16px rgba(0,0,0,0.1)"}}>{children}</div>}
    </div>
  );

  return <div>
    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:10,flexWrap:"wrap"}}>
      <div style={{fontSize:10,fontWeight:700,color:C.muted,textTransform:"uppercase",letterSpacing:"0.06em",flex:1}}>Evolución Temporal</div>
      <DD label={"Métricas ("+sm.length+")"} open={mo} setOpen={setMo}>
        {MOPTS.map((m,mi)=>{const sel=sm.includes(m.k),dis=!sel&&sm.length>=3;return(
          <div key={m.k} onClick={()=>!dis&&togM(m.k)} style={{padding:"6px 12px",fontSize:12,cursor:dis?"not-allowed":"pointer",color:dis?C.muted:C.text,display:"flex",alignItems:"center",gap:7,background:sel?C.sep:"transparent"}}>
            <div style={{width:11,height:11,borderRadius:2,border:"2px solid "+(sel?C.accent:C.border),background:sel?C.accent:"transparent",flexShrink:0,display:"flex",alignItems:"center",justifyContent:"center"}}>{sel&&<span style={{color:"#fff",fontSize:8}}>✓</span>}</div>
            {m.l}{sel&&<span style={{marginLeft:"auto",width:8,height:8,borderRadius:2,background:LC[sm.indexOf(m.k)]}}/>}
          </div>
        );})}
      </DD>
      <DD label="Fuente" open={so} setOpen={setSo}>
        {[{k:"sp",l:"Sponsored Product",c:C.sp,h:hasSP},{k:"od",l:"Onsite Display",c:C.od,h:hasOD}].map(s=>{const sel=ss.includes(s.k);return(
          <div key={s.k} onClick={()=>s.h&&togS(s.k)} style={{padding:"6px 12px",fontSize:12,cursor:s.h?"pointer":"not-allowed",color:s.h?C.text:C.muted,display:"flex",alignItems:"center",gap:7,background:sel?C.sep:"transparent"}}>
            <div style={{width:11,height:11,borderRadius:2,border:"2px solid "+(sel?s.c:C.border),background:sel?s.c:"transparent",flexShrink:0,display:"flex",alignItems:"center",justifyContent:"center"}}>{sel&&<span style={{color:"#fff",fontSize:8}}>✓</span>}</div>
            <div style={{width:7,height:7,borderRadius:2,background:s.c}}/>{s.l}
            {!s.h&&<span style={{fontSize:10,color:C.muted,marginLeft:"auto"}}>sin datos</span>}
          </div>
        );})}
      </DD>
    </div>
    <svg viewBox={"0 0 "+W+" "+H} style={{width:"100%",minWidth:280}}>
      {[0,1,2,3,4].map(i=>{const v=mn+(rng/4)*i,y=py(v);return <g key={i}><line x1={pL} y1={y} x2={W-pR} y2={y} stroke={C.border} strokeWidth="0.5" strokeDasharray="3,3"/><text x={pL-4} y={y+3} textAnchor="end" fontSize="8" fill={C.muted}>{int(v)}</text></g>;})}
      {allDates.map((d,i)=>i%step===0||i===allDates.length-1?<text key={i} x={px(i)} y={H-pB+13} textAnchor="middle" fontSize="8" fill={C.muted}>{d}</text>:null)}
      {series.map((s,si)=>{let sg=[];const sgs=[];s.pts.forEach((v,i)=>{if(v!=null){sg.push(px(i)+","+py(v));}else{if(sg.length>1)sgs.push(sg);sg=[];}});if(sg.length>1)sgs.push(sg);return sgs.map((g,gi)=><polyline key={si+"-"+gi} points={g.join(" ")} fill="none" stroke={s.c} strokeWidth={s.dash?1.5:2} strokeDasharray={s.dash?"5,3":undefined} opacity={0.9}/>);})}
      {series.map((s,si)=>s.pts.map((v,i)=>v!=null?<circle key={si+"-"+i} cx={px(i)} cy={py(v)} r={2.2} fill={s.c}/>:null))}
      <line x1={pL} y1={pT+iH} x2={W-pR} y2={pT+iH} stroke={C.border} strokeWidth="1"/>
      <line x1={pL} y1={pT} x2={pL} y2={pT+iH} stroke={C.border} strokeWidth="1"/>
    </svg>
    <div style={{display:"flex",flexWrap:"wrap",gap:10,marginTop:6}}>
      {series.map((s,i)=><div key={i} style={{display:"flex",alignItems:"center",gap:5}}><svg width="20" height="8"><line x1="0" y1="4" x2="20" y2="4" stroke={s.c} strokeWidth="2" strokeDasharray={s.dash?"4,2":undefined}/></svg><span style={{fontSize:11,color:C.muted}}>{s.l}</span></div>)}
    </div>
  </div>;
}

function DataTbl({id,mc,data,label,color}){
  const [sc,setSc]=useState("Ventas");const [asc,setAsc]=useState(false);
  if(!data?.length) return null;
  const allC=[...id,...mc];
  const sorted=[...data].sort((a,b)=>{const av=toN(a[sc]),bv=toN(b[sc]);if(!isNaN(av)&&!isNaN(bv)&&(av||bv))return asc?av-bv:bv-av;return asc?String(a[sc]||"").localeCompare(String(b[sc]||"")):String(b[sc]||"").localeCompare(String(a[sc]||""));});
  const tog=col=>{if(sc===col)setAsc(p=>!p);else{setSc(col);setAsc(false);}};
  return <div>
    <div style={{fontSize:11,fontWeight:700,color,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:8}}>{label}</div>
    <div style={{overflowX:"auto",borderRadius:10,border:"1px solid "+C.border}}>
      <table style={{borderCollapse:"collapse",width:"100%",fontSize:11}}>
        <thead><tr style={{background:C.sep}}>
          {allC.map(c=><th key={c.l} onClick={()=>tog(c.l)} style={{padding:"8px 11px",textAlign:"left",color:sc===c.l?C.accent:C.muted,fontWeight:700,whiteSpace:"nowrap",borderBottom:"1px solid "+C.border,cursor:"pointer",userSelect:"none"}}>{c.l}<span style={{opacity:0.4,fontSize:8}}>{sc===c.l?(asc?" ▲":" ▼"):" ↕"}</span></th>)}
        </tr></thead>
        <tbody>{sorted.slice(0,15).map((r,i)=><tr key={i} style={{background:i%2===0?C.card:C.bg}}>{allC.map(c=><td key={c.l} style={{padding:"7px 11px",color:C.text,whiteSpace:"nowrap",borderBottom:"1px solid "+C.sep,maxWidth:220,overflow:"hidden",textOverflow:"ellipsis"}}>{String(r[c.l]??"—")}</td>)}</tr>)}</tbody>
      </table>
    </div>
  </div>;
}

// ── APP ───────────────────────────────────────────────────────────────────────
export default function App(){
  const [spF,setSpF]=useState(null);const [odF,setOdF]=useState(null);
  const [fname,setFname]=useState("");
  const [ksp,setKsp]=useState(null);const [kod,setKod]=useState(null);
  const [spT,setSpT]=useState(null);const [odT,setOdT]=useState(null);
  const [fmA,setFmA]=useState([]);const [ts,setTs]=useState(null);
  const [conc,setConc]=useState("");const [loading,setLoading]=useState(false);
  const [status,setStatus]=useState(null);const [done,setDone]=useState(false);
  const reset=()=>{setDone(false);setConc("");setStatus(null);setTs(null);};

  const run=async()=>{
    if(!spF&&!odF)return;
    setLoading(true);setStatus(null);setConc("");setDone(false);setTs(null);
    try{
      const sp=spF?await parseXLSX(spF):[];const od=odF?await parseXLSX(odF):[];
      const ks=sp.length?kpis(sp,"Sponsored Product"):null;const ko=od.length?kpis(od,"Onsite Display"):null;
      setKsp(ks);setKod(ko);
      const st=buildTbl(sp),ot=buildTbl(od);setSpT(st);setOdT(ot);
      const fs=fmtData(sp),fo=fmtData(od);
      setFmA([...fs,...fo].reduce((acc,f)=>{const ex=acc.find(a=>a.label===f.label);if(ex){ex.revenue+=f.revenue;ex.roas=(ex.roas+f.roas)/2;}else acc.push({...f});return acc;},[],));
      setTs(timeSeries(sp,od));
      setDone(true);setStatus({ok:true,msg:"Datos procesados correctamente."});setConc(conclude(ks,ko));
    }catch(e){setStatus({ok:false,msg:e.message});}
    setLoading(false);
  };

  const cm=merge(ksp,kod);
  const cs={background:C.card,border:"1px solid "+C.border,borderRadius:14,padding:"16px 18px",marginBottom:14,boxShadow:"0 1px 4px rgba(0,0,0,0.04)"};
  const rB=[ksp&&{l:"SP Ventas",v2:eur(ksp.revenue),v:ksp.revenue,c:C.sp},kod&&{l:"OD Ventas",v2:eur(kod.revenue),v:kod.revenue,c:C.od},ksp&&{l:"SP Gasto",v2:eur(ksp.spend),v:ksp.spend,c:C.sp+"55"},kod&&{l:"OD Gasto",v2:eur(kod.spend),v:kod.spend,c:C.od+"55"}].filter(Boolean);
  const roB=[ksp&&{l:"SP",v2:dec(ksp.roas)+"x",v:ksp.roas,c:C.sp},kod&&{l:"OD",v2:dec(kod.roas)+"x",v:kod.roas,c:C.od}].filter(Boolean);
  const rP=[ksp&&{l:"Sponsored Product",v:ksp.revenue,c:C.sp},kod&&{l:"Onsite Display",v:kod.revenue,c:C.od}].filter(Boolean);
  const fRP=fmA.filter(f=>f.revenue>0).map(f=>({l:f.label,v:f.revenue,c:f.color}));
  const fROASP=fmA.filter(f=>f.roas>0).map(f=>({l:f.label,v:f.roas,c:f.color}));

  return <div style={{background:C.bg,minHeight:"100vh",fontFamily:"'Inter','Segoe UI',sans-serif",color:C.text}}>
    <div style={{background:C.card,borderBottom:"1px solid "+C.border,padding:"15px 30px",display:"flex",alignItems:"center",gap:12}}>
      <div style={{width:35,height:35,borderRadius:9,background:"linear-gradient(135deg,"+C.accent+","+C.accent2+")",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>🔮</div>
      <div><div style={{fontSize:18,fontWeight:800}}>Oracul<span style={{color:C.accent}}>AI</span></div><div style={{fontSize:10,color:C.muted}}>Advertising Performance Dashboard</div></div>
    </div>
    <div style={{maxWidth:980,margin:"0 auto",padding:"22px 18px 60px"}}>
      <div style={{...cs}}>
        <SLabel t="📂 Cargar archivos"/>
        <div style={{display:"flex",gap:14,flexWrap:"wrap",marginBottom:14}}>
          <UpZone label="Sponsored Product" color={C.sp} file={spF} onFile={f=>{setSpF(f);reset();}} onClear={()=>{setSpF(null);setKsp(null);setSpT(null);reset();}}/>
          <UpZone label="Onsite Display" color={C.od} file={odF} onFile={f=>{setOdF(f);reset();}} onClear={()=>{setOdF(null);setKod(null);setOdT(null);reset();}}/>
        </div>
        <div style={{marginBottom:14}}>
          <div style={{fontSize:10,fontWeight:700,color:C.muted,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>Nombre del archivo exportado (opcional)</div>
          <div style={{display:"flex",alignItems:"center",maxWidth:360}}>
            <input value={fname} onChange={e=>setFname(e.target.value)} placeholder="OraculAI_Report" style={{flex:1,background:C.bg,border:"1px solid "+C.border,borderRight:"none",borderRadius:"8px 0 0 8px",color:C.text,padding:"8px 12px",fontSize:13,outline:"none"}}/>
            <div style={{background:C.sep,border:"1px solid "+C.border,borderLeft:"none",borderRadius:"0 8px 8px 0",padding:"8px 10px",color:C.muted,fontSize:12}}>.html</div>
          </div>
        </div>
        <button onClick={run} disabled={(!spF&&!odF)||loading} style={{background:(spF||odF)?"linear-gradient(135deg,"+C.accent+","+C.accent2+")":C.sep,color:(spF||odF)?"#fff":C.muted,border:"none",borderRadius:9,padding:"10px 24px",fontWeight:700,fontSize:13,cursor:(spF||odF)?"pointer":"not-allowed"}}>
          {loading?"⏳ Procesando...":"▶ Procesar y Analizar"}
        </button>
        {status&&<div style={{marginTop:8,fontSize:11,color:status.ok?C.ok:C.err}}>{status.ok?"✅ ":"❌ "}{status.msg}</div>}
      </div>

      {done&&cm&&<>
        <div style={{...cs}}>
          <SLabel t="KPIs Globales"/>
          <div style={{display:"flex",gap:9,flexWrap:"wrap",marginBottom:14}}>
            <KCard icon="👁️" label="Impresiones" value={int(cm.impressions)}/>
            <KCard icon="🖱️" label="Clics" value={int(cm.clicks)}/>
            <KCard icon="📊" label="CTR" value={pct(cm.ctr)}/>
            <KCard icon="💰" label="CPC" value={eur(cm.cpc)}/>
            <KCard icon="📈" label="Ventas" value={eur(cm.revenue)}/>
            <KCard icon="🔁" label="ROAS" value={dec(cm.roas)+"x"}/>
            <KCard icon="🎯" label="Conv. Rate" value={pct(cm.cvr)}/>
          </div>
          <SLabel t="💬 Conclusión Estratégica"/>
          <Concl text={conc}/>
        </div>

        {ts&&(ts.sp.length>0||ts.od.length>0)&&<div style={{...cs}}><EvoPanel ts={ts}/></div>}

        {ksp&&kod&&<div style={{display:"flex",gap:12,marginBottom:14,flexWrap:"wrap"}}>
          {[{k:ksp,l:"Sponsored Product",c:C.sp},{k:kod,l:"Onsite Display",c:C.od}].map(({k,l,c})=>(
            <div key={l} style={{flex:"1 1 280px",background:C.card,border:"1px solid "+C.border,borderRadius:12,padding:"13px 15px",boxShadow:"0 1px 4px rgba(0,0,0,0.04)"}}>
              <div style={{fontSize:10,fontWeight:700,color:c,textTransform:"uppercase",marginBottom:9,display:"flex",alignItems:"center",gap:5}}><div style={{width:7,height:7,borderRadius:2,background:c}}/>{l}</div>
              <div style={{display:"flex",gap:7,flexWrap:"wrap"}}>
                {[["Ventas",eur(k.revenue)],["ROAS",dec(k.roas)+"x"],["CTR",pct(k.ctr)],["CPC",eur(k.cpc)],["Conv. Rate",pct(k.cvr)]].map(([lb,vl])=>(
                  <div key={lb} style={{flex:"1 1 70px",background:C.sep,borderRadius:7,padding:"7px 8px"}}>
                    <div style={{fontSize:9,color:C.muted,marginBottom:2}}>{lb}</div>
                    <div style={{fontSize:13,fontWeight:800,color:C.text}}>{vl}</div>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>}

        <div style={{display:"flex",gap:13,marginBottom:13,flexWrap:"wrap"}}>
          <div style={{flex:"2 1 240px",...cs,marginBottom:0}}><BarChart data={rB} title="Ventas vs Gasto — SP y OD"/></div>
          <div style={{flex:"1 1 160px",...cs,marginBottom:0}}><PieChart data={rP} title="Distribución de Ventas"/></div>
        </div>
        <div style={{display:"flex",gap:13,marginBottom:13,flexWrap:"wrap"}}>
          <div style={{flex:"1 1 140px",...cs,marginBottom:0}}><BarChart data={roB} title="ROAS — SP vs OD"/></div>
          <div style={{flex:"1 1 140px",...cs,marginBottom:0}}><PieChart data={fRP.length>=2?fRP:rP} title="Ventas por Formato"/></div>
          <div style={{flex:"1 1 140px",...cs,marginBottom:0}}><PieChart data={fROASP.length>=2?fROASP:roB.map(d=>({...d}))} title="ROAS por Formato"/></div>
        </div>

        <div style={{...cs,display:"flex",flexDirection:"column",gap:18}}>
          {spT&&spT.data.length>0&&<DataTbl {...spT} label="Sponsored Product — Datos" color={C.sp}/>}
          {odT&&odT.data.length>0&&<DataTbl {...odT} label="Onsite Display — Datos" color={C.od}/>}
        </div>

        <button onClick={()=>exportHTML(ksp,kod,spT,odT,conc,fname||"OraculAI_Report")} style={{background:"#111827",color:"#fff",border:"none",borderRadius:10,padding:"11px 24px",fontWeight:700,fontSize:13,cursor:"pointer",boxShadow:"0 3px 12px rgba(0,0,0,0.15)",display:"inline-flex",alignItems:"center",gap:8,marginTop:4}}>
          {"📥 Descargar Reporte — "+(fname||"OraculAI_Report")+".html"}
        </button>
      </>}
    </div>
  </div>;
}
