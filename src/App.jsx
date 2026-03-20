import { useState, useEffect, useMemo, useCallback } from 'react'
import { supabase } from './supabase.js'
import { parseHabilitos, parseExportaciones } from './parseExcel.js'
import {
  ComposedChart, Area, Bar, Line, XAxis, YAxis,
  CartesianGrid, Tooltip, ResponsiveContainer, ReferenceLine
} from "recharts";

const C={bg:"#06060e",card:"#0c0c1a",bdr:"#181830",accent:"#8b7bf7",green:"#22c55e",red:"#ef4444",amber:"#f59e0b",blue:"#60a5fa",cyan:"#22d3ee",text:"#c8c8d8",muted:"#5a5a72",dim:"#2a2a40",white:"#f0f0f5"};
const LBS=44, CTN=800, TARGET_TOTAL=150000;
const f2=n=>n.toFixed(2), f1=n=>n.toFixed(1), f0=n=>Math.round(n).toLocaleString();
const fK=n=>n>=10000?(n/1000).toFixed(0)+"K":n>=1000?(n/1000).toFixed(1)+"K":f0(n);
const fM=n=>"$"+(Math.abs(n)>=1e6?(n/1e6).toFixed(2)+"M":Math.abs(n)>=1e3?(n/1e3).toFixed(0)+"K":f0(n));
const fBsM=n=>"Bs "+(Math.abs(n)>=1e6?(n/1e6).toFixed(1)+"M":f0(n));
const formatWk=s=>{const d=new Date(s+"T00:00:00");const m=["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"];return`${d.getDate()} ${m[d.getMonth()]}`};
const tag=(color,text)=><span style={{display:"inline-flex",alignItems:"center",gap:3,fontSize:9,color:C.muted,marginRight:8}}><span style={{width:10,height:3,borderRadius:1,background:color,display:"inline-block"}}/>{text}</span>;

const interpBsFactory=(RAW)=>(barr)=>{
  if(!RAW||!RAW.length)return 0;
  if(barr<=RAW[0].b)return RAW[0].s*(barr/RAW[0].b);
  if(barr>=RAW[RAW.length-1].b)return RAW[RAW.length-1].s;
  for(let i=0;i<RAW.length-1;i++){if(barr>=RAW[i].b&&barr<=RAW[i+1].b){const t=(barr-RAW[i].b)/(RAW[i+1].b-RAW[i].b);return RAW[i].s+t*(RAW[i+1].s-RAW[i].s);}}
  return RAW[RAW.length-1].s;
};

/* ═══ CONTROLS ═══ */
const Stepper=({label,value,min,max,step,onChange,fmt,accent:ac,sub})=>{
  const clamp=v=>Math.min(max,Math.max(min,Math.round(v*1000)/1000));
  const bs={background:"transparent",border:`1px solid ${C.bdr}`,color:ac||C.white,borderRadius:4,width:24,height:24,cursor:"pointer",fontSize:14,fontWeight:700,display:"flex",alignItems:"center",justifyContent:"center",lineHeight:1};
  return(<div style={{marginBottom:10}}><div style={{fontSize:11,color:C.text,marginBottom:3}}>{label}</div>{sub&&<div style={{fontSize:9,color:C.muted,marginBottom:3}}>{sub}</div>}<div style={{display:"flex",alignItems:"center",gap:4}}><button style={bs} onClick={()=>onChange(clamp(value-step))}>◀</button><input type="text" value={fmt?fmt(value):value} onChange={e=>{const v=parseFloat(e.target.value.replace(/[^0-9.\-]/g,''));if(!isNaN(v))onChange(clamp(v));}} style={{background:"#08080e",border:`1px solid ${C.bdr}`,borderRadius:4,color:ac||C.white,fontWeight:700,fontSize:13,textAlign:"center",width:90,padding:"4px 6px",fontVariantNumeric:"tabular-nums",outline:"none"}}/><button style={bs} onClick={()=>onChange(clamp(value+step))}>▶</button></div></div>);
};
const MiniStep=({value,step,onChange,min=0,max=9999,color})=>{
  const clamp=v=>Math.min(max,Math.max(min,Math.round(v*1000)/1000));
  const bs={background:"transparent",border:"none",color:C.muted,cursor:"pointer",fontSize:10,padding:"0 2px",lineHeight:1};
  return(<div style={{display:"flex",alignItems:"center",gap:1}}><button style={bs} onClick={()=>onChange(clamp(value-step))}>◀</button><input type="text" value={typeof value==='number'?value.toFixed(2):value} onChange={e=>{const v=parseFloat(e.target.value);if(!isNaN(v))onChange(clamp(v));}} style={{background:"transparent",border:`1px solid ${C.bdr}`,borderRadius:3,color:color||C.white,fontWeight:600,fontSize:10,textAlign:"center",width:48,padding:"2px 3px",outline:"none"}}/><button style={bs} onClick={()=>onChange(clamp(value+step))}>▶</button></div>);
};
const PC=({title,color,items,border,sub})=><div style={{background:C.card,borderRadius:8,padding:"12px 14px",border:`1px solid ${border||C.bdr}`,flex:1,minWidth:220}}><div style={{fontSize:9,textTransform:"uppercase",letterSpacing:1.5,color,fontWeight:700,marginBottom:8}}>{title}</div><div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:5}}>{items.map(({l,v,c})=><div key={l}><div style={{fontSize:8.5,color:C.muted}}>{l}</div><div style={{fontSize:15,fontWeight:700,color:c||C.white,fontVariantNumeric:"tabular-nums"}}>{v}</div></div>)}</div>{sub&&<div style={{marginTop:8,paddingTop:6,borderTop:`1px solid ${C.bdr}`,fontSize:9.5,color:C.muted}}>{sub}</div>}</div>;

/* ═══ PURCHASE HISTORY TAB ═══ */
function PurchaseHistory({data}){
  const {weeklySummary:WEEKLY,totalBarr:TB,totalBs:TBS}=data;
  const wc=WEEKLY.map(w=>({...w,week:formatWk(w.w),weekFull:w.w,barr:w.b}));
  const stats={avgPrice:TBS/TB,priceChange:WEEKLY[WEEKLY.length-1].avg-WEEKLY[0].avg,pctChange:((WEEKLY[WEEKLY.length-1].avg-WEEKLY[0].avg)/WEEKLY[0].avg*100)};
  const peak=WEEKLY.reduce((a,b)=>b.b>a.b?b:a);
  return(
    <div style={{padding:"14px 16px",maxWidth:1280,margin:"0 auto"}}>
      <div style={{marginBottom:16}}><div style={{fontSize:9,textTransform:"uppercase",letterSpacing:2.5,color:C.accent,fontWeight:700}}>Historial de Compras · FIFO Cronológico</div><div style={{fontSize:20,fontWeight:800,color:C.white,letterSpacing:-.5,marginTop:1}}>Acopio Zafra 2026</div></div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:8,marginBottom:12}}>
        {[{l:"Total Acopiado",v:f0(TB)+" barr",c:C.green},{l:"Inversión Total",v:fBsM(TBS),c:C.amber},{l:"Costo Prom.",v:"Bs "+f0(stats.avgPrice)+"/barr",c:C.accent},{l:"Semana Pico",v:formatWk(peak.w)+" · "+f0(peak.b),c:C.cyan},{l:"Tendencia",v:`${f0(stats.priceChange)} (${stats.pctChange.toFixed(0)}%)`,c:C.green}].map(({l,v,c})=>(
          <div key={l} style={{background:C.card,borderRadius:8,padding:"10px 14px",border:`1px solid ${C.bdr}`}}><div style={{fontSize:8.5,color:C.muted,marginBottom:2}}>{l}</div><div style={{fontSize:16,fontWeight:800,color:c,fontVariantNumeric:"tabular-nums"}}>{v}</div></div>
        ))}
      </div>
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 12px 6px",marginBottom:10}}>
        <div style={{paddingLeft:4,marginBottom:4}}><div style={{fontSize:13,fontWeight:700,color:C.white}}>Volumen y Precio Semanal</div></div>
        <div style={{paddingLeft:4,marginBottom:4}}>{tag(C.amber,"Barricas")}{tag(C.accent,"Precio Bs/barr")}{tag(C.cyan,"Acumulado")}</div>
        <ResponsiveContainer width="100%" height={300}><ComposedChart data={wc} margin={{top:5,right:50,left:8,bottom:5}}><CartesianGrid strokeDasharray="3 3" stroke={C.bdr}/><XAxis dataKey="week" tick={{fill:C.muted,fontSize:9}} interval={0}/><YAxis yAxisId="left" tick={{fill:C.muted,fontSize:10}} tickFormatter={v=>fK(v)}/><YAxis yAxisId="right" orientation="right" tick={{fill:C.muted,fontSize:10}} tickFormatter={v=>`Bs${v}`} domain={[400,2200]}/><Tooltip content={({active,payload})=>{if(!active||!payload?.length)return null;const d=payload[0]?.payload;return(<div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:8,padding:"10px 14px",fontSize:11,boxShadow:"0 12px 32px rgba(0,0,0,.7)"}}><div style={{fontWeight:700,color:C.white,marginBottom:4}}>{d.weekFull}</div><div style={{display:"flex",gap:16}}><div><div style={{fontSize:9,color:C.muted}}>Barricas</div><div style={{fontWeight:700,color:C.amber}}>{f0(d.b)}</div></div><div><div style={{fontSize:9,color:C.muted}}>Precio</div><div style={{fontWeight:700,color:C.accent}}>Bs {f0(d.avg)}</div></div><div><div style={{fontSize:9,color:C.muted}}>Acum.</div><div style={{fontWeight:700,color:C.cyan}}>{f0(d.cb)}</div></div></div></div>);}}/><Bar yAxisId="left" dataKey="b" fill={C.amber} opacity={0.6} radius={[3,3,0,0]}/><Line yAxisId="right" type="monotone" dataKey="avg" stroke={C.accent} strokeWidth={2.5} dot={false}/><Line yAxisId="left" type="monotone" dataKey="cb" stroke={C.cyan} strokeWidth={1.5} dot={false} strokeDasharray="4 3"/></ComposedChart></ResponsiveContainer>
      </div>
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 12px 6px",marginBottom:10}}>
        <div style={{paddingLeft:4,marginBottom:6}}><div style={{fontSize:13,fontWeight:700,color:C.white}}>Costo Promedio Acumulado (FIFO)</div></div>
        <ResponsiveContainer width="100%" height={200}><ComposedChart data={wc} margin={{top:5,right:16,left:8,bottom:5}}><CartesianGrid strokeDasharray="3 3" stroke={C.bdr}/><XAxis dataKey="week" tick={{fill:C.muted,fontSize:9}} interval={0}/><YAxis tick={{fill:C.muted,fontSize:10}} tickFormatter={v=>`Bs${v}`}/><Tooltip content={({active,payload})=>{if(!active||!payload?.length)return null;const d=payload[0]?.payload;return(<div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:6,padding:"8px 12px",fontSize:11}}><div style={{fontWeight:700,color:C.white}}>{d?.weekFull}</div><div style={{color:C.muted}}>Costo: <span style={{color:C.green,fontWeight:600}}>Bs {f0(d?.cavg)}/barr</span></div></div>);}}/><Area type="monotone" dataKey="cavg" fill={`${C.green}15`} stroke={C.green} strokeWidth={2.5}/></ComposedChart></ResponsiveContainer>
      </div>
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 12px 6px"}}>
        <div style={{fontSize:12,fontWeight:700,color:C.white,marginBottom:6}}>Resumen Semanal</div>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:10.5}}><thead><tr style={{borderBottom:`1px solid ${C.bdr}`}}>{["Semana","Hab.","Barricas","Inversión","Prom.","Rango","Acum.","Prom. Acum."].map(h=><th key={h} style={{padding:"4px 5px",textAlign:"right",color:C.muted,fontWeight:500,fontSize:9}}>{h}</th>)}</tr></thead>
          <tbody>{WEEKLY.map((w,i)=><tr key={i} style={{borderBottom:`1px solid ${C.bg}`}}><td style={{padding:"3px 5px",textAlign:"left",fontWeight:600,fontSize:10}}>{w.w}</td><td style={{padding:"3px 5px",textAlign:"right",color:C.muted}}>{w.n}</td><td style={{padding:"3px 5px",textAlign:"right",fontWeight:600,color:C.amber}}>{f0(w.b)}</td><td style={{padding:"3px 5px",textAlign:"right",color:C.text}}>{f0(w.bs)}</td><td style={{padding:"3px 5px",textAlign:"right",fontWeight:600,color:C.accent}}>Bs {f0(w.avg)}</td><td style={{padding:"3px 5px",textAlign:"right",color:C.muted,fontSize:10}}>{f0(w.min)}–{f0(w.max)}</td><td style={{padding:"3px 5px",textAlign:"right",fontWeight:600,color:C.cyan}}>{fK(w.cb)}</td><td style={{padding:"3px 5px",textAlign:"right",color:C.green}}>Bs {f0(w.cavg)}</td></tr>)}</tbody>
        </table>
      </div>
    </div>
  );
}

/* ═══ MAIN DASHBOARD ═══ */
function Dashboard({data}){
  const {rawCurve:RAW,totalBarr:TOTAL_BARR,totalBs:TOTAL_BS,soldCajas:SOLD_CAJAS,soldRevenue:SOLD_REVENUE}=data;
  const SOLD_LBS=SOLD_CAJAS*44, SOLD_AVG=SOLD_REVENUE/SOLD_LBS;
  const interpBs=useMemo(()=>interpBsFactory(RAW),[RAW]);
  const [tc,setTc]=useState(9),[costOpe,setCostOpe]=useState(1.30),[buyPrice3,setBuyPrice3]=useState(800);
  const [buyQty3,setBuyQty3]=useState(Math.max(5000,Math.round(TARGET_TOTAL-TOTAL_BARR)));
  const [sellPrice3,setSellPrice3]=useState(4.00),[phaseSize,setPhaseSize]=useState(10000);
  const [tranchePrices,setTrancheP]=useState({}), [trancheCosts,setTrancheC]=useState({});
  const [globalP2,setGlobalP2]=useState(4.50),[globalP3,setGlobalP3]=useState(4.00);
  const [p2Override,setP2Override]=useState(true),[p3Override,setP3Override]=useState(true),[p3CostOverride,setP3CostOverride]=useState(true);
  const unsold=TOTAL_BARR-SOLD_CAJAS;

  const rowDefs=useMemo(()=>{const rows=[];const mx=TOTAL_BARR+buyQty3;let idx=0;for(let s=0;s<mx;s+=phaseSize){const e=Math.min(s+phaseSize,mx);let ph,cl;if(e<=SOLD_CAJAS){ph="Vendido";cl=C.green}else if(s>=TOTAL_BARR){ph="Por comprar";cl=C.cyan}else if(s>=SOLD_CAJAS){ph="Sin vender";cl=C.amber}else{ph="Mixto";cl=C.muted}const bp=(ph==="Por comprar"&&trancheCosts[idx]!=null&&!p3CostOverride)?trancheCosts[idx]:buyPrice3;let tBs;if(ph==="Por comprar"){tBs=(e-s)*bp}else{const bsE=e<=TOTAL_BARR?interpBs(e):TOTAL_BS+(e-TOTAL_BARR)*bp;const bsS=s<=0?0:(s<=TOTAL_BARR?interpBs(s):TOTAL_BS+(s-TOTAL_BARR)*bp);tBs=bsE-bsS;}const tB=e-s,tL=tB*LBS,cM=tBs/(tc*tL),cT=cM+costOpe,tCU=(tBs/tc)+costOpe*tL;rows.push({idx,start:s,end:e,label:`${fK(s)}–${fK(e)}`,phase:ph,color:cl,barr:tB,cont:+(tB/CTN).toFixed(1),costMp:+cM.toFixed(4),costTotal:+cT.toFixed(4),totalCostUsd:tCU,trancheLbs:tL,editable:ph!=="Vendido",buyPriceBs:bp});idx++;}return rows;},[tc,costOpe,buyPrice3,buyQty3,phaseSize,trancheCosts,p3CostOverride,TOTAL_BARR,TOTAL_BS,SOLD_CAJAS,interpBs]);

  const getPrice=useCallback((row)=>{if(row.phase==="Vendido")return SOLD_AVG;if(row.phase==="Mixto"){const sp=SOLD_CAJAS-row.start,up=row.end-SOLD_CAJAS;const p2p=tranchePrices[row.idx]!=null&&!p2Override?tranchePrices[row.idx]:globalP2;return(SOLD_AVG*sp+p2p*up)/row.barr;}if(row.phase==="Sin vender")return tranchePrices[row.idx]!=null&&!p2Override?tranchePrices[row.idx]:globalP2;if(row.phase==="Por comprar")return tranchePrices[row.idx]!=null&&!p3Override?tranchePrices[row.idx]:globalP3;return 0;},[tranchePrices,globalP2,globalP3,p2Override,p3Override,SOLD_AVG,SOLD_CAJAS]);

  const phaseTable=useMemo(()=>rowDefs.map(r=>{const sp=getPrice(r);let revenue;if(r.phase==="Mixto"){const s2=SOLD_CAJAS-r.start,up=r.end-SOLD_CAJAS;const p2p=tranchePrices[r.idx]!=null&&!p2Override?tranchePrices[r.idx]:globalP2;revenue=SOLD_AVG*s2*LBS+p2p*up*LBS;}else{revenue=sp*r.trancheLbs;}return{...r,salePrice:+sp.toFixed(4),revenue:Math.round(revenue),profit:Math.round(revenue-r.totalCostUsd),marginLb:+(sp-r.costTotal).toFixed(4)};}),[rowDefs,getPrice,tranchePrices,globalP2,p2Override,SOLD_AVG,SOLD_CAJAS]);

  const avgP2=useMemo(()=>{let sr=0,sl=0;phaseTable.forEach(r=>{if(r.phase==="Sin vender"){sr+=r.salePrice*r.trancheLbs;sl+=r.trancheLbs;}if(r.phase==="Mixto"){const u=r.end-SOLD_CAJAS;sr+=(tranchePrices[r.idx]!=null&&!p2Override?tranchePrices[r.idx]:globalP2)*u*LBS;sl+=u*LBS;}});return sl>0?sr/sl:globalP2;},[phaseTable,tranchePrices,globalP2,p2Override,SOLD_CAJAS]);
  const avgP3=useMemo(()=>{let sr=0,sl=0;phaseTable.forEach(r=>{if(r.phase==="Por comprar"){sr+=r.salePrice*r.trancheLbs;sl+=r.trancheLbs;}});return sl>0?sr/sl:globalP3;},[phaseTable,globalP3]);

  const p1=useMemo(()=>{const cb=interpBs(SOLD_CAJAS),cu=cb/tc,oT=costOpe*SOLD_LBS,tC=cu+oT,cpl=tC/SOLD_LBS;return{totalCost:tC,costPerLb:cpl,profit:SOLD_REVENUE-tC,marginLb:SOLD_AVG-cpl,mp:cb/(tc*SOLD_LBS)};},[tc,costOpe,interpBs,SOLD_CAJAS,SOLD_LBS,SOLD_REVENUE,SOLD_AVG]);
  const p2s=useMemo(()=>{let rev=0,cost=0,lbs=0;phaseTable.forEach(r=>{if(r.phase==="Sin vender"){rev+=r.revenue;cost+=r.totalCostUsd;lbs+=r.trancheLbs;}if(r.phase==="Mixto"){const u=r.end-SOLD_CAJAS,uL=u*LBS,p=tranchePrices[r.idx]!=null&&!p2Override?tranchePrices[r.idx]:globalP2;rev+=p*uL;const bsE=interpBs(r.end),bsS=interpBs(SOLD_CAJAS);cost+=(bsE-bsS)/tc+costOpe*uL;lbs+=uL;}});const cpl=lbs>0?cost/lbs:0;return{cajas:Math.round(unsold),lbs,totalCost:cost,costPerLb:cpl,profit:rev-cost,marginLb:avgP2-cpl,breakeven:cpl,mp:lbs>0?(cost-costOpe*lbs)/lbs:0,revenue:rev};},[phaseTable,tranchePrices,globalP2,p2Override,tc,costOpe,avgP2,unsold,interpBs,SOLD_CAJAS]);
  const p3s=useMemo(()=>{let rev=0,cost=0,lbs=0;phaseTable.forEach(r=>{if(r.phase==="Por comprar"){rev+=r.revenue;cost+=r.totalCostUsd;lbs+=r.trancheLbs;}});const cpl=lbs>0?cost/lbs:0;return{cajas:buyQty3,lbs,totalCost:cost,costPerLb:cpl,profit:rev-cost,marginLb:avgP3-cpl,breakeven:cpl,mp:lbs>0?(cost-costOpe*lbs)/lbs:0,revenue:rev};},[phaseTable,buyQty3,avgP3,costOpe]);
  const zafra=useMemo(()=>{const tr=SOLD_REVENUE+p2s.revenue+p3s.revenue,tc2=p1.totalCost+p2s.totalCost+p3s.totalCost,tp=p1.profit+p2s.profit+p3s.profit;return{totalCost:tc2,totalRevenue:tr,totalProfit:tp,totalCajas:SOLD_CAJAS+Math.round(unsold)+buyQty3,marginPct:tr>0?(tp/tr*100):0};},[p1,p2s,p3s,buyQty3,unsold,SOLD_CAJAS,SOLD_REVENUE]);
  const be2=p2s.breakeven,be3=p3s.breakeven;

  const profitCurve=useMemo(()=>{const pts=[];const cbS=interpBs(SOLD_CAJAS),cbU=TOTAL_BS-cbS;for(let sp=2;sp<=7;sp+=.25){const p2p=sp*unsold*LBS-(cbU/tc+costOpe*unsold*LBS);const p3p=sp*buyQty3*LBS-((buyQty3*buyPrice3)/tc+costOpe*buyQty3*LBS);pts.push({label:`$${sp.toFixed(2)}`,profitSin3:Math.round(p1.profit+p2p),profitTotal:Math.round(p1.profit+p2p+p3p)});}return pts;},[p1,tc,costOpe,buyPrice3,buyQty3,unsold,interpBs,SOLD_CAJAS,TOTAL_BS]);
  const sens3=useMemo(()=>[1100,1000,900,850,800,750,700,650,600,550,500].map(bs=>{const mc=bs/(tc*LBS)+costOpe;const sc=[5,4.5,4,3.5,3].map(sp=>Math.round(sp*buyQty3*LBS-((buyQty3*bs/tc)+costOpe*buyQty3*LBS)));return{bs,mc:+mc.toFixed(3),...Object.fromEntries(sc.map((v,i)=>["s"+i,v]))}}),[tc,costOpe,buyQty3]);

  const handleGlobalP2=v=>{setGlobalP2(v);setP2Override(true);setTrancheP(prev=>{const n={...prev};rowDefs.forEach(r=>{if(r.phase==="Sin vender"||r.phase==="Mixto")delete n[r.idx]});return n;});};
  const handleGlobalP3=v=>{setGlobalP3(v);setP3Override(true);setTrancheP(prev=>{const n={...prev};rowDefs.forEach(r=>{if(r.phase==="Por comprar")delete n[r.idx]});return n;});};
  const handleGlobalBuyPrice3=v=>{setBuyPrice3(v);setP3CostOverride(true);setTrancheC(prev=>{const n={...prev};rowDefs.forEach(r=>{if(r.phase==="Por comprar")delete n[r.idx]});return n;});};
  const handleTrancheEdit=(idx,val,phase)=>{setTrancheP(prev=>({...prev,[idx]:val}));if(phase==="Sin vender"||phase==="Mixto")setP2Override(false);if(phase==="Por comprar")setP3Override(false);};
  const handleTrancheCostEdit=(idx,val)=>{setTrancheC(prev=>({...prev,[idx]:val}));setP3CostOverride(false);};
  const resetTranches=()=>{setTrancheP({});setTrancheC({});setP2Override(true);setP3Override(true);setP3CostOverride(true);};

  return(
    <div style={{padding:"14px 16px",maxWidth:1280,margin:"0 auto"}}>
      <div style={{marginBottom:12}}><div style={{fontSize:9,textTransform:"uppercase",letterSpacing:2.5,color:C.accent,fontWeight:700}}>Tahuamanu S.A. · Zafra 2026</div><div style={{fontSize:20,fontWeight:800,color:C.white,letterSpacing:-.5,marginTop:1}}>Análisis de 3 Fases: Vendido · Sin Vender · Por Comprar</div><div style={{fontSize:10,color:C.muted,marginTop:2}}>Acopio: {f0(TOTAL_BARR)} barricas · Vendido: {f0(SOLD_CAJAS)} cajas · FIFO · Precios Mundo</div></div>
      <div style={{display:"flex",gap:8,marginBottom:10,flexWrap:"wrap"}}>
        <PC title="Fase 1 — Vendido" color={C.green} border="#1a3a25" sub={<>Acum: <span style={{color:C.green,fontWeight:600}}>{f0(SOLD_CAJAS)}</span> cajas</>} items={[{l:"Cajas",v:f0(SOLD_CAJAS),c:C.green},{l:"Cont.",v:Math.round(SOLD_CAJAS/CTN)},{l:"Ingreso",v:fM(SOLD_REVENUE),c:C.green},{l:"Precio",v:`$${f2(SOLD_AVG)}/lb`,c:C.green},{l:"MP",v:`$${f2(p1.mp)}/lb`},{l:`MP+Ope`,v:`$${f2(p1.costPerLb)}/lb`},{l:"Margen",v:`$${f2(p1.marginLb)}/lb`,c:p1.marginLb>0?C.green:C.red},{l:"Ganancia",v:fM(p1.profit),c:p1.profit>0?C.green:C.red}]}/>
        <PC title="Fase 2 — Sin vender" color={C.amber} border="#3a2a10" sub={<>Acum F1+F2: <span style={{color:C.amber,fontWeight:600}}>{f0(TOTAL_BARR)}</span> cajas</>} items={[{l:"Cajas",v:f0(p2s.cajas),c:C.amber},{l:"Cont.",v:f1(p2s.cajas/CTN)},{l:"Venta",v:`$${f2(avgP2)}/lb`,c:C.amber},{l:"MP",v:`$${f2(p2s.mp)}/lb`},{l:`MP+Ope`,v:`$${f2(p2s.costPerLb)}/lb`},{l:"BE",v:`$${f2(be2)}/lb`,c:C.amber},{l:"Margen",v:`$${f2(p2s.marginLb)}/lb`,c:p2s.marginLb>0?C.green:C.red},{l:"Ganancia",v:fM(p2s.profit),c:p2s.profit>0?C.green:C.red}]}/>
        <PC title="Fase 3 — Por comprar" color={C.cyan} border="#0a2a3a" sub={<>Acum total: <span style={{color:C.cyan,fontWeight:600}}>{f0(TOTAL_BARR+buyQty3)}</span> cajas</>} items={[{l:"Cajas",v:f0(buyQty3),c:C.cyan},{l:"Cont.",v:f1(buyQty3/CTN)},{l:"Venta",v:`$${f2(avgP3)}/lb`,c:C.cyan},{l:`Compra Bs${buyPrice3}`,v:`MP $${f2(p3s.mp)}/lb`},{l:`MP+Ope`,v:`$${f2(p3s.costPerLb)}/lb`},{l:"BE",v:`$${f2(be3)}/lb`,c:C.cyan},{l:"Margen",v:`$${f2(p3s.marginLb)}/lb`,c:p3s.marginLb>0?C.green:C.red},{l:"Ganancia",v:fM(p3s.profit),c:p3s.profit>0?C.green:C.red}]}/>
      </div>
      <div style={{background:zafra.totalProfit>0?`linear-gradient(90deg,${C.card},#0a1a12)`:`linear-gradient(90deg,${C.card},#1a0a0a)`,borderRadius:8,padding:"10px 16px",border:`1px solid ${zafra.totalProfit>0?"#1a3a25":"#3a1515"}`,marginBottom:12,display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:8}}>
        <div><span style={{fontSize:9,textTransform:"uppercase",letterSpacing:1.5,color:C.accent,fontWeight:700}}>Zafra Completa</span><span style={{fontSize:12,color:C.muted,marginLeft:8}}>{f0(zafra.totalCajas)} cajas · {Math.round(zafra.totalCajas/CTN)} cont.</span></div>
        <div style={{display:"flex",gap:20,alignItems:"center"}}><div><div style={{fontSize:8.5,color:C.muted}}>Ingreso</div><div style={{fontSize:18,fontWeight:800,color:C.white}}>{fM(zafra.totalRevenue)}</div></div><div><div style={{fontSize:8.5,color:C.muted}}>Costo</div><div style={{fontSize:18,fontWeight:800,color:C.red}}>{fM(zafra.totalCost)}</div></div><div><div style={{fontSize:8.5,color:C.muted}}>Ganancia</div><div style={{fontSize:22,fontWeight:800,color:zafra.totalProfit>0?C.green:C.red}}>{fM(zafra.totalProfit)}</div></div><div><div style={{fontSize:8.5,color:C.muted}}>Margen</div><div style={{fontSize:18,fontWeight:800,color:zafra.totalProfit>0?C.green:C.red}}>{f1(zafra.marginPct)}%</div></div></div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:8,marginBottom:12}}>
        <div style={{background:C.card,borderRadius:8,padding:"10px 14px",border:`1px solid ${C.bdr}`}}><div style={{fontSize:10,fontWeight:700,color:C.white,marginBottom:8}}>Global</div><Stepper label="Tipo de cambio" value={tc} min={6} max={12} step={0.1} onChange={setTc} fmt={v=>`Bs ${f1(v)}/$`}/><Stepper label="Costo operación" value={costOpe} min={0.8} max={2} step={0.05} onChange={setCostOpe} fmt={v=>`$${f2(v)}/lb`}/><Stepper label="Tamaño fase" value={phaseSize} min={5000} max={25000} step={1000} onChange={v=>{setPhaseSize(v);resetTranches();}} fmt={v=>fK(v)}/></div>
        <div style={{background:C.card,borderRadius:8,padding:"10px 14px",border:`1px solid #3a2a10`}}><div style={{fontSize:10,fontWeight:700,color:C.amber,marginBottom:8}}>Fase 2 — Precio Global</div><Stepper label="Precio venta F2" value={globalP2} min={2} max={7} step={0.05} onChange={handleGlobalP2} fmt={v=>`$${f2(v)}/lb`} accent={C.amber} sub="Setea todos F2. Editá individuales en tabla."/><div style={{display:"flex",gap:6}}><div style={{background:"#08080e",borderRadius:4,padding:"5px 8px",flex:1}}><div style={{fontSize:8,color:C.muted}}>Prom.</div><div style={{fontSize:14,fontWeight:700,color:C.amber}}>${f2(avgP2)}/lb</div></div><div style={{background:"#08080e",borderRadius:4,padding:"5px 8px",flex:1}}><div style={{fontSize:8,color:C.muted}}>Profit</div><div style={{fontSize:14,fontWeight:700,color:p2s.profit>0?C.green:C.red}}>{fM(p2s.profit)}</div></div></div></div>
        <div style={{background:C.card,borderRadius:8,padding:"10px 14px",border:`1px solid #0a2a3a`}}><div style={{fontSize:10,fontWeight:700,color:C.cyan,marginBottom:8}}>Fase 3</div><Stepper label="Compra" value={buyPrice3} min={400} max={1500} step={10} onChange={handleGlobalBuyPrice3} fmt={v=>`Bs ${v}`} accent={C.cyan}/><Stepper label="Cantidad" value={buyQty3} min={5000} max={60000} step={1000} onChange={v=>{setBuyQty3(v);resetTranches();}} fmt={v=>fK(v)} accent={C.cyan}/><Stepper label="Venta F3" value={globalP3} min={2} max={7} step={0.05} onChange={handleGlobalP3} fmt={v=>`$${f2(v)}/lb`} accent={C.cyan}/></div>
        <div style={{background:C.card,borderRadius:8,padding:"10px 14px",border:`1px solid ${C.bdr}`,display:"flex",flexDirection:"column",justifyContent:"center"}}><div style={{fontSize:10,fontWeight:700,color:C.white,marginBottom:8}}>Breakevens</div>{[{l:"Fase 2",v:be2,c:C.amber},{l:"Fase 3",v:be3,c:C.cyan}].map(x=><div key={x.l} style={{marginBottom:6}}><div style={{fontSize:9,color:C.muted}}>{x.l}</div><div style={{fontSize:18,fontWeight:800,color:x.c}}>${f2(x.v)}<span style={{fontSize:10,color:C.muted}}>/lb</span></div></div>)}</div>
      </div>
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 12px 6px",marginBottom:10}}>
        <div style={{paddingLeft:4,marginBottom:2}}><div style={{fontSize:13,fontWeight:700,color:C.white}}>Ganancia según Precio Uniforme</div><div style={{fontSize:10,color:C.muted}}>Para precios diferenciados, usá la tabla</div></div>
        <div style={{paddingLeft:4,marginBottom:4}}>{tag(C.amber,"F1+F2")}{tag(C.cyan,"F1+F2+F3")}{tag(C.red,"BE")}</div>
        <ResponsiveContainer width="100%" height={260}><ComposedChart data={profitCurve} margin={{top:5,right:16,left:8,bottom:5}}><CartesianGrid strokeDasharray="3 3" stroke={C.bdr}/><XAxis dataKey="label" tick={{fill:C.muted,fontSize:10}} interval={1}/><YAxis tick={{fill:C.muted,fontSize:10}} tickFormatter={v=>v>=1e6?`$${(v/1e6).toFixed(1)}M`:v<=-1e6?`-$${(Math.abs(v)/1e6).toFixed(1)}M`:`$${(v/1e3).toFixed(0)}K`}/><Tooltip content={({active,payload,label})=>{if(!active||!payload?.length)return null;return(<div style={{background:C.card,border:`1px solid ${C.bdr}`,borderRadius:8,padding:"10px 14px",fontSize:11,boxShadow:"0 12px 32px rgba(0,0,0,.7)"}}><div style={{fontWeight:700,color:C.white,marginBottom:4}}>Venta a {label}/lb</div>{payload.filter(p=>p.value!=null).map((p,i)=><div key={i} style={{display:"flex",gap:8,alignItems:"center",marginTop:2}}><span style={{width:10,height:3,borderRadius:1,background:p.color||p.stroke,display:"inline-block"}}/><span style={{color:C.muted,flex:1}}>{p.name}</span><span style={{color:p.value>=0?C.green:C.red,fontWeight:600}}>{fM(p.value)}</span></div>)}</div>);}}/><ReferenceLine y={0} stroke={C.red} strokeWidth={1.5} strokeDasharray="6 3"/><Area type="monotone" dataKey="profitSin3" fill={`${C.amber}10`} stroke="none"/><Line type="monotone" dataKey="profitSin3" stroke={C.amber} strokeWidth={2.5} dot={false} name="Sin F3"/><Line type="monotone" dataKey="profitTotal" stroke={C.cyan} strokeWidth={2} dot={false} name={`Con +${fK(buyQty3)}`} strokeDasharray="6 3"/></ComposedChart></ResponsiveContainer>
      </div>
      {/* EDITABLE TABLE */}
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 12px 6px",marginBottom:10}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:6}}><div style={{fontSize:12,fontWeight:700,color:C.white}}>Desglose — Precios Editables por Tramo</div><div style={{fontSize:9,color:C.muted}}>F2: venta · F3: compra + venta</div></div>
        <div style={{maxHeight:420,overflow:"auto"}}><table style={{width:"100%",borderCollapse:"collapse",fontSize:10.5}}><thead style={{position:"sticky",top:0,background:C.card,zIndex:1}}><tr style={{borderBottom:`1px solid ${C.bdr}`}}>{["Rango","Fase","Cont.","Compra Bs","","MP","Ope","Costo","Venta","","Margen","Ingreso","Costo $","Profit"].map(h=><th key={h} style={{padding:"4px 3px",textAlign:"right",color:C.muted,fontWeight:500,fontSize:8,whiteSpace:"nowrap"}}>{h}</th>)}</tr></thead>
          <tbody>{phaseTable.map((r,i)=>{const isF3=r.phase==="Por comprar";return(<tr key={i} style={{borderBottom:`1px solid ${C.bg}`}}><td style={{padding:"3px 3px",textAlign:"left",fontWeight:600,fontSize:10}}>{r.label}</td><td style={{padding:"3px 3px",textAlign:"right"}}><span style={{color:r.color,fontSize:9,fontWeight:600}}>{r.phase}</span></td><td style={{padding:"3px 3px",textAlign:"right",color:C.muted,fontSize:10}}>{f1(r.cont)}</td><td style={{padding:"3px 1px",minWidth:42}}>{isF3?<MiniStep value={r.buyPriceBs} step={10} min={400} max={1500} onChange={v=>handleTrancheCostEdit(r.idx,v)} color={C.cyan}/>:<span style={{color:C.dim}}>–</span>}</td><td style={{width:2}}/><td style={{padding:"3px 3px",textAlign:"right",color:C.text,fontSize:10}}>${f2(r.costMp)}</td><td style={{padding:"3px 3px",textAlign:"right",color:C.muted,fontSize:10}}>${f2(costOpe)}</td><td style={{padding:"3px 3px",textAlign:"right",color:C.accent,fontWeight:600}}>${f2(r.costTotal)}</td><td style={{padding:"3px 1px",minWidth:48}}>{r.editable?<MiniStep value={r.salePrice} step={0.05} min={2} max={7} onChange={v=>handleTrancheEdit(r.idx,v,r.phase)} color={r.color}/>:<span style={{color:C.green,fontWeight:700,fontSize:10}}>${f2(r.salePrice)}</span>}</td><td style={{width:2}}/><td style={{padding:"3px 3px",textAlign:"right",fontWeight:700,color:r.marginLb>0?C.green:C.red,fontSize:10}}>${f2(r.marginLb)}</td><td style={{padding:"3px 3px",textAlign:"right",color:C.text,fontSize:10}}>{fM(r.revenue)}</td><td style={{padding:"3px 3px",textAlign:"right",color:C.muted,fontSize:10}}>{fM(r.totalCostUsd)}</td><td style={{padding:"3px 3px",textAlign:"right",fontWeight:600,color:r.profit>0?C.green:C.red}}>{fM(r.profit)}</td></tr>);})}
            <tr style={{borderTop:`2px solid ${C.bdr}`,background:`${C.accent}08`}}><td style={{padding:"5px 3px",fontWeight:800,fontSize:10.5,color:C.white}}>TOTAL</td><td/><td style={{padding:"5px 3px",textAlign:"right",color:C.white,fontWeight:600}}>{f1(phaseTable.reduce((s,r)=>s+r.cont,0))}</td><td colSpan={7}/><td/><td style={{padding:"5px 3px",textAlign:"right",color:C.white,fontWeight:700}}>{fM(phaseTable.reduce((s,r)=>s+r.revenue,0))}</td><td style={{padding:"5px 3px",textAlign:"right",color:C.muted,fontWeight:600}}>{fM(phaseTable.reduce((s,r)=>s+r.totalCostUsd,0))}</td><td style={{padding:"5px 3px",textAlign:"right",fontWeight:800,fontSize:12,color:phaseTable.reduce((s,r)=>s+r.profit,0)>0?C.green:C.red}}>{fM(phaseTable.reduce((s,r)=>s+r.profit,0))}</td></tr>
          </tbody></table></div>
      </div>
      {/* SENSITIVITY */}
      <div style={{background:C.card,borderRadius:8,border:`1px solid ${C.bdr}`,padding:"12px 14px",marginBottom:10}}><div style={{fontSize:12,fontWeight:700,color:C.white,marginBottom:6}}>Sensibilidad Fase 3 — {fK(buyQty3)} barricas</div><table style={{width:"100%",borderCollapse:"collapse",fontSize:11}}><thead><tr style={{borderBottom:`1px solid ${C.bdr}`}}><th style={{padding:"4px 8px",textAlign:"right",color:C.muted,fontSize:9}}>Compra Bs</th><th style={{padding:"4px 8px",textAlign:"right",color:C.muted,fontSize:9}}>Costo</th>{["$5","$4.5","$4","$3.5","$3"].map(h=><th key={h} style={{padding:"4px 8px",textAlign:"right",color:C.muted,fontSize:9}}>{h}</th>)}</tr></thead><tbody>{sens3.map(r=><tr key={r.bs} style={{borderBottom:`1px solid ${C.bg}`,background:r.bs===buyPrice3?`${C.cyan}10`:undefined}}><td style={{padding:"3px 8px",textAlign:"right",fontWeight:600}}>Bs {r.bs}{r.bs===buyPrice3?" ◀":""}</td><td style={{padding:"3px 8px",textAlign:"right",color:C.cyan,fontWeight:600}}>${f2(r.mc)}</td>{[r.s0,r.s1,r.s2,r.s3,r.s4].map((v,i)=><td key={i} style={{padding:"3px 8px",textAlign:"right",fontWeight:600,color:v>0?C.green:C.red}}>{fM(v)}</td>)}</tr>)}</tbody></table></div>
      <div style={{fontSize:9,color:C.dim,textAlign:"center",padding:"6px 0"}}>Tahuamanu S.A. · Zafra 2026 · {f0(SOLD_CAJAS)} vendidas · {f0(p2s.cajas)} sin vender · {f0(buyQty3)} por comprar</div>
    </div>
  );
}

/* ═══ APP with Supabase persistence ═══ */
export default function App(){
  const [data,setData]=useState(null);
  const [loading,setLoading]=useState(true);
  const [uploading,setUploading]=useState(false);
  const [error,setError]=useState(null);
  const [files,setFiles]=useState({habilitos:null,exportaciones:null});
  const [tab,setTab]=useState("dashboard");
  const [showUpload,setShowUpload]=useState(false);
  const [lastUpdate,setLastUpdate]=useState(null);

  // Load data from Supabase on mount
  useEffect(()=>{
    loadData();
  },[]);

  const loadData=async()=>{
    setLoading(true);
    try{
      const {data:row,error:err}=await supabase.from('dashboard_data').select('*').eq('id','current').single();
      if(err&&err.code!=='PGRST116') throw err; // PGRST116 = no rows
      if(row){
        setData({
          rawCurve:row.raw_curve, totalBarr:row.total_barr, totalBs:Number(row.total_bs),
          soldCajas:row.sold_cajas, soldRevenue:Number(row.sold_revenue), soldAvg:Number(row.sold_avg),
          weeklySummary:row.weekly_summary, salesCount:row.sales_count,
        });
        setLastUpdate(row.updated_at);
      }
    }catch(e){console.error('Load error:',e);setError('Error cargando datos: '+e.message);}
    setLoading(false);
  };

  const handleFile=type=>e=>{const file=e.target.files[0];if(file)setFiles(prev=>({...prev,[type]:file}));};

  const processAndSave=async()=>{
    if(!files.habilitos||!files.exportaciones){setError("Necesitás subir ambos archivos");return;}
    setUploading(true);setError(null);
    try{
      const [habData,expData]=await Promise.all([parseHabilitos(files.habilitos),parseExportaciones(files.exportaciones)]);
      const merged={...habData,...expData};
      // Save to Supabase
      const {error:dbErr}=await supabase.from('dashboard_data').upsert({
        id:'current',
        raw_curve:merged.rawCurve, total_barr:merged.totalBarr, total_bs:merged.totalBs,
        sold_cajas:merged.soldCajas, sold_revenue:merged.soldRevenue, sold_avg:merged.soldAvg,
        weekly_summary:merged.weeklySummary, sales_count:merged.salesCount,
        updated_at:new Date().toISOString(), updated_by:'web'
      });
      if(dbErr)throw dbErr;
      setData(merged);
      setLastUpdate(new Date().toISOString());
      setShowUpload(false);
      setFiles({habilitos:null,exportaciones:null});
    }catch(e){setError("Error: "+e.message);}
    setUploading(false);
  };

  // Loading screen
  if(loading)return(
    <div style={{background:C.bg,minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center"}}>
      <div style={{color:C.accent,fontSize:16,fontWeight:600}}>Cargando dashboard...</div>
    </div>
  );

  // No data yet — must upload
  if(!data)return(
    <div style={{background:C.bg,minHeight:"100vh",color:C.text,fontFamily:"'Instrument Sans','DM Sans',system-ui,sans-serif",display:"flex",alignItems:"center",justifyContent:"center"}}>
      <link href="https://fonts.googleapis.com/css2?family=Instrument+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"/>
      <div style={{background:C.card,borderRadius:12,padding:"40px 48px",border:`1px solid ${C.bdr}`,maxWidth:520,width:"100%"}}>
        <div style={{fontSize:10,textTransform:"uppercase",letterSpacing:2.5,color:C.accent,fontWeight:700,marginBottom:4}}>Tahuamanu S.A.</div>
        <div style={{fontSize:24,fontWeight:800,color:C.white,marginBottom:4}}>Zafra 2026</div>
        <div style={{fontSize:12,color:C.muted,marginBottom:28}}>No hay datos cargados. Subí los archivos Excel para iniciar.</div>
        <UploadForm files={files} handleFile={handleFile} processAndSave={processAndSave} uploading={uploading} error={error}/>
      </div>
    </div>
  );

  // Dashboard with data
  return(
    <div style={{background:C.bg,minHeight:"100vh",color:C.text,fontFamily:"'Instrument Sans','DM Sans',system-ui,sans-serif"}}>
      <link href="https://fonts.googleapis.com/css2?family=Instrument+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"/>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"8px 16px",borderBottom:`1px solid ${C.bdr}`,position:"sticky",top:0,background:C.bg,zIndex:10}}>
        <div style={{display:"flex",gap:4}}>
          {[{id:"dashboard",label:"Dashboard",icon:"📊"},{id:"compras",label:"Compras",icon:"🛒"}].map(({id,label,icon})=>
            <button key={id} onClick={()=>setTab(id)} style={{background:tab===id?C.accent:"transparent",color:tab===id?C.white:C.muted,border:`1px solid ${tab===id?C.accent:C.bdr}`,borderRadius:6,padding:"6px 16px",fontSize:12,fontWeight:600,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><span>{icon}</span> {label}</button>
          )}
        </div>
        <div style={{display:"flex",alignItems:"center",gap:8}}>
          {lastUpdate&&<span style={{fontSize:9,color:C.muted}}>Actualizado: {new Date(lastUpdate).toLocaleString('es')}</span>}
          <button onClick={()=>setShowUpload(!showUpload)} style={{background:showUpload?C.amber:"transparent",color:showUpload?C.bg:C.amber,border:`1px solid ${C.amber}`,borderRadius:6,padding:"6px 14px",fontSize:11,fontWeight:600,cursor:"pointer"}}>
            {showUpload?"✕ Cerrar":"📤 Actualizar Datos"}
          </button>
        </div>
      </div>
      {showUpload&&(
        <div style={{background:C.card,borderBottom:`1px solid ${C.bdr}`,padding:"16px 16px"}}>
          <div style={{maxWidth:600,margin:"0 auto"}}>
            <div style={{fontSize:13,fontWeight:700,color:C.white,marginBottom:12}}>Actualizar datos — todos los usuarios verán los cambios</div>
            <UploadForm files={files} handleFile={handleFile} processAndSave={processAndSave} uploading={uploading} error={error}/>
          </div>
        </div>
      )}
      {tab==="dashboard"&&<Dashboard data={data}/>}
      {tab==="compras"&&<PurchaseHistory data={data}/>}
    </div>
  );
}

function UploadForm({files,handleFile,processAndSave,uploading,error}){
  return(<>
    <div style={{marginBottom:16}}>
      <div style={{fontSize:11,fontWeight:600,color:C.amber,marginBottom:6}}>1. Archivo de Habilitos (compras)</div>
      <label style={{display:"block",background:"#08080f",border:`1px dashed ${files.habilitos?C.green:C.bdr}`,borderRadius:8,padding:"14px 20px",cursor:"pointer",textAlign:"center"}}>
        <input type="file" accept=".xlsx,.xls" onChange={handleFile('habilitos')} style={{display:"none"}}/>
        {files.habilitos?<span style={{color:C.green,fontWeight:600}}>✓ {files.habilitos.name}</span>:<span style={{color:C.muted}}>HABILITOS_2026_AL_*.xlsx</span>}
      </label>
    </div>
    <div style={{marginBottom:16}}>
      <div style={{fontSize:11,fontWeight:600,color:C.cyan,marginBottom:6}}>2. Archivo de Exportaciones (ventas)</div>
      <label style={{display:"block",background:"#08080f",border:`1px dashed ${files.exportaciones?C.green:C.bdr}`,borderRadius:8,padding:"14px 20px",cursor:"pointer",textAlign:"center"}}>
        <input type="file" accept=".xlsx,.xls" onChange={handleFile('exportaciones')} style={{display:"none"}}/>
        {files.exportaciones?<span style={{color:C.green,fontWeight:600}}>✓ {files.exportaciones.name}</span>:<span style={{color:C.muted}}>EXPORTACIONES_ZAFRA_2026.xlsx</span>}
      </label>
    </div>
    {error&&<div style={{color:C.red,fontSize:12,marginBottom:12}}>{error}</div>}
    <button onClick={processAndSave} disabled={uploading||!files.habilitos||!files.exportaciones}
      style={{width:"100%",padding:"12px 0",borderRadius:8,border:"none",cursor:uploading?"wait":"pointer",background:(!files.habilitos||!files.exportaciones)?C.bdr:`linear-gradient(135deg,${C.accent},${C.cyan})`,color:C.white,fontSize:14,fontWeight:700,opacity:(!files.habilitos||!files.exportaciones)?0.4:1}}>
      {uploading?"Procesando y guardando...":"Procesar y Actualizar para Todos"}
    </button>
  </>);
}
