import { useState, useRef } from "react";
import * as XLSX from "xlsx";
import { FileText, Box, Square, Building, Zap, ArrowUpDown, Flame, ChevronDown, Check, Upload, Download, Play, Trash2, Eye, Copy, FileJson } from "lucide-react";

const STEELS=[['A992','ASTM A992/A992M',345,450],['A36','ASTM A36',250,400],['A572','ASTM A572 Gr.50',345,450],['A500C','ASTM A500 Gr.C',317,427],['otro','Otro','','']];
const BP_MATS=[['A572','ASTM A572 Gr.50',345],['A36','ASTM A36',250],['otro','Otro','']];
const ANC_SPECS=[['F1554-36','F1554 Gr.36',248,400],['F1554-55','F1554 Gr.55',380,517],['F1554-105','F1554 Gr.105',724,862],['A307','A307',248,414]];
const ELECS=[['E70XX','E70XX (482 MPa)',482],['E80XX','E80XX (552 MPa)',552],['E60XX','E60XX (414 MPa)',414]];
const CASES=[
  {id:'axcomp',nm:'Compresión axial pura',gov:'max Pu⁺',ds:'Aplastamiento del concreto · flexión de placa',ref:'§4.3.1'},
  {id:'axtens',nm:'Tensión axial pura',gov:'min Pu → más negativo',ds:'Tracción en anclajes · soldadura perimetral',ref:'§4.3.2'},
  {id:'shear',nm:'Cortante puro',gov:'max Vres = √(Vux²+Vuy²)',ds:'Fricción + anclajes a cortante · llave cortante',ref:'§4.3.3'},
  {id:'PtensV',nm:'Tensión + cortante',gov:'max (−Pu + Vres)',ds:'Interacción tensión-cortante en anclajes',ref:'§4.3.4'},
  {id:'PcompV',nm:'Compresión + cortante',gov:'max Vres con Pu⁺',ds:'Cortante con fricción amplificada por compresión',ref:'§4.3.5'},
  {id:'M',nm:'Flexión pura',gov:'max Mres = √(Mux²+Muy²)',ds:'Flexión de placa sin axial significativa',ref:'§4.3.6'},
  {id:'PcompM',nm:'Compresión + flexión',gov:'max Mres con Pu⁺',ds:'Excentricidad e=Mu/Pu → pequeña o grande',ref:'§4.3.7'},
  {id:'PtensM',nm:'Tensión + flexión',gov:'max Mres con Pu⁻',ds:'Tracción amplificada en anclajes por momento',ref:'§4.3.8'},
  {id:'PcompMV',nm:'Compresión + flexión + V',gov:'max (Mres+Vres) con Pu⁺',ds:'Combinación de tres esfuerzos simultáneos',ref:'§4.3.9'},
  {id:'PtensMV',nm:'Tensión + flexión + V',gov:'max (Mres+Vres) con Pu⁻',ds:'Caso más crítico para anclajes en tracción',ref:'§4.3.10'},
  {id:'biax',nm:'Compresión + flexión biaxial',gov:'max |Mux|·|Muy| con Pu⁺',ds:'Aplastamiento en esquina · tracción diagonal',ref:'§4.3.11',full:true},
];
const SMETA=[
  {ic:FileText,t:'Información general',r:'Identificación',bg:'#E6F1FB',fg:'#185FA5'},
  {ic:Box,t:'Sección de columna',r:'AISC 360-22 / Manual AISC',bg:'#E1F5EE',fg:'#0F6E56'},
  {ic:Square,t:'Placa base',r:'BCDS §4.3 / AISC §J8',bg:'#FAEEDA',fg:'#854F0B'},
  {ic:Building,t:'Cimentación y concreto',r:'ACI 318-19 §17 / AISC §J8',bg:'#F1EFE8',fg:'#5F5E5A'},
  {ic:Zap,t:'Varillas/pernos de anclaje',r:'BCDS §4.4 / ACI §17',bg:'#FAECE7',fg:'#993C1D'},
  {ic:ArrowUpDown,t:'Cargas de diseño (LRFD)',r:'BCDS §4.3 / ASCE 7 §2.3',bg:'#EEEDFE',fg:'#534AB7'},
  {ic:Flame,t:'Soldaduras',r:'BCDS §4.5.2 / AISC §J2',bg:'#EAF3DE',fg:'#3B6D11'},
];
const SRS=['SMF','IMF','OMF','SCBF','OCBF','BRBF','EBF'];
const INIT={proyecto:'',marca:'',autor:'',fecha:new Date().toLocaleDateString('es-EC'),conexion:'expuesta',sistema:'gravedad',sismico:'no',sdc:'D',sistemaR:'SMF',estrategia:'fuerte',
perfil:'',aceroCol:'A992',colFy:'345',colFu:'450',colD:'',colBf:'',colTf:'',colTw:'',colKdes:'',colA:'',colIx:'',colSx:'',colZx:'',colIy:'',colSy:'',colZy:'',colRx:'',colRy2:'',colRyF:'',colRtF:'',acabado:'fit',
bpMat:'A572',bpFy:'345',bpN:'',bpB:'',bpTp:'',llave:'no',llaveA:'',llaveH:'',llaveE:'',
soporte:'pedestal',fc:'',pedA:'',pedL:'',pedH:'',confin:'si',ca1:'',ca2:'',grout:'si',groutE:'25',
ancSpec:'F1554-36',ancTipo:'vaciado',ancD:'',ancN:'',ancHef:'',s1:'',s2:'',ancBorde:'',refAnc:'no',
casos:{},soldTipo:'filete',electrodo:'E70XX',soldW:'',disp:'perimetro',notas:''};

const st={wrap:{maxWidth:680,margin:'0 auto',fontFamily:'var(--font-sans)',color:'var(--color-text-primary)'},
hdr:{padding:'14px 16px',background:'var(--color-background-secondary)',cursor:'pointer',display:'flex',alignItems:'center',gap:10,borderRadius:'12px 12px 0 0',userSelect:'none'},
body:{padding:'14px 16px',borderTop:'0.5px solid var(--color-border-tertiary)'},
sec:{border:'0.5px solid var(--color-border-tertiary)',borderRadius:12,overflow:'hidden',background:'var(--color-background-primary)',marginBottom:8},
lbl:{fontSize:12,fontWeight:500,color:'var(--color-text-secondary)',marginBottom:2,display:'block'},
inp:{padding:'6px 8px',border:'1px solid var(--color-border-tertiary)',borderRadius:6,fontSize:13,background:'var(--color-background-primary)',width:'100%',boxSizing:'border-box'},
hint:{fontSize:11,color:'var(--color-text-tertiary)',marginTop:2},
g2:{display:'grid',gridTemplateColumns:'1fr 1fr',gap:10},
g3:{display:'grid',gridTemplateColumns:'1fr 1fr 1fr',gap:10},
rg:{display:'flex',gap:6,flexWrap:'wrap'},
rb:(on)=>({padding:'5px 10px',borderRadius:6,fontSize:12,cursor:'pointer',border:`1px solid ${on?'#378ADD':'var(--color-border-tertiary)'}`,background:on?'#E6F1FB':'var(--color-background-secondary)',color:on?'#185FA5':'var(--color-text-primary)',fontWeight:on?500:400}),
info:{color:'#0F6E56',background:'#E1F5EE',borderRadius:8,padding:'8px 10px',fontSize:12,margin:'8px 0'},
warn:{color:'#854F0B',background:'#FAEEDA',borderRadius:8,padding:'8px 10px',fontSize:12,margin:'8px 0'},
infop:{color:'#3C3489',background:'#EEEDFE',borderRadius:8,padding:'8px 10px',fontSize:12,margin:'8px 0'},
btn:(p)=>({padding:p?'10px 20px':'8px 16px',borderRadius:8,fontSize:13,fontWeight:600,cursor:'pointer',border:p?'none':'1px solid var(--color-border-tertiary)',background:p?'#378ADD':'transparent',color:p?'#fff':'var(--color-text-primary)'}),
subh:(c)=>({fontSize:11,fontWeight:500,color:c||'var(--color-text-secondary)',margin:'14px 0 6px',paddingBottom:4,borderBottom:'0.5px solid var(--color-border-tertiary)'}),
sep:{borderTop:'0.5px solid var(--color-border-tertiary)',margin:'12px 0'}};

function Inp({id,lb,tp='number',hn,ph,mn,mx,stp,ch,d,u,...p}){
  return(
    <div>
      <label style={st.lbl}>{lb}</label>
      <input type={tp} value={d[id]||''} onChange={e=>ch?ch(e.target.value):u(id,e.target.value)}
        placeholder={ph} min={mn} max={mx} step={stp} style={st.inp} {...p}/>
      {hn&&<div style={st.hint}>{hn}</div>}
    </div>
  );
}
function Sel({id,opts,lb,ch,d,u}){
  return(
    <div>
      <label style={st.lbl}>{lb}</label>
      <select value={d[id]||''} onChange={e=>ch?ch(e.target.value):u(id,e.target.value)} style={st.inp}>
        {opts.map(([v,t])=><option key={v} value={v}>{t}</option>)}
      </select>
    </div>
  );
}
function Rad({nm,opts,lb,d,u}){
  return(
    <div>
      <label style={st.lbl}>{lb}</label>
      <div style={st.rg}>
        {opts.map(([v,t])=>(<span key={v} onClick={()=>u(nm,v)} style={st.rb(d[nm]===v)}>{t}</span>))}
      </div>
    </div>
  );
}
function IB({children,s='info'}){return <div style={st[s]}>{children}</div>;}

function SvgCa(){
  return(
    <svg viewBox="0 0 340 234" style={{maxWidth:340,display:'block',margin:'10px auto'}} xmlns="http://www.w3.org/2000/svg">
      <rect x="12" y="15" width="285" height="192" fill="var(--color-background-secondary,#f5f5f4)" stroke="var(--color-text-secondary,#888)" strokeWidth="1" strokeDasharray="7,4"/>
      <text x="16" y="12" fontSize="9" fill="var(--color-text-secondary,#888)">A₂ — pedestal</text>
      <rect x="76" y="56" width="172" height="108" fill="var(--color-background-primary,#fff)" stroke="var(--color-text-primary,#333)" strokeWidth="2"/>
      <text x="162" y="108" fontSize="11" textAnchor="middle" fill="var(--color-text-primary,#333)" fontWeight="600">A₁ = N × B</text>
      <text x="162" y="122" fontSize="9" textAnchor="middle" fill="var(--color-text-secondary,#888)">(placa base)</text>
      {[[97,77],[227,77],[97,143],[227,143]].map(([cx,cy],i)=><g key={i}><circle cx={cx} cy={cy} r="5.5" fill="none" stroke="#7F77DD" strokeWidth="1.2"/><line x1={cx-4} y1={cy} x2={cx+4} y2={cy} stroke="#7F77DD" strokeWidth="1"/><line x1={cx} y1={cy-4} x2={cx} y2={cy+4} stroke="#7F77DD" strokeWidth="1"/></g>)}
      <line x1="76" y1="44" x2="248" y2="44" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><line x1="76" y1="40" x2="76" y2="48" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><line x1="248" y1="40" x2="248" y2="48" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><text x="162" y="41" fontSize="10" textAnchor="middle" fontWeight="600">B</text>
      <line x1="263" y1="56" x2="263" y2="164" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><line x1="259" y1="56" x2="267" y2="56" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><line x1="259" y1="164" x2="267" y2="164" stroke="var(--color-text-primary,#333)" strokeWidth="0.8"/><text x="275" y="114" fontSize="10" fontWeight="600">N</text>
      <line x1="14" y1="77" x2="91" y2="77" stroke="#378ADD" strokeWidth="1.2" strokeDasharray="4,2"/><line x1="14" y1="73" x2="14" y2="81" stroke="#378ADD" strokeWidth="1"/><line x1="91" y1="73" x2="91" y2="81" stroke="#378ADD" strokeWidth="1"/><text x="52" y="72" fontSize="9" textAnchor="middle" fill="#378ADD" fontWeight="600">ca₁</text>
      <line x1="97" y1="17" x2="97" y2="50" stroke="#D85A30" strokeWidth="1.2" strokeDasharray="4,2"/><line x1="93" y1="17" x2="101" y2="17" stroke="#D85A30" strokeWidth="1"/><line x1="93" y1="50" x2="101" y2="50" stroke="#D85A30" strokeWidth="1"/><text x="108" y="36" fontSize="9" fill="#D85A30" fontWeight="600">ca₂</text>
      <line x1="154" y1="220" x2="154" y2="195" stroke="#378ADD" strokeWidth="1.5"/><polygon points="154,220 149,212 159,212" fill="#378ADD"/><text x="170" y="218" fontSize="9" fill="#378ADD">Vu → dir. ca₁</text>
    </svg>
  );
}
function SvgS(){
  return(
    <svg viewBox="-16 -24 312 260" style={{maxWidth:296,display:'block',margin:'10px auto'}} xmlns="http://www.w3.org/2000/svg">
      <rect x="0" y="0" width="280" height="216" fill="none" stroke="var(--color-text-primary,#333)" strokeWidth="1.5"/>
      <rect x="56" y="72" width="168" height="13" fill="var(--color-background-secondary,#f0f0f0)" stroke="var(--color-text-primary,#333)" strokeWidth="1"/>
      <rect x="127" y="85" width="26" height="58" fill="var(--color-background-secondary,#f0f0f0)" stroke="var(--color-text-primary,#333)" strokeWidth="1"/>
      <rect x="56" y="143" width="168" height="13" fill="var(--color-background-secondary,#f0f0f0)" stroke="var(--color-text-primary,#333)" strokeWidth="1"/>
      <line x1="238" y1="72" x2="238" y2="156" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7" strokeDasharray="3,2"/><line x1="234" y1="72" x2="242" y2="72" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7"/><line x1="234" y1="156" x2="242" y2="156" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7"/><text x="248" y="118" fontSize="9" fontStyle="italic" fill="var(--color-text-secondary,#888)">d</text>
      <line x1="56" y1="168" x2="224" y2="168" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7" strokeDasharray="3,2"/><line x1="56" y1="164" x2="56" y2="172" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7"/><line x1="224" y1="164" x2="224" y2="172" stroke="var(--color-text-secondary,#888)" strokeWidth="0.7"/><text x="140" y="180" fontSize="9" fontStyle="italic" textAnchor="middle" fill="var(--color-text-secondary,#888)">bf</text>
      {[[22,22],[258,22],[22,194],[258,194]].map(([cx,cy],i)=><g key={i}><circle cx={cx} cy={cy} r="5.5" fill="none" stroke="#7F77DD" strokeWidth="1.2"/><line x1={cx-4} y1={cy} x2={cx+4} y2={cy} stroke="#7F77DD" strokeWidth="1"/><line x1={cx} y1={cy-4} x2={cx} y2={cy+4} stroke="#7F77DD" strokeWidth="1"/></g>)}
      <line x1="22" y1="-11" x2="258" y2="-11" stroke="#1D9E75" strokeWidth="1.2"/><line x1="22" y1="-15" x2="22" y2="-7" stroke="#1D9E75" strokeWidth="1"/><line x1="258" y1="-15" x2="258" y2="-7" stroke="#1D9E75" strokeWidth="1"/><text x="140" y="-16" fontSize="10" textAnchor="middle" fill="#1D9E75" fontWeight="600">s₂</text>
      <line x1="-7" y1="22" x2="-7" y2="194" stroke="#7F77DD" strokeWidth="1.2"/><line x1="-11" y1="22" x2="-3" y2="22" stroke="#7F77DD" strokeWidth="1"/><line x1="-11" y1="194" x2="-3" y2="194" stroke="#7F77DD" strokeWidth="1"/><text x="-13" y="112" fontSize="10" fill="#7F77DD" fontWeight="600" textAnchor="middle" transform="rotate(-90,-13,112)">s₁</text>
      <text x="140" y="238" fontSize="9" textAnchor="middle" fill="var(--color-text-secondary,#888)">B (∥ bf)</text>
      <text x="293" y="112" fontSize="9" fill="var(--color-text-secondary,#888)" transform="rotate(90,293,112)">N (∥ d)</text>
    </svg>
  );
}

export default function App(){
  const[tab,setTab]=useState(0);
  const[d,setD]=useState(INIT);
  const[op,setOp]=useState(0);
  const[msg,setMsg]=useState(null);
  const[xl,setXl]=useState(null);
  const[gov,setGov]=useState(null);
  const[showJson,setShowJson]=useState(false);
  const[copyOk,setCopyOk]=useState(false);
  const fRef=useRef(null);
  const u=(k,v)=>setD(p=>({...p,[k]:v}));
  const tc=(id)=>setD(p=>({...p,casos:{...p.casos,[id]:!p.casos[id]}}));
  const hp={d,u};

  const handleSteel=(v)=>{u('aceroCol',v);const s=STEELS.find(x=>x[0]===v);if(s&&s[2]){u('colFy',String(s[2]));u('colFu',String(s[3]));};};
  const handleBpMat=(v)=>{u('bpMat',v);const m=BP_MATS.find(x=>x[0]===v);if(m&&m[2])u('bpFy',String(m[2]));};

  const secFields=[[d.proyecto,d.marca,d.autor],[d.perfil,d.colD,d.colBf,d.colFy],[d.bpFy],[d.fc],[d.ancD,d.ancN],[...Object.values(d.casos)],[d.soldTipo]];
  const secDone=secFields.map(fs=>fs.some(v=>v&&v!==false&&v!=='0'));

  const validate=()=>{
    const miss=[];
    if(!d.colD)miss.push('d de columna (Sec.2)');
    if(!d.colBf)miss.push('bf de columna (Sec.2)');
    if(!d.colFy)miss.push('Fy de columna (Sec.2)');
    if(!d.colA)miss.push('A de columna (Sec.2)');
    if(!d.colIx)miss.push('Ix de columna (Sec.2)');
    if(!d.colZx)miss.push('Zx de columna (Sec.2)');
    if(!d.bpFy)miss.push('Fy de placa base (Sec.3)');
    if(!d.fc)miss.push("f'c del concreto (Sec.4)");
    if(!d.ancD)miss.push('Diámetro de anclaje (Sec.5)');
    if(!d.ancN)miss.push('Número de anclajes (Sec.5)');
    if(d.ancN&&parseFloat(d.ancN)<4)miss.push('Mínimo 4 anclajes (Sec.5)');
    const nc=CASES.filter(c=>d.casos[c.id]).length;
    if(nc===0)miss.push('Seleccionar ≥1 caso de carga (Sec.6)');
    if(miss.length===0){setMsg({t:'info',tx:'✓ Todos los datos obligatorios están completos. Puede continuar al Apartado 2.'});return true;}
    setMsg({t:'warn',tx:'Datos faltantes: '+miss.join(' · ')});return false;
  };

  const loadExcel=(file)=>{
    const r=new FileReader();
    r.onload=(e)=>{
      try{
        const wb=XLSX.read(new Uint8Array(e.target.result),{type:'array'});
        let ws=null;
        for(const n of wb.SheetNames){if(n.toLowerCase().includes('joint')||n.toLowerCase().includes('reaction')){ws=wb.Sheets[n];break;}}
        if(!ws)ws=wb.Sheets[wb.SheetNames[0]];
        const aoa=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
        if(!aoa.length){setMsg({t:'warn',tx:'Excel vacío'});return;}
        let hdrIdx=-1;
        for(let i=0;i<Math.min(aoa.length,8);i++){
          const row=aoa[i].map(c=>String(c||'').trim().toUpperCase());
          if(row.includes('FX')||row.includes('FZ')){hdrIdx=i;break;}
        }
        if(hdrIdx<0){
          for(let i=0;i<Math.min(aoa.length,8);i++){
            const row=aoa[i];
            const first=String(row[0]||'').trim().toUpperCase();
            const nonempty=row.filter(c=>String(c||'').trim()).length;
            if(!first.startsWith('TABLE:')&&nonempty>=6){hdrIdx=i;break;}
          }
        }
        if(hdrIdx<0){setMsg({t:'warn',tx:'No se pudo identificar la fila de encabezados. Verifique el archivo Excel.'});return;}
        const hdrs=aoa[hdrIdx].map(c=>String(c||'').trim());
        const fh=(...pats)=>{
          let idx=hdrs.findIndex(h=>pats.some(p=>h.trim().toUpperCase()===p.toUpperCase()));
          if(idx>=0)return idx;
          idx=hdrs.findIndex(h=>{
            const n=h.toLowerCase().replace(/[\s_\-\(\)\/]/g,'');
            return pats.some(p=>n.includes(p.toLowerCase().replace(/[\s_\-\(\)\/]/g,'')));
          });
          return idx>=0?idx:null;
        };
        const iStory=fh('Story','Piso','Nivel');
        const iLabel=fh('Label','Etiqueta');
        const iC=fh('Output Case','OutputCase','Caso','Case');
        const iCT=fh('Case Type','CaseType','Tipo de Caso','TipodeCaso');
        const iSt=fh('Step Type','StepType','Step Number','StepNumber');
        const iJ=fh('Unique Name','UniqueName','Joint','Junta','Nodo');
        const iFX=fh('FX','Vux','CortanteHorizontalEnX','ShearX');
        const iFY=fh('FY','Vuy','CortanteHorizontalTransversal','ShearY');
        const iFZ=fh('FZ','Pu','CargaAxial','Axial','AxialLoad');
        const iMX=fh('MX','Mux','MomentoAlrededorDelEjeX','MomentX');
        const iMY=fh('MY','Muy','MomentoAlrededorDelEjeY','MomentY');
        if(iFX===null||iFY===null||iFZ===null||iMX===null||iMY===null){
          const faltantes=[iFX===null?'FX/Vux':'',iFY===null?'FY/Vuy':'',iFZ===null?'FZ/Pu':'',iMX===null?'MX/Mux':'',iMY===null?'MY/Muy':''].filter(Boolean);
          setMsg({t:'warn',tx:`No se encontraron: ${faltantes.join(', ')}. Headers en fila ${hdrIdx+1}: ${hdrs.filter(h=>h).join(' | ')}`});
          return;
        }
        const dataRows=aoa.slice(hdrIdx+1).filter(row=>row.some(c=>String(c||'').trim()!==''));
        const isComb=(row)=>{
          if(iCT===null)return true;
          const ct=String(row[iCT]||'').toLowerCase();
          return ct.includes('combination')||ct.includes('combo')||ct.includes('combinaci');
        };
        const combos=dataRows.filter(isComb);
        if(!combos.length){
          setMsg({t:'warn',tx:`Se leyeron ${dataRows.length} filas pero ninguna es tipo Combination. Verifique CaseType en col ${iCT!==null?iCT+1:'?'}.`});
          return;
        }
        const rows=combos.map(row=>{
          const Vux=parseFloat(row[iFX])||0;
          const Vuy=parseFloat(row[iFY])||0;
          const Pu =parseFloat(row[iFZ])||0;
          const Mux=parseFloat(row[iMX])||0;
          const Muy=parseFloat(row[iMY])||0;
          return{
            combo:iC!==null?String(row[iC]||'?'):'?',
            step: iSt!==null?String(row[iSt]||''):'',
            joint:iJ!==null?String(row[iJ]||''):iLabel!==null?String(row[iLabel]||''):'',
            story:iStory!==null?String(row[iStory]||''):'',
            Vux,Vuy,Pu,Mux,Muy,
            Vres:Math.sqrt(Vux*Vux+Vuy*Vuy),
            Mres:Math.sqrt(Mux*Mux+Muy*Muy)
          };
        });
        setXl(rows);
        setMsg({t:'info',tx:`✓ ${rows.length} combinaciones cargadas (headers en fila ${hdrIdx+1}) — FX→col${iFX+1} | FY→col${iFY+1} | FZ→col${iFZ+1} | MX→col${iMX+1} | MY→col${iMY+1}`});
      }catch(err){setMsg({t:'warn',tx:'Error al leer Excel: '+err.message});}
    };
    r.readAsArrayBuffer(file);
  };

  const findGov=()=>{
    if(!xl){setMsg({t:'warn',tx:'Primero cargue el archivo Excel'});return;}
    const sel=CASES.filter(c=>d.casos[c.id]);
    if(!sel.length){setMsg({t:'warn',tx:'No hay casos seleccionados en Apartado 1'});return;}
    const res={};
    for(const c of sel){
      let pool=[...xl],sf;
      switch(c.id){
        case'axcomp':sf=(a,b)=>b.Pu-a.Pu;break;
        case'axtens':sf=(a,b)=>a.Pu-b.Pu;break;
        case'shear':sf=(a,b)=>b.Vres-a.Vres;break;
        case'PtensV':pool=pool.filter(r=>r.Pu<0);sf=(a,b)=>(-b.Pu+b.Vres)-(-a.Pu+a.Vres);break;
        case'PcompV':pool=pool.filter(r=>r.Pu>0);sf=(a,b)=>b.Vres-a.Vres;break;
        case'M':sf=(a,b)=>b.Mres-a.Mres;break;
        case'PcompM':pool=pool.filter(r=>r.Pu>0);sf=(a,b)=>b.Mres-a.Mres;break;
        case'PtensM':pool=pool.filter(r=>r.Pu<0);sf=(a,b)=>b.Mres-a.Mres;break;
        case'PcompMV':pool=pool.filter(r=>r.Pu>0);sf=(a,b)=>(b.Mres+b.Vres)-(a.Mres+a.Vres);break;
        case'PtensMV':pool=pool.filter(r=>r.Pu<0);sf=(a,b)=>(b.Mres+b.Vres)-(a.Mres+a.Vres);break;
        case'biax':pool=pool.filter(r=>r.Pu>0);sf=(a,b)=>(Math.abs(b.Mux)*Math.abs(b.Muy))-(Math.abs(a.Mux)*Math.abs(a.Muy));break;
        default:sf=()=>0;
      }
      if(!pool.length){res[c.id]=null;continue;}
      pool.sort(sf);res[c.id]=pool[0];
    }
    setGov(res);setMsg({t:'info',tx:'✓ Combinaciones gobernantes determinadas'});
  };

  // ═══════════════════════════════════════════════════════════════
  //  buildJSON — Construye el objeto estructurado con conversiones
  //  de unidades ya aplicadas (cm→mm, cm²→mm², cm⁴→mm⁴, cm³→mm³)
  // ═══════════════════════════════════════════════════════════════
  const pf=(v)=>v?parseFloat(v):null;
  const buildJSON=()=>{
    const ancMat=ANC_SPECS.find(x=>x[0]===d.ancSpec);
    const elecMat=ELECS.find(x=>x[0]===d.electrodo);
    const sel=CASES.filter(c=>d.casos[c.id]);
    const govObj={};
    for(const c of sel){
      const g=gov?.[c.id];
      govObj[c.id]=g?{
        combo:g.combo,step:g.step||null,
        Pu_kN:  Math.round(g.Pu*100)/100,
        Mux_kNm:Math.round(g.Mux*100)/100,
        Muy_kNm:Math.round(g.Muy*100)/100,
        Vux_kN: Math.round(g.Vux*100)/100,
        Vuy_kN: Math.round(g.Vuy*100)/100,
        Vres_kN:Math.round(g.Vres*100)/100,
        Mres_kNm:Math.round(g.Mres*100)/100,
      }:null;
    }
    return {
      _version:"4.0",
      _generado:new Date().toISOString(),
      _unidades:{fuerza:"kN",momento:"kN·m",longitud:"mm",esfuerzo:"MPa",area:"mm²",inercia:"mm⁴",modulo_seccion:"mm³"},

      proyecto:{
        nombre:d.proyecto||null,
        columna_marca:d.marca||null,
        autor:d.autor||null,
        fecha:d.fecha||null,
      },

      sistema:{
        conexion:d.conexion,
        sistema:d.sistema,
        sismico:d.sismico==='si',
        sdc:d.sismico==='si'?d.sdc:null,
        sistemaR:d.sismico==='si'?d.sistemaR:null,
        estrategia:d.sismico==='si'?d.estrategia:null,
      },

      columna:{
        perfil:d.perfil||null,
        acero:d.aceroCol,
        Fy_MPa:pf(d.colFy),
        Fu_MPa:pf(d.colFu),
        d_mm:pf(d.colD),
        bf_mm:pf(d.colBf),
        tf_mm:pf(d.colTf),
        tw_mm:pf(d.colTw),
        kdes_mm:pf(d.colKdes),
        // Conversiones cm→mm (×100 para área, ×10000 para inercia, ×1000 para módulos, ×10 para radios)
        A_mm2:  pf(d.colA)  ? Math.round(pf(d.colA)*100*100)/100   : null,
        Ix_mm4: pf(d.colIx) ? Math.round(pf(d.colIx)*10000*100)/100 : null,
        Sx_mm3: pf(d.colSx) ? Math.round(pf(d.colSx)*1000*100)/100  : null,
        Zx_mm3: pf(d.colZx) ? Math.round(pf(d.colZx)*1000*100)/100  : null,
        Iy_mm4: pf(d.colIy) ? Math.round(pf(d.colIy)*10000*100)/100 : null,
        Sy_mm3: pf(d.colSy) ? Math.round(pf(d.colSy)*1000*100)/100  : null,
        Zy_mm3: pf(d.colZy) ? Math.round(pf(d.colZy)*1000*100)/100  : null,
        rx_mm:  pf(d.colRx) ? Math.round(pf(d.colRx)*10*100)/100    : null,
        ry_mm:  pf(d.colRy2)? Math.round(pf(d.colRy2)*10*100)/100   : null,
        _nota_rx_ry:"Radios de giro: dato referencial de esbeltez de columna. No usar para cálculos de placa base.",
        Ry:pf(d.colRyF),
        Rt:pf(d.colRtF),
        acabado:d.acabado,
      },

      placa:{
        material:d.bpMat,
        Fy_MPa:pf(d.bpFy),
        N_mm:pf(d.bpN),
        B_mm:pf(d.bpB),
        tp_mm:pf(d.bpTp),
        _nota_NB:(!d.bpN||!d.bpB)?"N y/o B por calcular. Redondear al múltiplo superior de 10 mm.":null,
        llave:{
          tiene:d.llave==='si',
          ancho_mm:d.llave==='si'?pf(d.llaveA):null,
          alto_embebido_mm:d.llave==='si'?pf(d.llaveH):null,
          espesor_mm:d.llave==='si'?pf(d.llaveE):null,
        },
      },

      cimentacion:{
        fc_MPa:pf(d.fc),
        soporte:d.soporte,
        pedestal_ancho_mm:pf(d.pedA),
        pedestal_largo_mm:pf(d.pedL),
        pedestal_alto_mm:pf(d.pedH),
        confinamiento:d.confin==='si',
        ca1_mm:pf(d.ca1),
        ca2_mm:pf(d.ca2),
        grout:d.grout==='si',
        grout_espesor_mm:d.grout==='si'?pf(d.groutE):null,
      },

      anclajes:{
        especificacion:d.ancSpec,
        especificacion_nombre:ancMat?ancMat[1]:d.ancSpec,
        Fy_MPa:ancMat?ancMat[2]:null,
        Fu_MPa:ancMat?ancMat[3]:null,
        tipo:d.ancTipo,
        diametro_mm:pf(d.ancD),
        numero:pf(d.ancN)?Math.round(pf(d.ancN)):null,
        hef_mm:pf(d.ancHef),
        s1_mm:pf(d.s1),
        s2_mm:pf(d.s2),
        borde_placa_mm:pf(d.ancBorde),
        refuerzo:d.refAnc==='si',
      },

      soldadura:{
        tipo:d.soldTipo,
        electrodo:d.electrodo,
        FEXX_MPa:elecMat?elecMat[2]:null,
        w_mm:pf(d.soldW),
        disposicion:d.disp,
      },

      casos_seleccionados:sel.map(c=>({
        id:c.id,
        ref:c.ref,
        nombre:c.nm,
        criterio_gobierno:c.gov,
        estados_limite:c.ds,
      })),

      combinaciones_gobernantes:govObj,

      notas:d.notas||null,
    };
  };

  // ═══════════════════════════════════════════════════════════════
  //  Funciones de exportación JSON
  // ═══════════════════════════════════════════════════════════════
  const getJsonString=()=>JSON.stringify(buildJSON(),null,2);

  const getWrappedJson=()=>{
    const json=getJsonString();
    return `INICIO_DATOS_JSON\n${json}\nFIN_DATOS_JSON`;
  };

  const handleCopy=async()=>{
    try{
      await navigator.clipboard.writeText(getWrappedJson());
      setCopyOk(true);
      setMsg({t:'info',tx:'✓ JSON copiado al portapapeles con envoltorio INICIO/FIN_DATOS_JSON — listo para pegar en el chat del Project'});
      setTimeout(()=>setCopyOk(false),3000);
    }catch(err){
      // Fallback para entornos sin clipboard API
      const ta=document.createElement('textarea');
      ta.value=getWrappedJson();
      ta.style.position='fixed';ta.style.left='-9999px';
      document.body.appendChild(ta);ta.select();
      try{document.execCommand('copy');setCopyOk(true);setMsg({t:'info',tx:'✓ JSON copiado (método alternativo)'});setTimeout(()=>setCopyOk(false),3000);}
      catch(e2){setMsg({t:'warn',tx:'No se pudo copiar. Use Vista previa y copie manualmente.'});}
      document.body.removeChild(ta);
    }
  };

  const handleDownload=()=>{
    const blob=new Blob([getWrappedJson()],{type:'application/json'});
    const url=URL.createObjectURL(blob);
    const a=document.createElement('a');
    const marca=(d.marca||'placa').replace(/[^a-zA-Z0-9_-]/g,'_');
    const fecha=(d.fecha||'').replace(/\//g,'-');
    a.href=url;a.download=`placa_base_${marca}_${fecha}.json`;
    document.body.appendChild(a);a.click();
    document.body.removeChild(a);URL.revokeObjectURL(url);
    setMsg({t:'info',tx:`✓ Archivo descargado: ${a.download}`});
  };

  const buildInputSummary=()=>{
    const cv=(v,f)=>v?(parseFloat(v)*f).toFixed(1):'—';
    return `COLUMNA: ${d.perfil||'—'}, ${d.aceroCol}, Fy=${d.colFy}MPa, Fu=${d.colFu}MPa, d=${d.colD}mm, bf=${d.colBf}mm, tf=${d.colTf}mm, tw=${d.colTw}mm, kdes=${d.colKdes}mm, A=${cv(d.colA,100)}mm², Ix=${cv(d.colIx,10000)}mm⁴, Sx=${cv(d.colSx,1000)}mm³, Zx=${cv(d.colZx,1000)}mm³, Iy=${cv(d.colIy,10000)}mm⁴, Sy=${cv(d.colSy,1000)}mm³, Zy=${cv(d.colZy,1000)}mm³, rx=${cv(d.colRx,10)}mm [referencial esbeltez], ry=${cv(d.colRy2,10)}mm [referencial esbeltez], Acabado=${d.acabado==='fit'?'Fit-to-bear':'Soldado'}${d.sismico==='si'?`, Ry=${d.colRyF}, Rt=${d.colRtF}`:''}
PLACA: ${d.bpMat} Fy=${d.bpFy}MPa, N=${d.bpN||'por calcular'}mm, B=${d.bpB||'por calcular'}mm, tp=${d.bpTp||'por calcular'}mm, Llave=${d.llave==='si'?`Sí ${d.llaveA}×${d.llaveH}mm esp.${d.llaveE}mm`:'No'}
CIMENTACIÓN: f'c=${d.fc}MPa, ${d.soporte}, pedestal ${d.pedA}×${d.pedL}mm H=${d.pedH}mm, confin=${d.confin}, ca1=${d.ca1}mm, ca2=${d.ca2}mm, grout=${d.grout==='si'?d.groutE+'mm':'No'}
ANCLAJES: ${d.ancN} ø${d.ancD}mm ${d.ancSpec}, tipo=${d.ancTipo}, hef=${d.ancHef}mm, s1=${d.s1}mm, s2=${d.s2}mm, borde=${d.ancBorde}mm, refuerzo=${d.refAnc}
SOLDADURA: ${d.soldTipo}, ${d.electrodo}, w=${d.soldW}mm, disp=${d.disp}
SISTEMA: ${d.conexion}, ${d.sistema}, sísmico=${d.sismico}${d.sismico==='si'?` SDC=${d.sdc} ${d.sistemaR} ${d.estrategia}-base`:''}`;
  };

  const secContent=(idx)=>{
    switch(idx){
    case 0: return(<>
      <div style={st.g2}>
        <Inp {...hp} id="proyecto" lb="Proyecto" tp="text" ph="Nombre del proyecto"/>
        <Inp {...hp} id="marca" lb="Columna / marca" tp="text" ph="Ej. C-12, eje B-3"/>
      </div>
      <div style={{...st.g2,marginTop:10}}>
        <Inp {...hp} id="autor" lb="Elaborado por" tp="text"/>
        <Inp {...hp} id="fecha" lb="Fecha" tp="text"/>
      </div>
      <div style={st.sep}/>
      <Rad {...hp} nm="conexion" lb="Tipo de conexión" opts={[['expuesta','Expuesta [BCDS Cap. 4]'],['embebida','Embebida [BCDS Cap. 5]']]}/>
      <div style={{marginTop:10}}><Rad {...hp} nm="sistema" lb="Sistema estructural" opts={[['gravedad','Gravedad'],['marcoMR','Marco MR'],['arriostrado','Arriostrado']]}/></div>
      {d.sistema!=='gravedad'&&<div style={{marginTop:10}}><Rad {...hp} nm="sismico" lb="Diseño sísmico" opts={[['no','No sísmico'],['si','Sísmico (AISC 341-22)']]}/></div>}
      {d.sismico==='si'&&d.sistema!=='gravedad'&&(
        <div style={{marginTop:10,padding:10,background:'var(--color-background-secondary)',borderRadius:8}}>
          <div style={st.g2}>
            <Sel {...hp} id="sdc" lb="Categoría SDC [ASCE 7 §11.6]" opts={['A','B','C','D','E','F'].map(x=>[x,'SDC '+x])}/>
            <Sel {...hp} id="sistemaR" lb="Sistema resistente sísmico" opts={SRS.map(x=>[x,x+' [AISC 341-22]'])}/>
          </div>
          <div style={{marginTop:10}}><Rad {...hp} nm="estrategia" lb="Estrategia" opts={[['fuerte','Fuerte-base [BCDS §6.4.1]'],['debil','Débil-base [BCDS §6.4.2]']]}/></div>
          <IB s="infop">AISC 341-22 §D6.4 requiere base fuerte en marcos MR, salvo diseño débil-base con anclajes dúctiles (BCDS §6.4.2).</IB>
        </div>)}
    </>);
    case 1: return(<>
      <div style={st.subh()}>2.1 — Identificación y material</div>
      <div style={st.g2}>
        <Inp {...hp} id="perfil" lb="Perfil" tp="text" ph="Ej. W25×89, HSS 15×15×1"/>
        <Sel {...hp} id="aceroCol" lb="Acero de columna [AISC Tabla 2-4]" opts={STEELS.map(([v,t])=>[v,t])} ch={handleSteel}/>
      </div>
      <div style={{...st.g2,marginTop:10}}>
        <Inp {...hp} id="colFy" lb={<>F<sub>y</sub> (MPa)</>} ph="345"/>
        <Inp {...hp} id="colFu" lb={<>F<sub>u</sub> (MPa)</>} ph="450"/>
      </div>
      <div style={st.subh()}>2.2 — Dimensiones geométricas (mm)</div>
      <div style={st.g3}>
        <Inp {...hp} id="colD" lb={<>d (mm)</>} ph="Ej. 640" stp="0.1"/>
        <Inp {...hp} id="colBf" lb={<>b<sub>f</sub> (mm)</>} ph="Ej. 254" stp="0.1"/>
        <Inp {...hp} id="colTf" lb={<>t<sub>f</sub> (mm)</>} stp="0.1"/>
      </div>
      <div style={{...st.g2,marginTop:8}}>
        <Inp {...hp} id="colTw" lb={<>t<sub>w</sub> (mm)</>} stp="0.1"/>
        <Inp {...hp} id="colKdes" lb={<>k<sub>des</sub> (mm)</>} stp="0.1" hn="Distancia cara exterior ala a inicio radio de acuerdo [Manual AISC Tabla 1-1]"/>
      </div>
      <div style={st.subh('#0F6E56')}>2.3 — Propiedades de sección (cm² · cm⁴ · cm³)</div>
      <IB>Valores del Manual AISC o software. Se convierten internamente: A→mm², I→mm⁴, S/Z→mm³.</IB>
      <div style={st.g3}><Inp {...hp} id="colA" lb={<>A (cm²)</>} stp="0.01" hn="Área bruta"/></div>
      <div style={{fontSize:11,fontWeight:500,color:'var(--color-text-secondary)',marginTop:8}}>Eje fuerte (x)</div>
      <div style={st.g3}>
        <Inp {...hp} id="colIx" lb={<>I<sub>x</sub> (cm⁴)</>} stp="0.1"/>
        <Inp {...hp} id="colSx" lb={<>S<sub>x</sub> (cm³)</>} stp="0.1"/>
        <Inp {...hp} id="colZx" lb={<>Z<sub>x</sub> (cm³)</>} stp="0.1" hn={<>Z<sub>x</sub> para M<sub>pe</sub>=R<sub>y</sub>·F<sub>y</sub>·Z<sub>x</sub> (AISC 341-22 §D6.4)</>}/>
      </div>
      <div style={{fontSize:11,fontWeight:500,color:'var(--color-text-secondary)',marginTop:8}}>Eje débil (y)</div>
      <div style={st.g3}>
        <Inp {...hp} id="colIy" lb={<>I<sub>y</sub> (cm⁴)</>} stp="0.1"/>
        <Inp {...hp} id="colSy" lb={<>S<sub>y</sub> (cm³)</>} stp="0.1"/>
        <Inp {...hp} id="colZy" lb={<>Z<sub>y</sub> (cm³)</>} stp="0.1"/>
      </div>
      <div style={{fontSize:11,fontWeight:500,color:'var(--color-text-secondary)',marginTop:8}}>Radios de giro</div>
      <div style={st.g2}>
        <Inp {...hp} id="colRx" lb={<>r<sub>x</sub> (cm) — referencial esbeltez</>} stp="0.01"/>
        <Inp {...hp} id="colRy2" lb={<>r<sub>y</sub> (cm) — referencial esbeltez</>} stp="0.01"/>
      </div>
      {d.sismico==='si'&&d.sistema!=='gravedad'&&(<>
        <div style={st.subh('#534AB7')}>2.4 — Parámetros sísmicos (AISC 341-22)</div>
        <div style={st.g2}>
          <Inp {...hp} id="colRyF" lb={<>R<sub>y</sub></>} stp="0.05" ph="1.1 A992 / 1.5 A36" hn="Factor de sobrerresistencia. AISC 341-22 Tabla A3.1"/>
          <Inp {...hp} id="colRtF" lb={<>R<sub>t</sub></>} stp="0.05" ph="1.1 A992 / 1.2 A36"/>
        </div>
        <IB s="infop">M<sub>pe</sub> = R<sub>y</sub>·F<sub>y</sub>·Z<sub>x</sub>. Capacidad esperada para verificación fuerte-base (AISC 341-22 §D6.4, BCDS §6.4.1).</IB>
      </>)}
      <div style={st.subh()}>2.5 — Acabado de la base</div>
      <Rad {...hp} nm="acabado" lb="" opts={[['fit','Fit-to-bear (fresado) [BCDS §4.5.1]'],['soldado','Soldado [AISC §M4]']]}/>
    </>);
    case 2: return(<>
      <div style={st.g2}>
        <Sel {...hp} id="bpMat" lb="Material [AISC Tabla 2-5]" opts={BP_MATS.map(([v,t])=>[v,t])} ch={handleBpMat}/>
        <Inp {...hp} id="bpFy" lb={<>F<sub>y</sub> placa (MPa)</>}/>
      </div>
      <IB>N y B se redondean al múltiplo de 10 mm superior. Dejar vacío para calcular. Relación óptima m≈n (BCDS Ec. 4-16 a 4-18).</IB>
      <div style={st.g3}>
        <Inp {...hp} id="bpN" lb="N (mm, ∥ d)" stp="10" ph="→ múltiplo 10"/>
        <Inp {...hp} id="bpB" lb="B (mm, ∥ bf)" stp="10" ph="→ múltiplo 10"/>
        <Inp {...hp} id="bpTp" lb={<>t<sub>p</sub> (mm)</>} ph="Calculado"/>
      </div>
      <div style={{marginTop:10}}><Rad {...hp} nm="llave" lb="Llave cortante [BCDS §4.3.3 / ACI §17.11]" opts={[['no','No'],['si','Sí']]}/></div>
      {d.llave==='si'&&(
        <div style={{marginTop:10,padding:10,background:'var(--color-background-secondary)',borderRadius:8}}>
          <div style={st.g3}>
            <Inp {...hp} id="llaveA" lb="Ancho (mm)"/>
            <Inp {...hp} id="llaveH" lb="Alto embebido (mm)"/>
            <Inp {...hp} id="llaveE" lb="Espesor (mm)"/>
          </div>
          <IB s="warn">Mínimo 4 anclajes. Perforación ≥25 mm a cada lado de la llave para consolidación del grout.</IB>
        </div>)}
    </>);
    case 3: return(<>
      <Rad {...hp} nm="soporte" lb="Tipo de soporte" opts={[['pedestal','Pedestal'],['zapata','Zapata'],['muro','Muro'],['losa','Losa cim.']]}/>
      <div style={{marginTop:10}}><Inp {...hp} id="fc" lb={<>f'<sub>c</sub> (MPa) [ACI §1.4]</>} mn="17" mx="70" ph="21–42"/></div>
      <div style={st.subh()}>Dimensiones del pedestal (A₂)</div>
      <div style={st.g3}>
        <Inp {...hp} id="pedA" lb="Ancho (mm)"/>
        <Inp {...hp} id="pedL" lb="Largo (mm)"/>
        <Inp {...hp} id="pedH" lb="Alto (mm)"/>
      </div>
      <div style={{marginTop:10}}><Rad {...hp} nm="confin" lb="Confinamiento [AISC Ec. J8-1/J8-2]" opts={[['si','Sí → Pp = φ·0.85f\'c·A₁·√(A₂/A₁)'],['no','No → A₂ = A₁']]}/></div>
      <div style={st.subh()}>Distancias al borde [ACI §17.7.1]</div>
      <div style={st.g2}>
        <Inp {...hp} id="ca1" lb={<>ca<sub>1</sub> (mm) — borde en dir. V<sub>u</sub></>}/>
        <Inp {...hp} id="ca2" lb={<>ca<sub>2</sub> (mm) — borde perpendicular</>}/>
      </div>
      <SvgCa/>
      <div style={{display:'flex',gap:16,justifyContent:'center',fontSize:10,color:'var(--color-text-secondary)'}}>
        <span><span style={{color:'#378ADD',fontWeight:600}}>—</span> ca₁ borde en dir. Vu</span>
        <span><span style={{color:'#D85A30',fontWeight:600}}>—</span> ca₂ borde perp.</span>
        <span><span style={{color:'#7F77DD'}}>⊕</span> Centro anclaje</span>
      </div>
      <div style={st.sep}/>
      <div style={st.g2}>
        <Rad {...hp} nm="grout" lb="Grout [BCDS §4.5.6]" opts={[['si','Sí'],['no','No']]}/>
        {d.grout==='si'&&<Inp {...hp} id="groutE" lb="Espesor grout (mm)" ph="25–50"/>}
      </div>
    </>);
    case 4: return(<>
      <div style={st.g2}>
        <Sel {...hp} id="ancSpec" lb="Especificación [BCDS Tabla 4-1]" opts={ANC_SPECS.map(([v,t])=>[v,t])}/>
        <Rad {...hp} nm="ancTipo" lb="Tipo" opts={[['vaciado','Vaciado en obra'],['post','Post-instalado (epóxico)']]}/>
      </div>
      <div style={{...st.g3,marginTop:10}}>
        <Inp {...hp} id="ancD" lb="Diámetro ø (mm)" stp="3"/>
        <Inp {...hp} id="ancN" lb="Número total (mín. 4)" mn="4" hn="Mínimo 4 por OSHA / BCDS §4.5.4"/>
        <Inp {...hp} id="ancHef" lb={<>h<sub>ef</sub> embebido (mm)</>} stp="10"/>
      </div>
      <div style={st.subh()}>Espaciamientos</div>
      <div style={st.g3}>
        <Inp {...hp} id="s1" lb={<>s<sub>1</sub> ∥ d (mm)</>} stp="5"/>
        <Inp {...hp} id="s2" lb={<>s<sub>2</sub> ∥ b<sub>f</sub> (mm)</>} stp="5"/>
        <Inp {...hp} id="ancBorde" lb="Dist. anclaje a borde placa (mm)"/>
      </div>
      <SvgS/>
      <div style={{display:'flex',gap:16,justifyContent:'center',fontSize:10,color:'var(--color-text-secondary)'}}>
        <span><span style={{color:'#1D9E75',fontWeight:600}}>—</span> s₂ ∥ bf (dir. B)</span>
        <span><span style={{color:'#7F77DD',fontWeight:600}}>—</span> s₁ ∥ d (dir. N)</span>
        <span><span style={{color:'#7F77DD'}}>⊕</span> Anclaje</span>
      </div>
      <div style={st.sep}/>
      <Rad {...hp} nm="refAnc" lb="Refuerzo de anclaje [BCDS §4.4 / ACI §17.5]" opts={[['no','No'],['si','Sí (strut-and-tie)']]}/>
    </>);
    case 5: return(<>
      <div style={{borderLeft:'3px solid #534AB7',padding:'10px 12px',marginBottom:12}}>
        <div style={{fontWeight:600,fontSize:13,marginBottom:6}}>Fuerzas últimas factorizadas y convención de signos</div>
        <div style={{fontSize:12,color:'var(--color-text-secondary)',marginBottom:8}}>Las fuerzas (Pu, Mu, Vu) corresponden a solicitaciones LRFD en la base de la columna.</div>
        <div style={{display:'grid',gridTemplateColumns:'auto 1fr',gap:'4px 12px',fontSize:12}}>
          <span style={{fontFamily:'var(--font-mono,monospace)',fontWeight:600}}>+Pu / −Pu</span><span><strong>+</strong> compresión | <strong>−</strong> tensión / uplift</span>
          <span style={{fontFamily:'var(--font-mono,monospace)',fontWeight:600}}>+Mux / −Mux</span><span>Momento eje fuerte. + tracciona anclajes lado +N</span>
          <span style={{fontFamily:'var(--font-mono,monospace)',fontWeight:600}}>+Muy / −Muy</span><span>Momento eje débil. + tracciona anclajes lado +B</span>
          <span style={{fontFamily:'var(--font-mono,monospace)',fontWeight:600}}>Vux</span><span>Cortante dir. X (∥ B). Define ref. para ca₁</span>
          <span style={{fontFamily:'var(--font-mono,monospace)',fontWeight:600}}>Vuy</span><span>Cortante dir. Y (∥ N)</span>
        </div>
        <div style={{fontSize:11,color:'var(--color-text-tertiary)',borderTop:'0.5px solid var(--color-border-tertiary)',marginTop:8,paddingTop:6,fontStyle:'italic'}}>Los valores numéricos se cargarán desde archivo Excel en el Apartado 2.</div>
      </div>
      <div style={st.subh('#534AB7')}>Caso(s) de carga crítico(s) — selección múltiple</div>
      <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:8}}>
        {CASES.map(c=>(
          <div key={c.id} onClick={()=>tc(c.id)} style={{gridColumn:c.full?'1/-1':undefined,padding:'8px 10px',borderRadius:8,cursor:'pointer',
            background:d.casos[c.id]?'#E6F1FB':'var(--color-background-secondary)',border:`1px solid ${d.casos[c.id]?'#185FA5':'var(--color-border-tertiary)'}`,position:'relative'}}>
            <div style={{display:'flex',alignItems:'center',gap:6}}>
              <div style={{width:16,height:16,borderRadius:4,border:`1.5px solid ${d.casos[c.id]?'#185FA5':'#aaa'}`,background:d.casos[c.id]?'#185FA5':'transparent',display:'flex',alignItems:'center',justifyContent:'center'}}>
                {d.casos[c.id]&&<Check size={10} color="#fff"/>}
              </div>
              <span style={{fontWeight:600,fontSize:12}}>{c.nm}</span>
            </div>
            <span style={{fontFamily:'var(--font-mono,monospace)',fontSize:11,color:'#534AB7',fontWeight:500,display:'block',marginTop:3}}>({c.gov})</span>
            <span style={{fontSize:11,color:'var(--color-text-secondary)',display:'block',marginTop:2}}>{c.ds}</span>
            <span style={{fontSize:9,color:'#185FA5',fontStyle:'italic',display:'block',marginTop:2}}>BCDS {c.ref}</span>
          </div>
        ))}
      </div>
    </>);
    case 6: return(<>
      <Rad {...hp} nm="soldTipo" lb="Tipo [AISC §J2]" opts={[['filete','Filete'],['cjp','CJP'],['pjp','PJP']]}/>
      <div style={{...st.g2,marginTop:10}}>
        <Sel {...hp} id="electrodo" lb="Electrodo [AISC Tabla J2.5]" opts={ELECS.map(([v,t])=>[v,t])}/>
        <Inp {...hp} id="soldW" lb="Filete tentativo w (mm)" hn="Mín. AISC Tabla J2.4"/>
      </div>
      <div style={{marginTop:10}}><Rad {...hp} nm="disp" lb="Disposición" opts={[['perimetro','Perímetro'],['alas','Solo alas'],['alma','Solo alma']]}/></div>
      <IB>Fit-to-bear: alma resiste cortante; alas resisten momento. Tensión pura: todo el perímetro soldado (BCDS §4.3.2).</IB>
      <div style={{marginTop:10}}>
        <label style={st.lbl}>Notas</label>
        <textarea value={d.notas} onChange={e=>u('notas',e.target.value)} style={{...st.inp,minHeight:56,resize:'vertical'}}/>
      </div>
    </>);
    default:return null;
    }
  };

  const tabs=['① Datos de entrada','② Cargas y exportación'];
  return(
    <div style={st.wrap}>
      <div style={{textAlign:'center',marginBottom:12}}>
        <div style={{fontSize:18,fontWeight:700}}>Diseño de placa base de acero</div>
        <div style={{fontSize:12,color:'var(--color-text-secondary)'}}>LRFD · SI (kN, mm, MPa)</div>
        <div style={{display:'flex',gap:6,justifyContent:'center',marginTop:6}}>
          {['BCDS 3ª Ed.','AISC 360-22','AISC 341-22','ACI 318-19'].map(n=><span key={n} style={{fontSize:9,background:'var(--color-background-secondary)',borderRadius:4,padding:'2px 6px',color:'var(--color-text-secondary)'}}>{n}</span>)}
        </div>
      </div>
      <div style={{display:'flex',gap:4,marginBottom:12}}>
        {tabs.map((t,i)=>(
          <button key={i} onClick={()=>setTab(i)} style={{flex:1,padding:'8px 4px',borderRadius:8,fontSize:12,fontWeight:tab===i?600:400,cursor:'pointer',
            border:`1px solid ${tab===i?'#185FA5':'var(--color-border-tertiary)'}`,background:tab===i?'#E6F1FB':'transparent',color:tab===i?'#185FA5':'var(--color-text-primary)'}}>{t}</button>
        ))}
      </div>
      {msg&&<div style={msg.t==='info'?st.info:st.warn}>{msg.tx}</div>}
      {tab===0&&(<>
        <div style={{display:'flex',gap:3,marginBottom:12}}>
          {secDone.map((ok,i)=>(<div key={i} style={{flex:1,height:6,borderRadius:3,background:ok?'#1D9E75':'var(--color-border-tertiary)',transition:'0.3s'}}/>))}
        </div>
        <div style={{fontSize:10,color:'var(--color-text-secondary)',textAlign:'right',marginBottom:8}}>{secDone.filter(Boolean).length}/7 secciones</div>
        {SMETA.map((s,i)=>{
          const Icon=s.ic;const isO=op===i;
          return(
            <div key={i} style={st.sec}>
              <div onClick={()=>setOp(isO?-1:i)} style={{...st.hdr,borderRadius:isO?'12px 12px 0 0':'12px'}}>
                <div style={{width:28,height:28,borderRadius:8,background:s.bg,display:'flex',alignItems:'center',justifyContent:'center'}}>
                  <Icon size={15} color={s.fg}/>
                </div>
                <div style={{flex:1}}>
                  <div style={{fontSize:14,fontWeight:600}}>{i+1}. {s.t}</div>
                  <div style={{fontSize:10,color:'var(--color-text-secondary)',fontStyle:'italic'}}>{s.r}</div>
                </div>
                <ChevronDown size={16} style={{transform:isO?'rotate(180deg)':'',transition:'0.2s'}}/>
              </div>
              {isO&&<div style={st.body}>{secContent(i)}</div>}
            </div>
          );
        })}
        <div style={{display:'flex',gap:8,marginTop:16,justifyContent:'center',flexWrap:'wrap'}}>
          <button onClick={validate} style={st.btn(true)}><span style={{display:'flex',alignItems:'center',gap:4}}><Play size={14}/>Verificar datos</span></button>
          <button onClick={()=>{setMsg(null);const sel=CASES.filter(c=>d.casos[c.id]);const sum=buildInputSummary();const caseTxt=sel.map(c=>`• ${c.ref} ${c.nm} (${c.gov})`).join('\n');const fn=typeof sendPrompt==='function'?sendPrompt:typeof window.sendPrompt==='function'?window.sendPrompt:null;if(fn){fn(`Resumen de datos de entrada para diseño de placa base:\n\n${sum}\n\nCasos seleccionados:\n${caseTxt}\n\nVerificar completitud y coherencia de los datos. Señalar campos faltantes o valores sospechosos.`);}else{setMsg({t:'warn',tx:'sendPrompt no disponible'});}}} style={st.btn(false)}>Resumen</button>
          <button onClick={()=>{if(confirm('¿Limpiar todos los campos excepto la fecha?')){setD({...INIT,fecha:d.fecha});setMsg(null);setXl(null);setGov(null);}}} style={st.btn(false)}><span style={{display:'flex',alignItems:'center',gap:4}}><Trash2 size={14}/>Limpiar</span></button>
        </div>
      </>)}
      {tab===1&&(<>
        {/* ─── Carga Excel ─── */}
        <div style={st.sec}>
          <div style={{padding:16}}>
            <div style={{fontWeight:600,fontSize:14,marginBottom:8}}>Carga de archivo Excel (ETABS)</div>
            <div style={{fontSize:12,color:'var(--color-text-secondary)',marginBottom:12}}>Suba el archivo con las reacciones de junta exportadas de ETABS (tabla "Joint Design Reactions"). Columnas esperadas: FX, FY, FZ, MX, MY, CaseType, OutputCase.</div>
            <input type="file" ref={fRef} accept=".xlsx,.xls,.csv" style={{display:'none'}} onChange={e=>{if(e.target.files[0])loadExcel(e.target.files[0]);}}/>
            <button onClick={()=>fRef.current?.click()} style={st.btn(true)}><span style={{display:'flex',alignItems:'center',gap:4}}><Upload size={14}/>Seleccionar archivo Excel</span></button>
            {xl&&<div style={{...st.info,marginTop:10}}>✓ {xl.length} filas de combinación cargadas</div>}
          </div>
        </div>
        <div style={{marginTop:8}}>
          <button onClick={findGov} style={st.btn(true)} disabled={!xl}><span style={{display:'flex',alignItems:'center',gap:4}}><Play size={14}/>Determinación de cargas para los casos seleccionados</span></button>
        </div>
        {/* ─── Tabla combinaciones gobernantes ─── */}
        {gov&&(
          <div style={{marginTop:12,overflowX:'auto'}}>
            <div style={{fontWeight:600,fontSize:14,marginBottom:8}}>Combinaciones gobernantes</div>
            <table style={{width:'100%',borderCollapse:'collapse',fontSize:11}}>
              <thead><tr style={{background:'#185FA5',color:'#fff'}}>
                {['Caso','Ref','Combinación','Pu (kN)','Mux (kN·m)','Muy (kN·m)','Vux (kN)','Vuy (kN)','Vres','Mres'].map(h=><th key={h} style={{padding:'6px 4px',textAlign:'left',fontWeight:600}}>{h}</th>)}
              </tr></thead>
              <tbody>
                {CASES.filter(c=>d.casos[c.id]).map(c=>{
                  const g=gov[c.id];
                  return(
                    <tr key={c.id} style={{borderBottom:'1px solid var(--color-border-tertiary)',background:g?'transparent':'#FAEEDA'}}>
                      <td style={{padding:'5px 4px',fontWeight:600}}>{c.nm}</td>
                      <td style={{padding:'5px 4px',fontSize:9,color:'#185FA5'}}>{c.ref}</td>
                      {g?<>
                        <td style={{padding:'5px 4px'}}>{g.combo}{g.step?' ('+g.step+')':''}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Pu.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Mux.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Muy.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Vux.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Vuy.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Vres.toFixed(2)}</td>
                        <td style={{padding:'5px 4px',fontFamily:'var(--font-mono,monospace)'}}>{g.Mres.toFixed(2)}</td>
                      </>:<td colSpan="8" style={{padding:'5px 4px',fontStyle:'italic',color:'#854F0B'}}>Sin demanda gobernante — no hay filas con el signo de Pu requerido</td>}
                    </tr>
                  );
                })}
              </tbody>
            </table>
            <div style={{fontSize:10,color:'var(--color-text-secondary)',marginTop:6}}>Convención: Pu (+) compresión, (−) tensión. Unidades: kN, kN·m.</div>
          </div>
        )}
        {/* ═══ Panel de exportación JSON ═══ */}
        {gov&&(
          <div style={{marginTop:16}}>
            <div style={{...st.sec,border:'1.5px solid #185FA5'}}>
              <div style={{padding:'12px 16px',background:'#E6F1FB',display:'flex',alignItems:'center',gap:10}}>
                <FileJson size={18} color="#185FA5"/>
                <div>
                  <div style={{fontWeight:700,fontSize:14,color:'#185FA5'}}>Exportar datos para memoria de cálculo</div>
                  <div style={{fontSize:11,color:'var(--color-text-secondary)'}}>JSON estructurado con todos los datos de Apartados 1 y 2 · Unidades SI convertidas</div>
                </div>
              </div>
              <div style={{padding:16}}>
                <div style={{display:'flex',gap:8,flexWrap:'wrap',marginBottom:12}}>
                  <button onClick={()=>setShowJson(!showJson)} style={st.btn(false)}>
                    <span style={{display:'flex',alignItems:'center',gap:4}}><Eye size={14}/>{showJson?'Ocultar':'Vista previa'}</span>
                  </button>
                  <button onClick={handleCopy} style={{...st.btn(true),background:copyOk?'#0F6E56':'#185FA5'}}>
                    <span style={{display:'flex',alignItems:'center',gap:4}}>{copyOk?<Check size={14}/>:<Copy size={14}/>}{copyOk?'Copiado ✓':'Copiar JSON'}</span>
                  </button>
                  <button onClick={handleDownload} style={{...st.btn(true),background:'#534AB7'}}>
                    <span style={{display:'flex',alignItems:'center',gap:4}}><Download size={14}/>Descargar .json</span>
                  </button>
                </div>
                <div style={{fontSize:11,color:'var(--color-text-secondary)',lineHeight:1.5,padding:'8px 10px',background:'var(--color-background-secondary)',borderRadius:6}}>
                  <strong>Siguiente paso:</strong> Pegue el JSON en el chat del Project (o suba el archivo .json). Claude ejecutará automáticamente el cálculo paso a paso (BCDS/AISC/ACI) y generará la memoria de cálculo en formato .docx.
                </div>
                {showJson&&(
                  <div style={{marginTop:10}}>
                    <pre style={{
                      background:'var(--color-background-secondary)',
                      border:'1px solid var(--color-border-tertiary)',
                      borderRadius:8,padding:12,
                      fontSize:10,lineHeight:1.4,
                      fontFamily:'var(--font-mono,monospace)',
                      maxHeight:400,overflow:'auto',
                      whiteSpace:'pre-wrap',wordBreak:'break-word',
                      color:'var(--color-text-primary)',
                    }}>
                      <code>{getJsonString()}</code>
                    </pre>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}
      </>)}
    </div>
  );
}
