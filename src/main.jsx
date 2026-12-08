import React,{useEffect,useMemo,useState} from 'react';
import {createRoot} from 'react-dom/client';
import * as XLSX from 'xlsx-js-style';
import {LayoutDashboard,PlusCircle,Table2,ChartNoAxesColumn,Target,Layers,FileSpreadsheet,Download,Upload,Search,Save,Trash2,ChevronRight,Activity,MapPin,CalendarDays,Coins,ShieldCheck,Menu} from 'lucide-react';
import './style.css';
const empty={caseNo:'',name:'',city:'Delhi',source:'Site Visit',status:'Ongoing',date:new Date().toISOString().slice(0,10),surveillance:0,enforcement:0,seizure:0,summary:'',comments:''};
const statusList=['Ongoing','Raided','Open','Closed'];
const sourceList=['Site Visit','Market Sweep','Market Survey','Enforcement','GeM Lead','Other'];
const money=n=>'$'+Number(n||0).toLocaleString('en-US',{minimumFractionDigits:0,maximumFractionDigits:2});
const roi=c=>{let spend=Number(c.surveillance||0)+Number(c.enforcement||0);return spend>0?Number(c.seizure||0)/spend:0};
const totalSpend=c=>Number(c.surveillance||0)+Number(c.enforcement||0);
const quarter=date=>{if(!date)return 'Unassigned';let m=new Date(date+'T00:00:00').getMonth();return 'Q'+(Math.floor(((m+3)%12)/3)+1)};
function App(){
 const [cases,setCases]=useState(()=>{try{return JSON.parse(localStorage.getItem('fy26-cases')||'[]')}catch{return[]}});
 const [form,setForm]=useState(empty),[active,setActive]=useState('Dashboard'),[search,setSearch]=useState(''),[edit,setEdit]=useState(null),[mobile,setMobile]=useState(false),[notice,setNotice]=useState('');
 useEffect(()=>localStorage.setItem('fy26-cases',JSON.stringify(cases)),[cases]);
 const metrics=useMemo(()=>({count:cases.length,spend:cases.reduce((a,c)=>a+totalSpend(c),0),seizure:cases.reduce((a,c)=>a+Number(c.seizure||0),0),roi:cases.reduce((a,c)=>a+totalSpend(c),0)?cases.reduce((a,c)=>a+Number(c.seizure||0),0)/cases.reduce((a,c)=>a+totalSpend(c),0):0}),[cases]);
 const filtered=cases.filter(c=>([c.caseNo,c.name,c.city,c.status,c.source].join(' ').toLowerCase().includes(search.toLowerCase())));
 const nav=[['Dashboard',LayoutDashboard],['Add Case',PlusCircle],['FY26 Cases',Table2],['Quarter-wise ROI',ChartNoAxesColumn],['Market Sweeps',Target],['All Cases',Layers]];
 function change(k,v){setForm(f=>({...f,[k]:v}))}
 function save(e){e?.preventDefault();if(!form.caseNo.trim()||!form.name.trim()){setNotice('Case number and case name are required.');return}
  let record={...form,id:edit??Date.now(),surveillance:Number(form.surveillance||0),enforcement:Number(form.enforcement||0),seizure:Number(form.seizure||0)};
  setCases(old=>edit?old.map(c=>c.id===edit?record:c):[record,...old]);setForm(empty);setEdit(null);setNotice('Saved — all views updated automatically.');setActive('All Cases');
 }
 function startEdit(c){setForm({...c});setEdit(c.id);setActive('Add Case')}
 function remove(id){if(confirm('Delete this case from all sheets?'))setCases(old=>old.filter(c=>c.id!==id))}
 async function exportBook(){
  try{
   const response=await fetch('/FY26_ROI_Template.xlsx');
   if(!response.ok)throw new Error('Original Excel template could not be loaded.');
   const template=await response.arrayBuffer();
   const wb=XLSX.read(template,{type:'array',cellStyles:true,cellDates:false});
   const getSheet=(names)=>{for(const n of names){if(wb.Sheets[n])return wb.Sheets[n]}throw new Error('Template sheet missing: '+names[0])};
   const setCell=(ws,row,col,value,styleFrom)=>{const addr=XLSX.utils.encode_cell({r:row-1,c:col-1});const old=ws[addr];const cell=typeof value==='string'&&value.startsWith('=')?{t:'n',f:value.slice(1)}:{t:typeof value==='number'?'n':'s',v:value};if(styleFrom?.s)cell.s=JSON.parse(JSON.stringify(styleFrom.s));else if(old?.s)cell.s=JSON.parse(JSON.stringify(old.s));if(value===null||value===undefined||value===''){cell.t='z';delete cell.v;}ws[addr]=cell;};
   const clearData=(ws,firstRow,lastRow,lastCol)=>{for(let r=firstRow;r<=lastRow;r++)for(let c=1;c<=lastCol;c++){const a=XLSX.utils.encode_cell({r:r-1,c:c-1});if(ws[a]){const st=ws[a].s;ws[a]={t:'z',...(st?{s:st}:{})};}}};
   const writeRows=(ws,rows,start,lastCol)=>{const ref=XLSX.utils.decode_range(ws['!ref']||'A1');const end=Math.max(ref.e.r+1,start+rows.length+4);clearData(ws,start,end,lastCol);const styleRow=start<=ref.e.r+1?start:Math.max(2,ref.e.r+1);for(let i=0;i<rows.length;i++){for(let c=1;c<=lastCol;c++){const proto=ws[XLSX.utils.encode_cell({r:styleRow-1,c:c-1})];setCell(ws,start+i,c,rows[i][c-1]??'',proto);}}ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:Math.max(end-1, start+rows.length-1),c:lastCol-1}});};
   const all= getSheet(['All ','All']);
   const allRows=cases.map((c,i)=>[i+1,c.caseNo,c.name,c.city,Number(c.surveillance||0),Number(c.enforcement||0),`=E${i+2}+F${i+2}`,Number(c.seizure||0),`=IFERROR(H${i+2}/G${i+2},0)`,c.status]);
   writeRows(all,allRows,2,10);
   const fy=getSheet(['FY26 CASES']);
   writeRows(fy,cases.map((c,i)=>[i+1,c.caseNo,c.city,c.name,c.source,c.status,roi(c),Number(c.seizure||0),c.summary,c.comments]),2,10);
   const sweeps=getSheet(['Market Sweeps']);
   const sweepCases=cases.filter(c=>/sweep|survey/i.test((c.source||'')+' '+(c.name||'')));
   writeRows(sweeps,sweepCases.map((c,i)=>[i+1,c.caseNo,c.name,c.city,c.source,c.status,Number(c.seizure||0),c.comments]),2,8);
   const qws=getSheet(['FY26-QTR WISE ','FY26-QTR WISE']);
   // The source workbook currently contains Q1-Q3 only. Add a Q4 block using the same Q3 styling.
   const hasQ4=Object.keys(qws).some(a=>a[0]!=='!'&&qws[a]?.v==='QUARTER 4');
   if(!hasQ4){
    const baseStart=24,newStart=35;
    for(let offset=0;offset<=8;offset++)for(let col=1;col<=8;col++){
     const src=XLSX.utils.encode_cell({r:baseStart-1+offset,c:col-1}),dst=XLSX.utils.encode_cell({r:newStart-1+offset,c:col-1});
     const proto=qws[src];qws[dst]=proto?.s?{t:'z',s:JSON.parse(JSON.stringify(proto.s))}:{t:'z'};
    }
    qws[XLSX.utils.encode_cell({r:newStart-1,c:5})]={t:'s',v:'QUARTER 4',...(qws['E24']?.s?{s:qws['E24'].s}:{})};
    for(let col=3;col<=8;col++){const src=XLSX.utils.encode_cell({r:24,c:col-1}),dst=XLSX.utils.encode_cell({r:newStart,c:col-1});const old=qws[src];if(old)qws[dst]={...old,v:old.v};}
    qws[XLSX.utils.encode_cell({r:newStart+7,c:3})]={t:'s',v:'Total',...(qws['C32']?.s?{s:qws['C32'].s}:{})};
    const rg=XLSX.utils.decode_range(qws['!ref']);rg.e.r=Math.max(rg.e.r,newStart+8);qws['!ref']=XLSX.utils.encode_range(rg);
   }
   // Clear only quarter data cells, preserving the original quarter headings, headers, and total-row styling.
   for(let q=1;q<=4;q++){
    const heading=Object.keys(qws).find(a=>{if(a[0]==='!')return false;const cell=qws[a];return cell?.v===`QUARTER ${q}`});
    if(!heading)continue;
    const hrow=XLSX.utils.decode_cell(heading).r+1, headerRow=hrow+1;
    let totalRow=headerRow+1;while(totalRow<=XLSX.utils.decode_range(qws['!ref']).e.r+1){let found=false;for(let c=1;c<=8;c++){if(String(qws[XLSX.utils.encode_cell({r:totalRow-1,c:c-1})]?.v||'').toLowerCase().includes('total'))found=true;}if(found)break;totalRow++;}
    const nextHead=Object.keys(qws).filter(a=>a[0]!=='!').map(a=>({a,r:XLSX.utils.decode_cell(a).r+1,v:qws[a]?.v})).filter(x=>x.v===`QUARTER ${q+1}`).sort((a,b)=>a.r-b.r)[0];
    const sectionEnd=nextHead?nextHead.r-3:XLSX.utils.decode_range(qws['!ref']).e.r+1;
    const oldSlots=Math.max(0,totalRow-headerRow-1);
    const qcases=cases.filter(c=>quarter(c.date)==='Q'+q);
    if(qcases.length>oldSlots){const extra=qcases.length-oldSlots;shiftSheetRows(qws,totalRow,extra);totalRow+=extra;}
    const slotCount=Math.max(oldSlots,qcases.length);
    for(let i=0;i<slotCount;i++){
      const r=headerRow+1+i;const c=qcases[i];
      const values=c?[i+1,c.caseNo,c.name,formatExcelDate(c.date),roi(c),Number(c.seizure||0)]:['','','','','',''];
      for(let j=0;j<6;j++){const col=j+3,addr=XLSX.utils.encode_cell({r:r-1,c:col-1}),proto=qws[addr];const cell={t:typeof values[j]==='number'?'n':'s',v:values[j]??''};if(proto?.s)cell.s=JSON.parse(JSON.stringify(proto.s));qws[addr]=cell;}
    }
    // Refresh quarter totals using the original Total row position.
    const dataFirst=headerRow+1,dataLast=headerRow+qcases.length;
    const roiSum=qcases.reduce((a,c)=>a+roi(c),0),seizureSum=qcases.reduce((a,c)=>a+Number(c.seizure||0),0);
    const roiAddr=XLSX.utils.encode_cell({r:totalRow-1,c:6}),seizAddr=XLSX.utils.encode_cell({r:totalRow-1,c:7});
    qws[roiAddr]={t:'n',f:`SUM(G${dataFirst}:G${Math.max(dataFirst,dataLast)})`,...(qws[roiAddr]?.s?{s:qws[roiAddr].s}:{})};
    qws[seizAddr]={t:'n',f:`SUM(H${dataFirst}:H${Math.max(dataFirst,dataLast)})`,...(qws[seizAddr]?.s?{s:qws[seizAddr].s}:{})};
   }
   XLSX.writeFile(wb,'FY26_ROI_Automatic_Report.xlsx',{bookType:'xlsx',cellStyles:true});
   setNotice('Exported using your original Excel format and sheet layout.');
  }catch(err){setNotice(err.message||'Excel export failed.');}
 }
 function shiftSheetRows(ws,startRow,delta){
  const cells=Object.keys(ws).filter(k=>!k.startsWith('!')).map(k=>({k,r:XLSX.utils.decode_cell(k).r,c:XLSX.utils.decode_cell(k).c})).filter(x=>x.r>=startRow-1).sort((a,b)=>b.r-a.r);
  for(const x of cells){const from=x.k,to=XLSX.utils.encode_cell({r:x.r+delta,c:x.c});ws[to]=ws[from];delete ws[from];}
  if(ws['!ref']){const rg=XLSX.utils.decode_range(ws['!ref']);rg.e.r+=delta;ws['!ref']=XLSX.utils.encode_range(rg);}
  if(ws['!merges'])ws['!merges']=ws['!merges'].map(m=>({s:{r:m.s.r>=startRow-1?m.s.r+delta:m.s.r,c:m.s.c},e:{r:m.e.r>=startRow-1?m.e.r+delta:m.e.r,c:m.e.c}}));
 }
 function formatExcelDate(date){if(!date)return '';const d=new Date(date+'T00:00:00');return `${String(d.getDate()).padStart(2,'0')}.${String(d.getMonth()+1).padStart(2,'0')}.${d.getFullYear()}`}
 function totalNum(n){return Number(n||0)}
 function importFile(e){const file=e.target.files?.[0];if(!file)return;let reader=new FileReader();reader.onload=ev=>{try{const wb=XLSX.read(ev.target.result,{type:'array'});let ws=wb.Sheets['All']||wb.Sheets['All '];if(!ws)throw Error('Workbook must contain an All sheet');let rows=XLSX.utils.sheet_to_json(ws,{defval:''});
 let qmap={};let qws=wb.Sheets['FY26-QTR WISE']||wb.Sheets['FY26-QTR WISE '];if(qws){let qr=XLSX.utils.sheet_to_json(qws,{defval:''});qr.forEach(r=>{let no=String(r['Case No.']||r['Oncase no.']||'').trim();if(no)qmap[no]={date:toISO(r['Date of Action']),seizure:Number(r['Seizure Value ($)']||0)}})}
 let parsed=rows.map((r,i)=>{let no=String(r['Oncase no.']||r['Oncase no']||r['Case No.']||'').trim(),q=qmap[no]||{};return {id:Date.now()+i,caseNo:no,name:String(r['Case Name']||r['Case Names']||''),city:String(r.City||''),source:String(r.Source||'Site Visit'),status:String(r.Status||'Ongoing'),date:toISO(r['Date of Action'])||q.date||'',surveillance:Number(r['Surveillance/site visit spend ($)']||0),enforcement:Number(r['Enforcement spend ($)']||0),seizure:Number(r['Seizure Value']||r['Seizure Value ($)']||q.seizure||0),summary:String(r['Case Summary']||''),comments:String(r['Additional Comments']||r['Additional Comments/Intelligence Gathered']||'')}}).filter(c=>c.caseNo||c.name);
 setCases(parsed);setNotice(`Imported ${parsed.length} rows from workbook; dashboard and sheets rebuilt.`);setActive('All Cases');
 }catch(err){setNotice(err.message||'Could not import workbook.')} };reader.readAsArrayBuffer(file);e.target.value=''}
 function toISO(v){if(!v)return '';if(typeof v==='number'){let d=XLSX.SSF.parse_date_code(v);return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`}let s=String(v);let m=s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);return m?`${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`:s.slice(0,10)}
 const viewTitle=active==='Dashboard'?'FY26 ROI Dashboard':active;
 return <div className="app"><aside className={mobile?'side show':'side'}><div className="brand"><div className="brandmark"><Activity/></div><div><b>FY26 ROI HUB</b><small>Case · Spend · Seizure · ROI</small></div></div><nav>{nav.map(([n,Icon])=><button className={active===n?'selected':''} key={n} onClick={()=>{setActive(n);setMobile(false)}}><Icon size={19}/>{n}</button>)}</nav><div className="side-bottom"><span className="live-dot"/> <b>Auto System</b><p>Enter once, update every view</p><p>ROI and total spend calculate live</p><p>Excel export · All sheets</p></div></aside>
 <main><header><button className="hamb" onClick={()=>setMobile(!mobile)}><Menu/></button><div><h1>{viewTitle}</h1><p>Enter case details once · every sheet stays in sync</p></div><div className="header-actions"><label className="import-btn"><Upload size={16}/> Import Excel<input type="file" accept=".xlsx,.xls" onChange={importFile}/></label><button className="export-btn" onClick={exportBook}><Download size={16}/> Export All Sheets</button></div></header>
 {notice&&<div className="notice" onClick={()=>setNotice('')}>{notice} <span>×</span></div>}
 {active==='Add Case'?<section className="formpage"><div className="formhead"><div><h2>{edit?'Edit Case':'Add Case'}</h2><p>One entry updates FY26 Cases, Quarter-wise ROI, Market Sweeps and All Cases.</p></div><span className="sync"><ShieldCheck size={16}/> Auto-linked</span></div><form onSubmit={save}><div className="fields">
 <label>Case Number *<input value={form.caseNo} onChange={e=>change('caseNo',e.target.value)} placeholder="e.g. 2026-123456" required/></label>
 <label>Case Name *<input value={form.name} onChange={e=>change('name',e.target.value)} placeholder="Enter case / entity name" required/></label>
 <label>City / Location<select value={form.city} onChange={e=>change('city',e.target.value)}>{['Delhi','Mumbai','Bangalore','Kolkata','Pune','Siliguri','Ranchi','Other'].map(x=><option>{x}</option>)}</select></label>
 <label>Source<select value={form.source} onChange={e=>change('source',e.target.value)}>{sourceList.map(x=><option>{x}</option>)}</select></label>
 <label>Status<select value={form.status} onChange={e=>change('status',e.target.value)}>{statusList.map(x=><option>{x}</option>)}</select></label>
 <label>Action Date<input type="date" value={form.date} onChange={e=>change('date',e.target.value)}/></label>
 <label>Surveillance / Site Visit Spend ($)<input type="number" min="0" step="0.01" value={form.surveillance} onChange={e=>change('surveillance',e.target.value)}/></label>
 <label>Enforcement Spend ($)<input type="number" min="0" step="0.01" value={form.enforcement} onChange={e=>change('enforcement',e.target.value)}/></label>
 <label>Seizure Value ($)<input type="number" min="0" step="0.01" value={form.seizure} onChange={e=>change('seizure',e.target.value)}/></label>
 <label className="wide">Case Summary<textarea rows="2" value={form.summary} onChange={e=>change('summary',e.target.value)}/></label><label className="wide">Additional Comments / Intelligence<textarea rows="2" value={form.comments} onChange={e=>change('comments',e.target.value)}/></label>
 </div><div className="calcbar"><div><small>Total Spend</small><strong>{money(totalSpend(form))}</strong></div><div><small>Calculated ROI</small><strong>{roi(form).toFixed(2)}x</strong></div><div><small>Formula</small><strong className="formula">Seizure ÷ Total Spend</strong></div></div><div className="formactions"><button type="button" className="ghost" onClick={()=>{setForm(empty);setEdit(null)}}>Clear</button><button className="primary"><Save size={17}/> {edit?'Update Case':'Save Case'}</button></div></form></section>
 : active==='Dashboard'?<><div className="kpis"><Kpi icon={Table2} label="Total Cases" value={metrics.count}/><Kpi icon={Coins} label="Total Spend" value={money(metrics.spend)} tint="pink"/><Kpi icon={ShieldCheck} label="Seizure Value" value={money(metrics.seizure)} tint="green"/><Kpi icon={ChartNoAxesColumn} label="Overall ROI" value={metrics.roi.toFixed(2)+'x'} tint="purple"/></div><div className="charts"><section className="panel chart"><h3><ChartNoAxesColumn/> Quarter-wise ROI</h3><div className="bars">{[1,2,3,4].map(q=>{let arr=cases.filter(c=>quarter(c.date)==='Q'+q),sp=arr.reduce((s,c)=>s+totalSpend(c),0),sv=arr.reduce((s,c)=>s+Number(c.seizure||0),0),r=sp?sv/sp:0;return <div className="barwrap"><b>{r.toFixed(2)}x</b><div className="bar" style={{height:Math.max(6,r/Math.max(metrics.roi,1)*150)}}/><span>Q{q}</span><small>{['Oct–Dec','Jan–Mar','Apr–Jun','Jul–Sep'][q-1]}</small></div>})}</div></section><section className="panel statuspanel"><h3><ShieldCheck/> Case Status</h3><div className="statusrows">{statusList.map(s=><div><span className={'dot '+s.toLowerCase()}/><span>{s}</span><b>{cases.filter(c=>c.status===s).length}</b></div>)}</div></section></div><TablePanel cases={filtered.slice(0,6)} onEdit={startEdit} onDelete={remove} title="Recent Cases" onAdd={()=>{setForm(empty);setEdit(null);setActive('Add Case')}}/></>
 : active==='Quarter-wise ROI'?<Quarter cases={cases}/>
 : active==='Market Sweeps'?<TablePanel cases={filtered.filter(c=>/sweep|survey/i.test(c.source+' '+c.name))} onEdit={startEdit} onDelete={remove} title="Market Sweeps"/>
 :<TablePanel cases={filtered} onEdit={startEdit} onDelete={remove} title={active} search={search} setSearch={setSearch} onAdd={()=>{setForm(empty);setEdit(null);setActive('Add Case')}}/>}
 <footer>FY26 ROI Hub <span>•</span> Local browser storage <span>•</span> ROI = Seizure Value ÷ Total Spend</footer></main></div>
}
function Kpi({icon:Icon,label,value,tint=''}){return <div className={'kpi '+tint}><div className="kpiicon"><Icon size={20}/></div><div><small>{label}</small><strong>{value}</strong></div></div>}
function TablePanel({cases,onEdit,onDelete,title,search,setSearch,onAdd}){return <section className="panel tablepanel"><div className="tablehead"><div><h3>{title}</h3><small>{cases.length} records · auto-synced</small></div><div className="tabletools">{setSearch&&<label className="search"><Search size={15}/><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search cases"/></label>}{onAdd&&<button className="primary small" onClick={onAdd}><PlusCircle size={15}/> Add Case</button>}</div></div><div className="tableoverflow"><table><thead><tr><th>Case No.</th><th>Case Name</th><th>City</th><th>Status</th><th>Total Spend</th><th>Seizure</th><th>ROI</th><th></th></tr></thead><tbody>{cases.map(c=><tr><td>{c.caseNo}</td><td className="case-name">{c.name}</td><td>{c.city}</td><td><span className={'pill '+c.status.toLowerCase()}>{c.status}</span></td><td>{money(totalSpend(c))}</td><td>{money(c.seizure)}</td><td><b className="roipill">{roi(c).toFixed(2)}x</b></td><td><button className="iconbtn" onClick={()=>onEdit(c)} title="Edit">✎</button><button className="iconbtn danger" onClick={()=>onDelete(c.id)} title="Delete">×</button></td></tr>)}{!cases.length&&<tr><td colSpan="8" className="empty">No cases yet. Use Add Case or import your FY26 workbook.</td></tr>}</tbody></table></div></section>}
function Quarter({cases}){return <div className="qgrid">{[1,2,3,4].map(q=>{let arr=cases.filter(c=>quarter(c.date)==='Q'+q),sp=arr.reduce((s,c)=>s+totalSpend(c),0),sv=arr.reduce((s,c)=>s+Number(c.seizure||0),0);return <section className="panel qcard"><h3>QUARTER {q}</h3><p>{['Oct – Dec','Jan – Mar','Apr – Jun','Jul – Sep'][q-1]}</p><div className="qstat"><small>ROI</small><strong>{sp?(sv/sp).toFixed(2):'0.00'}x</strong></div><div className="qstats"><div><small>Cases</small><b>{arr.length}</b></div><div><small>Spend</small><b>{money(sp)}</b></div><div><small>Seizure</small><b>{money(sv)}</b></div></div></section>})}</div>}
createRoot(document.getElementById('root')).render(<App/>);
