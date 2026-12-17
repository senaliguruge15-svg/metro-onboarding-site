import React, { useEffect, useMemo, useState } from 'react';
import { LayoutDashboard, Users, Plus, Search, Download, Upload, CheckCircle2, Clock3, Building2, Menu, X, ChevronRight, ClipboardCheck, FileSpreadsheet, ShieldCheck } from 'lucide-react';
import ORG from './data/org-structure.json';
import * as XLSX from 'xlsx';

const TASKS = ['Offer Letter','Appointment Letter','Reference Check','HRIS Profile','Roaster','JD','Personal File','Welcome Pack','Company ID','Orientation'];
const BASE_FIELDS = ['Emp. Number','EPF Number','Name','Designation','Date Joined','Company','SBU','Department'];
const emptyForm = () => Object.fromEntries([...BASE_FIELDS,...TASKS].map(k => [k, TASKS.includes(k) ? false : '']));
const unique = values => [...new Set(values)].sort((a,b) => a.localeCompare(b));
const normId = value => String(value ?? '').trim().replace(/\\.0$/,'').replace(/^0+(?=\\d)/,'');
const companies = unique(ORG.map(x => x.company));
const readFlag = v => v === true || ['true','yes','complete','completed','1'].includes(String(v).toLowerCase());
const enrich = r => {
  const pending = TASKS.filter(k => r[k] !== 'N/A' && !readFlag(r[k]));
  const applicable = TASKS.filter(k => r[k] !== 'N/A');
  const joined = r['Date Joined'] ? new Date(r['Date Joined'] + 'T00:00:00') : null;
  const days = joined && !Number.isNaN(joined.getTime()) ? Math.max(0, Math.floor((Date.now() - joined.getTime()) / 86400000)) : '';
  return {...r, Status: pending.length ? 'Pending' : 'Complete', 'Pending Steps': pending.join(', '), 'Days Since Joining': days, _applicable: applicable.length};
};
const dateText = v => v ? new Date(v + 'T00:00:00').toLocaleDateString('en-GB') : '—';
const csvEscape = v => '"' + String(v ?? '').replaceAll('"','""') + '"';
function exportCsv(rows) {
  const fields = [...BASE_FIELDS,...TASKS,'Status','Pending Steps','Days Since Joining'];
  const csv = [fields.map(csvEscape).join(','),...rows.map(r => fields.map(f => csvEscape(r[f])).join(','))].join('\r\n');
  const a = document.createElement('a'); const url = URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));
  a.href=url; a.download='Metro_HR_Onboarding_Tracker.csv'; a.click(); URL.revokeObjectURL(url);
}
function parseCsv(text) {
  const out=[]; let row=[], cell='', quoted=false;
  for(let i=0;i<text.length;i++){const c=text[i]; if(c==='"' && quoted && text[i+1]==='"'){cell+='"';i++} else if(c==='"'){quoted=!quoted} else if(c===','&&!quoted){row.push(cell);cell=''} else if((c==='\n'||c==='\r')&&!quoted){if(c==='\r'&&text[i+1]==='\n')i++;row.push(cell);if(row.some(x=>x.trim()))out.push(row);row=[];cell=''} else cell+=c;}
  row.push(cell); if(row.some(x=>x.trim()))out.push(row);
  const headers=(out.shift()||[]).map(x=>x.trim());
  return out.map(cells=>Object.fromEntries(headers.map((h,i)=>[h,(cells[i]||'').trim()])));
}
export default function App(){
  const [rows,setRows]=useState(()=>{try{return JSON.parse(localStorage.getItem('metro-onboarding-v1')||'[]').map(enrich)}catch{return []}});
  const [page,setPage]=useState('Dashboard'), [search,setSearch]=useState(''), [filter,setFilter]=useState('All');
  const [modal,setModal]=useState(false), [selected,setSelected]=useState(null), [mobile,setMobile]=useState(false), [form,setForm]=useState(emptyForm);
  const [notice,setNotice]=useState('');
  const [masterMap,setMasterMap]=useState(()=>{try{return JSON.parse(localStorage.getItem('metro-master-map')||'{}')}catch{return {}}});
  useEffect(()=>localStorage.setItem('metro-master-map',JSON.stringify(masterMap)),[masterMap]);
  useEffect(()=>localStorage.setItem('metro-onboarding-v1',JSON.stringify(rows)),[rows]);
  const data=useMemo(()=>rows.map(enrich),[rows]);
  const filtered=data.filter(r=>([r.Name,r['Emp. Number'],r['EPF Number'],r.Designation,r.Company,r.SBU,r.Department].join(' ').toLowerCase().includes(search.toLowerCase()))&&(filter==='All'||r.Status===filter));
  const done=data.filter(r=>r.Status==='Complete').length, pending=data.length-done;
  const applicable=data.reduce((n,r)=>n+(r._applicable||TASKS.length),0);
  const completedTasks=data.reduce((n,r)=>n+TASKS.filter(k=>r[k]==='N/A'||readFlag(r[k])).length,0);
  const active=selected?data.find(r=>r['Emp. Number']===selected['Emp. Number'] && r.Name===selected.Name):null;
  const sbus=unique(ORG.filter(x=>x.company===form.Company).map(x=>x.sbu));
  const departments=unique(ORG.filter(x=>x.company===form.Company&&x.sbu===form.SBU).map(x=>x.department));
  function setField(key,value){setForm(old=>({...old,[key]:value,...(key==='Company'?{SBU:'',Department:''}:key==='SBU'?{Department:''}:{})}));}
  function save(e){e.preventDefault();if(!form.Name.trim())return;setRows(old=>[...old,enrich(form)]);setForm(emptyForm());setModal(false);setPage('Employee Tracker');setNotice('Employee added to this browser preview.');}
  function updateTask(key,value){setRows(old=>old.map(r=>r['Emp. Number']===active['Emp. Number']&&r.Name===active.Name?enrich({...r,[key]:value}):r));}
  async function importMasterFile(e){const file=e.target.files?.[0];if(!file)return;try{const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});const ws=wb.Sheets[wb.SheetNames[0]];const records=XLSX.utils.sheet_to_json(ws,{defval:''});const map={};for(const r of records){const id=normId(r['Employee Number']);if(id)map[id]={Company:String(r.Company||'').trim(),SBU:String(r.SBU||'').trim(),Department:String(r.Department||'').trim()};}if(!Object.keys(map).length)throw new Error('Employee Number column not found');setMasterMap(map);setNotice('Master list loaded: '+Object.keys(map).length+' employee records available for validation and organisation details.');}catch{setNotice('Could not read the master list. Please upload the Employee Master List Excel workbook.');}e.target.value='';}
  async function importFile(e){const file=e.target.files?.[0];if(!file)return;try{let parsed=[];if(/\\.xlsx?$/i.test(file.name)){const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});const wanted=wb.SheetNames.filter(n=>/New Recruitments/i.test(n)||['Precision Composites','Qualiprint'].includes(n));for(const name of wanted){const items=XLSX.utils.sheet_to_json(wb.Sheets[name],{defval:''});for(const r of items){const emp=normId(r['Emp. Number']??r['Emp_Number']??r['Employee Number']??r.sa??'');parsed.push({...r,'Emp. Number':emp});}}}else parsed=parseCsv(await file.text());const accepted=parsed.map(r=>Object.fromEntries(Object.entries(r).map(([k,v])=>[k.trim(),v]))).filter(r=>!String(r.Name||r['Employee Name']||'').includes('(R)')).filter(r=>!Object.keys(masterMap).length||!!masterMap[normId(r['Emp. Number']||r['Emp_Number']||r['Employee Number']||'')]).map(r=>{const id=normId(r['Emp. Number']||r['Emp_Number']||r['Employee Number']||'');const master=masterMap[id]||{};const joined=r['Date Joined'];const dateJoined=joined instanceof Date?joined.toISOString().slice(0,10):String(joined||'').trim();const x={...emptyForm(),...r,Name:r.Name||r['Employee Name']||'', 'Emp. Number':id, 'Date Joined':dateJoined,Company:master.Company||r.Company||'Metropolitan Technologies (Pvt) Ltd',SBU:master.SBU||r.SBU||'',Department:master.Department||r.Department||''};TASKS.forEach(k=>{if(typeof x[k]==='string')x[k]=x[k].toUpperCase()==='N/A'?'N/A':readFlag(x[k]);});return enrich(x)}).filter(r=>r.Name);setRows(accepted);setNotice('Imported '+accepted.length+' tracker rows. (R) records were excluded.'+(Object.keys(masterMap).length?' Employees not found in the master list were also excluded.':' Upload the master list first to validate employees and populate company, SBU and department.'));}catch{setNotice('Could not read this tracker. Upload the onboarding tracker Excel workbook or a UTF-8 CSV export.');}e.target.value='';}
  return <div className="shell">
    <aside className={'sidebar '+(mobile?'show':'')}>
      <div className="brand"><div className="brand-mark">M</div><div><b>METROPOLITAN</b><small>HR ONBOARDING</small></div><button className="close-mobile" onClick={()=>setMobile(false)}><X size={18}/></button></div>
      <div className="nav-label">WORKSPACE</div>
      <button className={'nav '+(page==='Dashboard'?'active':'')} onClick={()=>{setPage('Dashboard');setSelected(null);setMobile(false)}}><LayoutDashboard size={17}/>Dashboard</button>
      <button className={'nav '+(page==='Employee Tracker'?'active':'')} onClick={()=>{setPage('Employee Tracker');setSelected(null);setMobile(false)}}><Users size={17}/>Employee Tracker</button>
      <div className="side-note"><ShieldCheck size={17}/><div><b>HR preview</b><small>Browser-local prototype</small></div></div>
      <div className="profile"><div className="avatar">HR</div><div><b>HR Administrator</b><small>Preview mode</small></div></div>
    </aside>
    <main className="main">
      <header className="topbar"><button className="menu-btn" onClick={()=>setMobile(true)}><Menu/></button><div className="breadcrumb">Metro HR <span>/</span> {page}</div><div className="top-right"><span className="demo-tag">PREVIEW</span><div className="avatar">HR</div></div></header>
      <div className="content">
        <div className="heading"><div><div className="eyebrow">PEOPLE OPERATIONS</div><h1>{active?active.Name:page}</h1><p>{active?'Review employee details and update onboarding checklist progress.':page==='Dashboard'?'A clear overview of new employee onboarding progress.':'Manage recruitment records and onboarding requirements.'}</p></div><div className="heading-actions">{active&&<button className="secondary" onClick={()=>setSelected(null)}>Back to tracker</button>}<button className="primary" onClick={()=>{setForm(emptyForm());setModal(true)}}><Plus size={16}/> Add employee</button></div></div>
        {notice&&<div className="notice" onClick={()=>setNotice('')}>{notice}<button aria-label="Dismiss"><X size={14}/></button></div>}
        {!active&&page==='Dashboard'&&<>
          <section className="stats">
            <Stat icon={<Users/>} label="Employees tracked" value={data.length} note="Records in this browser" tone="blue"/>
            <Stat icon={<Clock3/>} label="Pending onboarding" value={pending} note="Outstanding checklist items" tone="amber"/>
            <Stat icon={<CheckCircle2/>} label="Completed onboarding" value={done} note="All applicable items complete" tone="green"/>
            <Stat icon={<ClipboardCheck/>} label="Checklist completion" value={applicable?Math.round(completedTasks/(data.length*TASKS.length)*100)+'%':'0%'} note="Completed or not applicable" tone="purple"/>
          </section>
          <section className="dashboard-grid">
            <div className="panel"><div className="panel-head"><div><h2>Recent onboarding records</h2><p>Latest records currently loaded</p></div><button className="link-btn" onClick={()=>setPage('Employee Tracker')}>View tracker <ChevronRight size={14}/></button></div><EmployeeTable rows={data.slice(-5).reverse()} onOpen={setSelected}/></div>
            <div className="panel progress-panel"><div className="panel-head"><div><h2>Onboarding status</h2><p>Current tracker summary</p></div></div><div className="donut-wrap"><div className="donut" style={{'--progress':(data.length?done/data.length*100:0)+'%'}}><div><b>{data.length?Math.round(done/data.length*100):0}%</b><small>Complete</small></div></div></div><div className="legend"><span><i className="green-dot"></i>Complete <b>{done}</b></span><span><i className="amber-dot"></i>Pending <b>{pending}</b></span></div><div className="tip"><Building2 size={16}/><span>Company, SBU and Department dropdowns use the employee master structure (73 combinations).</span></div></div>
          </section>
          {!data.length&&<div className="empty-state"><FileSpreadsheet size={30}/><h3>Your tracker is ready</h3><p>Import a CSV export of your onboarding tracker, or add your first employee.</p><label className="secondary upload-btn"><Upload size={15}/> Import Tracker (Excel/CSV)<input type="file" accept=".xlsx,.xls,.csv" onChange={importFile}/></label><label className="secondary upload-btn"><FileSpreadsheet size={15}/> Import Master List<input type="file" accept=".xlsx,.xls" onChange={importMasterFile}/></label></div>}
        </>}
        {!active&&page==='Employee Tracker'&&<section className="panel"><div className="panel-head"><div><h2>Employee onboarding tracker</h2><p>{data.length} records · 10 onboarding checklist items</p></div><div className="panel-actions"><label className="secondary upload-btn"><Upload size={15}/> Import Tracker (Excel/CSV)<input type="file" accept=".xlsx,.xls,.csv" onChange={importFile}/></label><label className="secondary upload-btn"><FileSpreadsheet size={15}/> Import Master List<input type="file" accept=".xlsx,.xls" onChange={importMasterFile}/></label><button className="secondary" onClick={()=>exportCsv(data)}><Download size={15}/> Export CSV</button></div></div><div className="toolbar"><div className="search"><Search size={16}/><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search employee, number, company or department..."/></div><select className="filter" value={filter} onChange={e=>setFilter(e.target.value)}><option>All</option><option>Pending</option><option>Complete</option></select></div><EmployeeTable rows={filtered} onOpen={setSelected}/></section>}
        {active&&<section className="panel detail-panel"><div className="record-summary"><div className="person-icon">{active.Name?.slice(0,1)||'E'}</div><div><h2>{active.Name}</h2><p>{active.Designation||'—'} · Employee No. {active['Emp. Number']||'—'}</p></div><Status value={active.Status}/></div><div className="record-meta"><div><small>Company</small><b>{active.Company||'—'}</b></div><div><small>SBU</small><b>{active.SBU||'—'}</b></div><div><small>Department</small><b>{active.Department||'—'}</b></div><div><small>Date Joined</small><b>{dateText(active['Date Joined'])}</b></div></div><div className="checklist-head"><div><h2>Onboarding checklist</h2><p>Update each item as the requirement is completed.</p></div><span>{TASKS.filter(k=>active[k]==='N/A'||readFlag(active[k])).length} / {TASKS.length} complete</span></div><div className="checklist">{TASKS.map(k=><div className="check-row" key={k}><div className="check-name"><span className={'check-icon '+(active[k]==='N/A'?'na':readFlag(active[k])?'done':'')}>{active[k]==='N/A'?'—':readFlag(active[k])?<CheckCircle2 size={16}/>:<Clock3 size={16}/>}</span><b>{k}</b></div><select className="step-select" value={active[k]==='N/A'?'N/A':readFlag(active[k])?'Complete':'Pending'} onChange={e=>updateTask(k,e.target.value==='Complete'?true:e.target.value==='Pending'?false:'N/A')}><option>Pending</option><option>Complete</option><option>N/A</option></select></div>)}</div><div className="computed"><div><small>Calculated status</small><b>{active.Status}</b></div><div><small>Pending steps</small><b>{active['Pending Steps']||'None'}</b></div><div><small>Days since joining</small><b>{active['Days Since Joining']||'—'}</b></div></div></section>}
        <footer>METROPOLITAN HR ONBOARDING <span>•</span> Prototype <span>•</span> Data saved in this browser only</footer>
      </div>
    </main>
    {modal&&<div className="backdrop" onMouseDown={e=>e.target===e.currentTarget&&setModal(false)}><form className="modal" onSubmit={save}><div className="modal-title"><div><h2>Add employee</h2><p>Enter the minimum details required for onboarding tracking.</p></div><button type="button" className="icon-only" onClick={()=>setModal(false)}><X/></button></div><div className="form-grid">{BASE_FIELDS.map(k=><label key={k}>{k}{k==='Date Joined'?<input type="date" value={form[k]} onChange={e=>setField(k,e.target.value)}/>:k==='Company'?<select required value={form.Company} onChange={e=>setField(k,e.target.value)}><option value="">Select company</option>{companies.map(v=><option key={v}>{v}</option>)}</select>:k==='SBU'?<select required disabled={!form.Company} value={form.SBU} onChange={e=>setField(k,e.target.value)}><option value="">Select SBU</option>{sbus.map(v=><option key={v}>{v}</option>)}</select>:k==='Department'?<select required disabled={!form.SBU} value={form.Department} onChange={e=>setField(k,e.target.value)}><option value="">Select department</option>{departments.map(v=><option key={v}>{v}</option>)}</select>:<input required={k==='Name'} value={form[k]} onChange={e=>setField(k,e.target.value)} placeholder={'Enter '+k.toLowerCase()}/>}</label>)}</div><div className="modal-foot"><button type="button" className="secondary" onClick={()=>setModal(false)}>Cancel</button><button className="primary" type="submit"><Plus size={15}/> Save employee</button></div></form></div>}
  </div>;
}
function Stat({icon,label,value,note,tone}){return <div className="stat"><div className={'stat-icon '+tone}>{icon}</div><div className="stat-label">{label}</div><div className="stat-value">{value}</div><div className="stat-note">{note}</div></div>}
function Status({value}){return <span className={'status '+(value==='Complete'?'complete':'pending')}>{value}</span>}
function EmployeeTable({rows,onOpen}){return <div className="table-scroll"><table><thead><tr><th>EMP. NUMBER</th><th>EMPLOYEE</th><th>COMPANY / SBU</th><th>DEPARTMENT</th><th>DATE JOINED</th><th>STATUS</th><th></th></tr></thead><tbody>{rows.map((r,i)=><tr key={String(r['Emp. Number'])+'-'+i} onClick={()=>onOpen(r)}><td>{r['Emp. Number']||'—'}</td><td><b>{r.Name||'—'}</b><small>{r.Designation||'—'}</small></td><td>{r.Company||'—'}<small>{r.SBU||'—'}</small></td><td>{r.Department||'—'}</td><td>{dateText(r['Date Joined'])}</td><td><Status value={r.Status}/></td><td><ChevronRight size={16}/></td></tr>)}{!rows.length&&<tr><td colSpan="7" className="empty">No employee records loaded yet. Import a CSV or add an employee.</td></tr>}</tbody></table></div>}
