import React, { useEffect, useMemo, useState } from 'react';
import { LayoutDashboard, Users, Plus, Search, Download, Upload, CheckCircle2, Clock3, Building2, Menu, X, ChevronRight, ClipboardCheck, FileSpreadsheet, ShieldCheck, Sparkles, Filter, ArrowLeft, UserRound } from 'lucide-react';
import * as XLSX from 'xlsx';

const TASKS = ['Offer Letter','Appointment Letter','Reference Check','HRIS Profile','Roaster','JD','Personal File','Welcome Pack','Company ID','Orientation'];
const FIELDS = ['Emp. Number','EPF Number','Name','Designation','Date Joined','Company','SBU','Department'];
const EMPTY = () => Object.fromEntries([...FIELDS,...TASKS].map(k=>[k,TASKS.includes(k)?false:'']));
const normId = v => String(v??'').trim().replace(/\.0$/,'').replace(/^0+(?=\d)/,'');
const unique = xs => [...new Set(xs.filter(Boolean))].sort((a,b)=>a.localeCompare(b));
const readFlag = v => v===true || ['true','yes','complete','completed','1'].includes(String(v).toLowerCase());
const enrich = r => {
  const pending=TASKS.filter(k=>r[k]!=='N/A'&&!readFlag(r[k]));
  const joined=r['Date Joined']?new Date(r['Date Joined']+'T00:00:00'):null;
  const days=joined&&!Number.isNaN(joined.getTime())?Math.max(0,Math.floor((Date.now()-joined.getTime())/86400000)):'';
  return {...r,Status:pending.length?'Pending':'Complete','Pending Steps':pending.join(', '),'Days Since Joining':days,_applicable:TASKS.filter(k=>r[k]!=='N/A').length};
};
const dateText=v=>{if(!v)return '—';const d=new Date(v+'T00:00:00');return Number.isNaN(d.getTime())?String(v):d.toLocaleDateString('en-GB');};
const csvEscape=v=>'"'+String(v??'').replaceAll('"','""')+'"';
function exportCsv(rows){
  const fs=[...FIELDS,...TASKS,'Status','Pending Steps','Days Since Joining'];
  const csv=[fs.map(csvEscape).join(','),...rows.map(r=>fs.map(k=>csvEscape(r[k])).join(','))].join('\r\n');
  const a=document.createElement('a'),url=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));
  a.href=url;a.download='Metro_HR_Onboarding_Tracker.csv';a.click();URL.revokeObjectURL(url);
}
export default function App(){
  const [rows,setRows]=useState(()=>{try{return JSON.parse(localStorage.getItem('metro-onboarding-v2')||'[]').map(enrich)}catch{return []}});
  const [masterMap,setMasterMap]=useState(()=>{try{return JSON.parse(localStorage.getItem('metro-master-map-v2')||'{}')}catch{return {}}});
  const [orgStructure,setOrgStructure]=useState(()=>{try{return JSON.parse(localStorage.getItem('metro-org-structure-v2')||'[]')}catch{return []}});
  const companies=unique(orgStructure.map(x=>x.company));
  const [page,setPage]=useState('Dashboard'),[search,setSearch]=useState(''),[filter,setFilter]=useState('All'),[companyFilter,setCompanyFilter]=useState('All');
  const [modal,setModal]=useState(false),[selected,setSelected]=useState(null),[mobile,setMobile]=useState(false),[form,setForm]=useState(EMPTY),[notice,setNotice]=useState('');
  useEffect(()=>localStorage.setItem('metro-onboarding-v2',JSON.stringify(rows)),[rows]);
  useEffect(()=>localStorage.setItem('metro-master-map-v2',JSON.stringify(masterMap)),[masterMap]);
  useEffect(()=>localStorage.setItem('metro-org-structure-v2',JSON.stringify(orgStructure)),[orgStructure]);
  const data=useMemo(()=>rows.map(enrich),[rows]);
  const filtered=data.filter(r=>([r.Name,r['Emp. Number'],r['EPF Number'],r.Designation,r.Company,r.SBU,r.Department].join(' ').toLowerCase().includes(search.toLowerCase()))&&(filter==='All'||r.Status===filter)&&(companyFilter==='All'||r.Company===companyFilter));
  const done=data.filter(r=>r.Status==='Complete').length,pending=data.length-done;
  const totalSteps=data.reduce((n,r)=>n+(r._applicable||TASKS.length),0);
  const completeSteps=data.reduce((n,r)=>n+TASKS.filter(k=>r[k]==='N/A'||readFlag(r[k])).length,0);
  const progress=totalSteps?Math.round(completeSteps/totalSteps*100):0;
  const active=selected?data.find(r=>r._key===selected._key):null;
  const sbus=unique(orgStructure.filter(x=>x.company===form.Company).map(x=>x.sbu));
  const departments=unique(orgStructure.filter(x=>x.company===form.Company&&x.sbu===form.SBU).map(x=>x.department));
  function setField(k,v){setForm(o=>({...o,[k]:v,...(k==='Company'?{SBU:'',Department:''}:k==='SBU'?{Department:''}:{})}));}
  function save(e){e.preventDefault();if(!form.Name.trim())return;const next={...form,'Emp. Number':normId(form['Emp. Number']),_key:'new-'+Date.now()};setRows(old=>[...old,enrich(next)]);setForm(EMPTY());setModal(false);setPage('Employee Tracker');setNotice('Employee added successfully.');}
  function updateTask(k,v){setRows(old=>old.map(r=>r._key===active._key?enrich({...r,[k]:v}):r));}
  async function importMaster(e){
    const f=e.target.files?.[0];if(!f)return;
    try{
      const wb=XLSX.read(await f.arrayBuffer(),{type:'array',cellDates:true});
      const ws=wb.Sheets[wb.SheetNames[0]];
      const records=XLSX.utils.sheet_to_json(ws,{defval:''});
      const map={},combos=[];
      for(const r of records){
        const id=normId(r['Employee Number']);
        const Company=String(r.Company||'').trim(),SBU=String(r.SBU||'').trim(),Department=String(r.Department||'').trim();
        if(id)map[id]={Company,SBU,Department};
        if(Company)combos.push({company:Company,sbu:SBU,department:Department});
      }
      const structure=[...new Map(combos.map(x=>[[x.company,x.sbu,x.department].join('¦'),x])).values()];
      if(!Object.keys(map).length||!structure.length)throw new Error('Missing master list fields');
      setMasterMap(map);setOrgStructure(structure);
      setNotice('Employee Master List loaded: '+Object.keys(map).length.toLocaleString()+' employee IDs and '+unique(structure.map(x=>x.company)).length+' companies, '+unique(structure.map(x=>x.sbu)).length+' SBUs and '+unique(structure.map(x=>x.department)).length+' departments are ready.');
    }catch(err){setNotice('Could not read the master list. Please upload the Employee Master List workbook with Employee Number, Company, SBU and Department columns.');}
    e.target.value='';
  }
  async function importTracker(e){
    const file=e.target.files?.[0];if(!file)return;
    try{
      let parsed=[];
      if(/\.xlsx?$/i.test(file.name)){
        const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});
        const wanted=wb.SheetNames.filter(n=>/New Recruitments/i.test(n)||['Precision Composites','Qualiprint'].includes(n));
        for(const sh of wanted){for(const raw of XLSX.utils.sheet_to_json(wb.Sheets[sh],{defval:''})){
          const r=Object.fromEntries(Object.entries(raw).map(([k,v])=>[k.trim(),v]));
          const name=String(r.Name||r['Employee Name']||'').trim();if(!name||/\(R\)/i.test(name))continue;
          const id=normId(r['Emp. Number']??r.Emp_Number??r.sa??r['Employee Number']??'');
          const m=masterMap[id]||{};
          const fallback=sh==='Precision Composites'?'Precision Composites (Pvt) Ltd':sh==='Qualiprint'?'Qualiprint (Pvt) Ltd':'Metropolitan Technologies (Pvt) Ltd';
          parsed.push({...EMPTY(),...r,'Emp. Number':id,Name:name,'Date Joined':r['Date Joined'] instanceof Date?r['Date Joined'].toISOString().slice(0,10):String(r['Date Joined']||'').trim(),Company:m.Company||fallback,SBU:m.SBU||'',Department:m.Department||''});
        }}
      }else{
        const text=await file.text(),lines=text.split(/\r?\n/),headers=(lines.shift()||'').split(',');
        parsed=lines.filter(Boolean).map(line=>Object.fromEntries(headers.map((h,i)=>[h,line.split(',')[i]||''])));
      }
      const clean=parsed.map((r,i)=>({...r,_key:'import-'+i+'-'+normId(r['Emp. Number'])})).filter(r=>r.Name);
      setRows(clean.map(enrich));setSelected(null);setPage('Employee Tracker');
      setNotice('Imported '+clean.length.toLocaleString()+' employees. Records marked (R) were excluded. Company, SBU and department were matched to the master list where employee numbers were available.');
    }catch(err){setNotice('Unable to read this workbook. Please select the original onboarding tracker Excel file.');}
    e.target.value='';
  }
  return <div className="app-shell">
    <aside className={'sidebar '+(mobile?'show':'')}>
      <div className="brand"><div className="brand-mark">M</div><div><b>METROPOLITAN</b><small>PEOPLE & CULTURE</small></div><button className="close-mobile" onClick={()=>setMobile(false)}><X size={18}/></button></div>
      <div className="workspace-label">WORKSPACE</div>
      <button className={'nav-item '+(page==='Dashboard'?'active':'')} onClick={()=>{setPage('Dashboard');setSelected(null);setMobile(false)}}><LayoutDashboard size={17}/>Overview</button>
      <button className={'nav-item '+(page==='Employee Tracker'?'active':'')} onClick={()=>{setPage('Employee Tracker');setSelected(null);setMobile(false)}}><Users size={17}/>Employee tracker <span className="nav-count">{data.length.toLocaleString()}</span></button>
      <div className="sidebar-bottom"><div className="secure-note"><ShieldCheck size={17}/><div><b>HR workspace</b><small>Local preview environment</small></div></div><div className="profile"><div className="avatar">HR</div><div><b>HR Administrator</b><small>People Operations</small></div></div></div>
    </aside>
    <main className="main-area">
      <header className="topbar"><button className="menu-btn" onClick={()=>setMobile(true)}><Menu/></button><div className="breadcrumb">Metropolitan <span>/</span> {active?'Employee profile':page}</div><div className="top-right"><span className="preview-pill"><i/> LIVE PREVIEW</span><div className="avatar">HR</div></div></header>
      <div className="content">
        <div className="welcome-banner"><div className="welcome-copy"><div className="eyebrow"><Sparkles size={13}/> PEOPLE OPERATIONS</div><h1>{active?active.Name:page==='Dashboard'?'A better start begins here.':page}</h1><p>{active?'Employee onboarding profile and progress.':page==='Dashboard'?'A smarter, clearer view of every new employee journey.':'Track employee details and onboarding milestones in one place.'}</p></div><div className="banner-art"><div className="art-orbit orbit-one"/><div className="art-orbit orbit-two"/><div className="art-card"><Users size={25}/><b>{data.length.toLocaleString()}</b><small>EMPLOYEE JOURNEYS</small></div></div></div>
        {notice&&<div className="notice"><span>{notice}</span><button onClick={()=>setNotice('')}><X size={14}/></button></div>}
        {!active&&page==='Dashboard'&&<>
          <section className="stats-grid">
            <Stat icon={<Users/>} label="Employees tracked" value={data.length.toLocaleString()} note="Across all onboarding lists" tone="blue"/>
            <Stat icon={<Clock3/>} label="In progress" value={pending.toLocaleString()} note="Have outstanding requirements" tone="amber"/>
            <Stat icon={<CheckCircle2/>} label="Completed" value={done.toLocaleString()} note="All applicable steps complete" tone="green"/>
            <Stat icon={<ClipboardCheck/>} label="Overall completion" value={progress+'%'} note="Checklist items completed" tone="violet"/>
          </section>
          <section className="dashboard-grid">
            <div className="panel recent-panel"><div className="panel-heading"><div><span className="section-kicker">LATEST ACTIVITY</span><h2>Recent onboarding records</h2><p>Your latest employee records at a glance.</p></div><button className="text-link" onClick={()=>setPage('Employee Tracker')}>View all <ChevronRight size={15}/></button></div><EmployeeTable rows={data.slice(-7).reverse()} onOpen={setSelected}/></div>
            <div className="panel progress-panel"><div className="panel-heading"><div><span className="section-kicker">TEAM PROGRESS</span><h2>Onboarding health</h2><p>Current checklist completion.</p></div></div><div className="progress-ring" style={{'--progress':progress+'%'}}><div><b>{progress}%</b><small>COMPLETED</small></div></div><div className="progress-legend"><span><i className="green-dot"/>Completed <b>{done}</b></span><span><i className="amber-dot"/>In progress <b>{pending}</b></span></div><div className="master-note"><Building2 size={17}/><div><b>Organisation structure connected</b><small>{companies.length} companies · {unique(orgStructure.map(x=>x.sbu)).length} SBUs · {unique(orgStructure.map(x=>x.department)).length} departments from the master list.</small></div></div></div>
          </section>
          {(!data.length||!orgStructure.length)&&<div className="setup-note"><FileSpreadsheet size={17}/><div><b>First-time setup</b><small>Import your Employee Master List first, then import the SENALI - HR onboarding tracker. Your files are processed in this browser.</small></div><label className="secondary upload-btn">Import master list<input type="file" accept=".xlsx,.xls" onChange={importMaster}/></label><label className="secondary upload-btn">Import tracker<input type="file" accept=".xlsx,.xls,.csv" onChange={importTracker}/></label></div>}
          <div className="quick-actions"><div><div className="quick-icon"><UserRound size={19}/></div><div><b>Ready for a new joiner?</b><small>Add an employee and select their organisation details.</small></div></div><button className="primary" onClick={()=>{setForm(EMPTY());setModal(true)}}><Plus size={16}/> Add employee</button></div>
        </>}
        {!active&&page==='Employee Tracker'&&<section className="panel tracker-panel"><div className="panel-heading tracker-heading"><div><span className="section-kicker">EMPLOYEE DIRECTORY</span><h2>Onboarding tracker</h2><p>{data.length.toLocaleString()} employee records · 10 onboarding milestones</p></div><div className="panel-actions"><label className="secondary upload-btn"><FileSpreadsheet size={15}/> Import master list<input type="file" accept=".xlsx,.xls" onChange={importMaster}/></label><label className="secondary upload-btn"><Upload size={15}/> Import tracker<input type="file" accept=".xlsx,.xls,.csv" onChange={importTracker}/></label><button className="secondary" onClick={()=>exportCsv(data)}><Download size={15}/> Export CSV</button><button className="primary" onClick={()=>{setForm(EMPTY());setModal(true)}}><Plus size={16}/> Add employee</button></div></div><div className="toolbar"><div className="search"><Search size={16}/><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search name, employee no., company or department..."/></div><div className="filters"><select value={companyFilter} onChange={e=>setCompanyFilter(e.target.value)}><option value="All">All companies</option>{companies.map(c=><option key={c}>{c}</option>)}</select><select value={filter} onChange={e=>setFilter(e.target.value)}><option>All</option><option>Pending</option><option>Complete</option></select><span className="result-count"><Filter size={13}/>{filtered.length.toLocaleString()} results</span></div></div><EmployeeTable rows={filtered} onOpen={setSelected}/></section>}
        {active&&<section className="panel detail-panel"><button className="back-link" onClick={()=>setSelected(null)}><ArrowLeft size={15}/> Back to tracker</button><div className="employee-hero"><div className="person-avatar">{active.Name?.slice(0,1)||'E'}</div><div className="person-title"><span className="section-kicker">EMPLOYEE PROFILE</span><h2>{active.Name}</h2><p>{active.Designation||'Designation not specified'} · Employee No. {active['Emp. Number']||'—'}</p></div><Status value={active.Status}/></div><div className="record-meta"><Meta label="Company" value={active.Company}/><Meta label="SBU" value={active.SBU}/><Meta label="Department" value={active.Department}/><Meta label="Date joined" value={dateText(active['Date Joined'])}/></div><div className="checklist-head"><div><span className="section-kicker">ONBOARDING JOURNEY</span><h2>Checklist milestones</h2><p>Update each requirement as it is completed.</p></div><span className="milestone-count">{TASKS.filter(k=>active[k]==='N/A'||readFlag(active[k])).length} / {TASKS.length} complete</span></div><div className="checklist">{TASKS.map((k,i)=><div className="check-row" key={k}><div className="check-name"><span className={'step-number '+(active[k]==='N/A'?'na':readFlag(active[k])?'done':'')}>{readFlag(active[k])?<CheckCircle2 size={15}/>:String(i+1).padStart(2,'0')}</span><b>{k}</b></div><select className="step-select" value={active[k]==='N/A'?'N/A':readFlag(active[k])?'Complete':'Pending'} onChange={e=>updateTask(k,e.target.value==='Complete'?true:e.target.value==='Pending'?false:'N/A')}><option>Pending</option><option>Complete</option><option>N/A</option></select></div>)}</div><div className="computed"><div><small>Current status</small><b>{active.Status}</b></div><div><small>Outstanding steps</small><b>{active['Pending Steps']||'None'}</b></div><div><small>Days since joining</small><b>{active['Days Since Joining']||'—'}</b></div></div></section>}
        <footer><span>METROPOLITAN</span> PEOPLE & CULTURE <i/> HR ONBOARDING · INTERNAL PREVIEW</footer>
      </div>
    </main>
    {modal&&<div className="backdrop" onMouseDown={e=>e.target===e.currentTarget&&setModal(false)}><form className="modal" onSubmit={save}><div className="modal-title"><div><span className="section-kicker">NEW JOINER DETAILS</span><h2>Add employee</h2><p>Complete the employee information and organisation placement.</p></div><button type="button" className="icon-only" onClick={()=>setModal(false)}><X/></button></div><div className="form-section-title"><UserRound size={15}/> Personal & employment details</div><div className="form-grid">{FIELDS.slice(0,5).map(k=><label key={k}>{k}{k==='Date Joined'?<input type="date" value={form[k]} onChange={e=>setField(k,e.target.value)}/>:<input required={k==='Name'} value={form[k]} onChange={e=>setField(k,k==='Emp. Number'?normId(e.target.value):e.target.value)} placeholder={'Enter '+k.toLowerCase()}/>}</label>)}</div><div className="form-section-title org-title"><Building2 size={15}/> Organisation placement</div><div className="form-grid org-fields"><label>Company<select required value={form.Company} onChange={e=>setField('Company',e.target.value)}><option value="">Select company</option>{companies.map(v=><option key={v}>{v}</option>)}</select></label><label>SBU<select required disabled={!form.Company} value={form.SBU} onChange={e=>setField('SBU',e.target.value)}><option value="">Select SBU</option>{sbus.map(v=><option key={v}>{v}</option>)}</select></label><label>Department<select required disabled={!form.SBU} value={form.Department} onChange={e=>setField('Department',e.target.value)}><option value="">Select department</option>{departments.map(v=><option key={v}>{v}</option>)}</select></label></div><div className="modal-foot"><button type="button" className="secondary" onClick={()=>setModal(false)}>Cancel</button><button className="primary" type="submit"><Plus size={15}/> Save employee</button></div></form></div>}
  </div>;
}
function Stat({icon,label,value,note,tone}){return <div className="stat-card"><div className={'stat-icon '+tone}>{icon}</div><div className="stat-label">{label}</div><div className="stat-value">{value}</div><div className="stat-note">{note}</div></div>}
function Status({value}){return <span className={'status '+(value==='Complete'?'complete':'pending')}><i/>{value}</span>}
function Meta({label,value}){return <div><small>{label}</small><b>{value||'—'}</b></div>}
function EmployeeTable({rows,onOpen}){return <div className="table-scroll"><table><thead><tr><th>EMPLOYEE</th><th>COMPANY / SBU</th><th>DEPARTMENT</th><th>DATE JOINED</th><th>PROGRESS</th><th>STATUS</th><th/></tr></thead><tbody>{rows.map((r,i)=>{const pct=Math.round(TASKS.filter(k=>r[k]==='N/A'||readFlag(r[k])).length/TASKS.length*100);return <tr key={r._key||String(r['Emp. Number'])+'-'+i} onClick={()=>onOpen(r)}><td><div className="table-person"><span>{r.Name?.slice(0,1)||'E'}</span><div><b>{r.Name||'—'}</b><small>{r.Designation||'—'} · {r['Emp. Number']||'No ID'}</small></div></div></td><td>{r.Company||'—'}<small>{r.SBU||'SBU not mapped'}</small></td><td>{r.Department||'—'}</td><td>{dateText(r['Date Joined'])}</td><td><div className="mini-progress"><span><i style={{width:pct+'%'}}/></span><small>{pct}%</small></div></td><td><Status value={r.Status}/></td><td><ChevronRight size={16}/></td></tr>})}{!rows.length&&<tr><td colSpan="7" className="empty">No matching employee records found.</td></tr>}</tbody></table></div>}
