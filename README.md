# OpsWRQ
Work Request 

<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PUMA ENERGY PNG - Operations Work Order Management</title>
<style>
*{box-sizing:border-box} body{font-family:Arial,sans-serif;margin:0;background:#eef2f7}
header{background:#c8102e;color:#fff;padding:14px 16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;position:sticky;top:0;z-index:10}
header b{font-size:20px} header b span{color:#ffcc00}
.topbtn{background:#fff;border:none;padding:9px 14px;border-radius:20px;font-weight:bold;cursor:pointer}
.wrap{max-width:950px;margin:auto;padding:14px}
.box{background:#fff;padding:16px;border-radius:12px;margin-bottom:14px;box-shadow:0 1px 5px rgba(0,0,0,.08)}
h2{margin:0 0 8px} h3{margin:16px 0 6px;border-bottom:2px solid #c8102e;padding-bottom:4px}
label{font-size:12px;font-weight:bold;display:block;margin:10px 0 3px} input,select,textarea{width:100%;padding:11px;border:1px solid #ccc;border-radius:8px;font-size:14px}
input[readonly]{background:#f1f5f9;font-weight:bold;border:2px solid #c8102e}
.row{display:grid;grid-template-columns:1fr 1fr;gap:10px} .row3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px}
.btn{padding:12px 14px;border:none;border-radius:8px;font-weight:bold;cursor:pointer;font-size:14px} .green{background:#16a34a;color:#fff} .blue{background:#2563eb;color:#fff} .dark{background:#111;color:#fff} .yellow{background:#ffcc00} .red{background:#c8102e;color:#fff} .grey{background:#e5e7eb}
.badge{padding:4px 10px;border-radius:20px;font-size:12px;font-weight:bold} .open{background:#fee2e2;color:#991b1b} .progress{background:#fef9c3;color:#854d0e} .closed{background:#dcfce7;color:#166534} .pending{background:#dbeafe;color:#1e40af}
.report{border:1px solid #ddd;border-radius:10px;padding:12px;margin-bottom:10px}
.report img{width:100%;max-height:200px;object-fit:cover;border-radius:8px;margin-top:8px}
.preview{border:2px solid #111;padding:16px;border-radius:8px;background:#fff}
.auto-note{background:#fef9c3;border:1px solid #facc15;padding:8px 10px;border-radius:8px;font-size:12px;font-weight:bold}
.stats{display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:10px;margin-bottom:12px}
.stat{background:#fff;padding:12px;border-radius:10px;text-align:center;box-shadow:0 1px 5px rgba(0,0,0,.08)} .stat b{font-size:22px;color:#c8102e} .stat span{font-size:12px;color:#666;display:block}
.photo-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px}
.photo-slot{border:2px dashed #c8102e;border-radius:12px;padding:10px;text-align:center;background:#fff7f7;position:relative}
.photo-slot img{width:100%;max-height:160px;object-fit:cover;border-radius:8px;display:none;margin-top:8px}
.add-photo-btn{width:100%;padding:13px;border:2px dashed #16a34a;background:#f0fdf4;color:#166534;border-radius:12px;font-weight:bold;font-size:15px;cursor:pointer;margin-top:10px}
@media(max-width:700px){.row,.row3,.photo-grid,.stats{grid-template-columns:1fr 1fr}}
@media print{ header,.noPrint{display:none!important} body{background:#fff} .wrap{max-width:100%} .box{box-shadow:none} #historyTab,#formTab{display:none!important} #printArea{display:block!important} }
#printArea{display:none}
</style>
</head>
<body>
<header><div><b>PUMA <span>ENERGY PNG</span></b><br><small>Operations Work Order Management</small></div>
<div><button class="topbtn" onclick="showTab('form')">+ New Work Order</button> <button class="topbtn" onclick="showTab('history')">📋 History (<span id="count">0</span>)</button> <button class="topbtn" onclick="exportExcel()">📊 Export Excel</button> <button class="topbtn" onclick="window.print()">🖨️ Print</button></div>
</header>

<div class="wrap">

<!-- STATS -->
<div class="stats noPrint">
<div class="stat"><b id="sTotal">0</b><span>Total Work Orders</span></div>
<div class="stat"><b id="sOpen">0</b><span>Open</span></div>
<div class="stat"><b id="sProg">0</b><span>In Progress</span></div>
<div class="stat"><b id="sClosed">0</b><span>Completed</span></div>
</div>

<!-- FORM TAB : WORK ORDER REQUEST -->
<div id="formTab">
<div class="box">
<h2>📝 Work Order Request</h2>
<p style="color:#666;font-size:13px">PUMA ENERGY PNG LIMITED — Operations</p>
<div class="auto-note">🔢 AUTO NUMBERING ON — Work Order No is generated automatically. Data is saved — will NOT disappear on refresh.</div>

<div class="row3">
<div><label>Work Order No (Auto)</label><input id="woNo" readonly></div>
<div><label>Date Raised</label><input id="date" type="date"></div>
<div><label>Required By Date</label><input id="dueDate" type="date"></div>
</div>

<div class="row">
<div><label>Site Name *</label><input id="site" placeholder="e.g. Timbur, Kokopo, Rabaul..."></div>
<div><label>Location / Area</label><input id="loc" placeholder="e.g. Tank Farm, Pump Bay, Office"></div>
</div>

<div class="row">
<div><label>Requested By *</label><input id="requestedBy" placeholder="Your name"></div>
<div><label>Department</label><select id="dept"><option>Operations</option><option>Maintenance</option><option>HSE</option><option>Engineering</option><option>Logistics</option><option>Other</option></select></div>
</div>

<div class="row">
<div><label>Equipment / Asset</label><input id="equipment" placeholder="e.g. Pump 2, Dispenser 1, Generator"></div>
<div><label>Priority</label><select id="priority"><option>🟢 Low</option><option selected>🟡 Medium</option><option>🟠 High</option><option>🔴 Urgent / Critical</option></select></div>
</div>

<h3>Source of Hazard</h3>
<label>Select Source *</label>
<select id="source">
<option value="">-- Select Source of Hazard --</option>
<option>1. PM Inspections</option>
<option>2. Shutdown and Startup</option>
<option>3. Planned Inspection</option>
<option>4. Critical Inspections</option>
<option>5. Office Inspections</option>
<option>6. Unsafe Practice</option>
<option>7. Unsafe Condition</option>
</select>

<label>Hazard / Problem Found *</label>
<textarea id="problem" rows="3" placeholder="What is the hazard / problem? e.g. Fuel leak at pump 2, guard missing..."></textarea>

<label>Work Required / Description of Work *</label>
<textarea id="workReq" rows="3" placeholder="What work needs to be done? e.g. Replace hose, repair guard, isolate and test..."></textarea>

<div class="row">
<div><label>Assigned To</label><input id="assignedTo" placeholder="Technician / Contractor"></div>
<div><label>Status</label><select id="status"><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option></select></div>
</div>

<h3>Photo Evidence</h3>
<p style="font-size:13px;color:#666;margin:0">Tap to take photo, tap ➕ to add more.</p>
<div id="photoGrid" class="photo-grid"></div>
<button type="button" class="add-photo-btn" onclick="addPhotoSlot()">➕ Add Another Photo</button>
<div id="photoCount" style="font-size:12px;color:#666;margin-top:6px">Photos: 0</div>

<h3>Completion / Remarks</h3>
<textarea id="remarks" rows="2" placeholder="Work done, parts used, verification..."></textarea>

<div style="display:flex;gap:8px;margin-top:16px;flex-wrap:wrap">
<button class="btn green" style="flex:1" onclick="saveWO()">✅ Save Work Order</button>
<button class="btn blue" onclick="previewWO()">👁️ Preview</button>
<button class="btn yellow" onclick="clearForm()">Clear</button>
</div>
<div id="msg"></div>
</div>
<div id="previewBox" class="box" style="display:none"></div>
</div>

<!-- HISTORY TAB -->
<div id="historyTab" style="display:none">
<div class="box">
<h2>📋 Work Order History</h2>
<div class="row">
<div><input id="search" placeholder="🔍 Search by WO No, site, hazard..." oninput="renderList()"></div>
<div><select id="filterSource" onchange="renderList()"><option value="">All Sources of Hazard</option><option>1. PM Inspections</option><option>2. Shutdown and Startup</option><option>3. Planned Inspection</option><option>4. Critical Inspections</option><option>5. Office Inspections</option><option>6. Unsafe Practice</option><option>7. Unsafe Condition</option></select></div>
</div>
<div class="row">
<div><select id="filterStatus" onchange="renderList()"><option value="">All Status</option><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option></select></div>
<div style="display:flex;gap:8px"><button class="btn green" style="flex:1" onclick="exportExcel()">📊 Export Excel (CSV)</button><button class="btn dark" onclick="window.print()">🖨️ Print List</button></div>
</div>
<div id="list" style="margin-top:12px"></div>
<button class="btn red" onclick="clearAll()">🗑️ Delete All Work Orders</button>
</div>
</div>

<div id="printArea"></div>
</div>

<script>
let orders = JSON.parse(localStorage.getItem('puma_work_orders')||'[]');
let photos=[]; let photoSlotCount=0;
document.getElementById('date').valueAsDate=new Date();
let d=new Date(); d.setDate(d.getDate()+7); document.getElementById('dueDate').valueAsDate=d;

// --- AUTO NUMBER WO-2026-001 ---
function getCounter(){
  let c=JSON.parse(localStorage.getItem('puma_wo_counter')||'null');
  if(!c) c={n:orders.length, year:new Date().getFullYear()};
  if(c.year!==new Date().getFullYear()) c={n:0, year:new Date().getFullYear()};
  return c;
}
function pad(n){return String(n).padStart(3,'0');}
function genNext(){ const c=getCounter(); document.getElementById('woNo').value='WO-'+new Date().getFullYear()+'-'+pad(c.n+1); }
function commit(){ let c=getCounter(); c.n+=1; c.year=new Date().getFullYear(); localStorage.setItem('puma_wo_counter',JSON.stringify(c)); }
genNext();

// --- PHOTOS ---
function addPhotoSlot(){
  photoSlotCount++; const idx=photoSlotCount-1; photos[idx]='';
  const div=document.createElement('div'); div.className='photo-slot'; div.id='slot-'+idx;
  div.innerHTML=`<div style="font-weight:bold;color:#c8102e;font-size:12px">📷 Photo ${photoSlotCount}</div><input type="file" accept="image/*" capture="environment" onchange="onPhoto(event,${idx})"><img id="preview-${idx}"><button type="button" class="btn red" style="padding:6px;margin-top:6px" onclick="removeSlot(${idx})">Remove</button>`;
  document.getElementById('photoGrid').appendChild(div); updateCount();
}
function onPhoto(e,idx){ const f=e.target.files[0]; if(!f) return; const r=new FileReader(); r.onload=()=>{photos[idx]=r.result; const im=document.getElementById('preview-'+idx); im.src=r.result; im.style.display='block'; updateCount();}; r.readAsDataURL(f); }
function removeSlot(idx){ const el=document.getElementById('slot-'+idx); if(el) el.remove(); photos[idx]=null; updateCount(); }
function updateCount(){ document.getElementById('photoCount').textContent='Photos: '+photos.filter(p=>p).length; }
function resetPhotos(){ document.getElementById('photoGrid').innerHTML=''; photos=[]; photoSlotCount=0; addPhotoSlot(); }
addPhotoSlot();

function showTab(t){ document.getElementById('formTab').style.display=t==='form'?'block':'none'; document.getElementById('historyTab').style.display=t==='history'?'block':'none'; if(t==='history') renderList(); window.scrollTo(0,0); }

function collect(){
  const clean=[]; for(let i=0;i<photos.length;i++) if(photos[i]) clean.push({src:photos[i]});
  return {
    id:Date.now(), woNo:document.getElementById('woNo').value, date:document.getElementById('date').value, dueDate:document.getElementById('dueDate').value,
    site:document.getElementById('site').value, loc:document.getElementById('loc').value, requestedBy:document.getElementById('requestedBy').value, dept:document.getElementById('dept').value,
    equipment:document.getElementById('equipment').value, priority:document.getElementById('priority').value, source:document.getElementById('source').value,
    problem:document.getElementById('problem').value, workReq:document.getElementById('workReq').value, assignedTo:document.getElementById('assignedTo').value, status:document.getElementById('status').value,
    remarks:document.getElementById('remarks').value, photos:clean
  };
}
function saveWO(){
  const r=collect();
  if(!r.site||!r.problem||!r.workReq||!r.source){ document.getElementById('msg').innerHTML='<p style="color:red">Fill Site, Source of Hazard, Problem and Work Required</p>'; return; }
  orders.unshift(r); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); commit();
  document.getElementById('msg').innerHTML='<p style="color:green">✅ Saved! '+r.woNo+'</p>';
  document.getElementById('site').value=''; document.getElementById('problem').value=''; document.getElementById('workReq').value=''; document.getElementById('remarks').value=''; resetPhotos(); genNext(); renderList(); setTimeout(()=>showTab('history'),600);
}
function getFiltered(){
  const q=(document.getElementById('search')?.value||'').toLowerCase(); const fs=document.getElementById('filterSource')?.value||''; const fst=document.getElementById('filterStatus')?.value||'';
  return orders.filter(o=>(o.site+o.woNo+o.problem+o.source+o.equipment).toLowerCase().includes(q) && (!fs||o.source===fs) && (!fst||o.status===fst));
}
function renderList(){
  document.getElementById('count').textContent=orders.length;
  document.getElementById('sTotal').textContent=orders.length;
  document.getElementById('sOpen').textContent=orders.filter(o=>o.status==='OPEN').length;
  document.getElementById('sProg').textContent=orders.filter(o=>o.status==='IN PROGRESS'||o.status==='PENDING PARTS').length;
  document.getElementById('sClosed').textContent=orders.filter(o=>o.status==='COMPLETED'||o.status==='CLOSED').length;
  const list=getFiltered();
  document.getElementById('list').innerHTML=list.map(o=>{
    const cls=o.status==='OPEN'?'open':o.status==='CLOSED'||o.status==='COMPLETED'?'closed':o.status==='PENDING PARTS'?'pending':'progress';
    return `<div class="report"><b>${o.woNo}</b> | <span class="badge ${cls}">${o.status}</span> | ${o.priority}<br><b>Site:</b> ${o.site} - ${o.loc} | <b>Date:</b> ${o.date} | <b>Due:</b> ${o.dueDate}<br><b>Source:</b> ${o.source}<br><b>Hazard:</b> ${o.problem}<br><b>Work:</b> ${o.workReq}<br><b>Assigned:</b> ${o.assignedTo||'-'} | <b>By:</b> ${o.requestedBy}<br>${o.photos?.map(p=>`<img src="${p.src}">`).join('')||''}
    <div style="display:flex;gap:6px;margin-top:8px;flex-wrap:wrap" class="noPrint">
      <button class="btn blue" style="padding:8px 10px" onclick="viewWO(${o.id})">View / Print PDF</button>
      <button class="btn dark" style="padding:8px 10px" onclick="printSingle(${o.id})">🖨️ Print This</button>
      <button class="btn yellow" style="padding:8px 10px" onclick="editWO(${o.id})">✏️ Edit</button>
      <button class="btn red" style="padding:8px 10px" onclick="deleteWO(${o.id})">Delete</button>
      <select onchange="changeStatus(${o.id}, this.value)" style="width:auto;padding:8px"><option>Change Status</option><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option></select>
    </div></div>`;
  }).join('')||'<p>No work orders yet. Create one.</p>';
}
function changeStatus(id,val){ if(val==='Change Status') return; const o=orders.find(x=>x.id===id); if(o){o.status=val; localStorage.setItem('puma_work_orders',JSON.stringify(orders)); renderList();} }
function deleteWO(id){ if(!confirm('Delete this work order?')) return; orders=orders.filter(x=>x.id!==id); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); renderList(); }
function clearAll(){ if(!confirm('Delete ALL? This resets numbers too.')) return; orders=[]; localStorage.removeItem('puma_work_orders'); localStorage.removeItem('puma_wo_counter'); renderList(); genNext(); }
function clearForm(){ ['site','loc','requestedBy','equipment','problem','workReq','assignedTo','remarks'].forEach(id=>document.getElementById(id).value=''); document.getElementById('msg').innerHTML=''; resetPhotos(); genNext(); }
function editWO(id){ const o=orders.find(x=>x.id===id); if(!o) return; orders=orders.filter(x=>x.id!==id); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); showTab('form'); document.getElementById('woNo').value=o.woNo; document.getElementById('date').value=o.date; document.getElementById('dueDate').value=o.dueDate; document.getElementById('site').value=o.site; document.getElementById('loc').value=o.loc; document.getElementById('requestedBy').value=o.requestedBy; document.getElementById('dept').value=o.dept; document.getElementById('equipment').value=o.equipment; document.getElementById('priority').value=o.priority; document.getElementById('source').value=o.source; document.getElementById('problem').value=o.problem; document.getElementById('workReq').value=o.workReq; document.getElementById('assignedTo').value=o.assignedTo; document.getElementById('status').value=o.status; document.getElementById('remarks').value=o.remarks; document.getElementById('msg').innerHTML='<p style="color:orange">Editing '+o.woNo+' — Save to update. Note: number will stay same if you save now (counter will NOT increase twice — next number is already set).</p>'; window.scrollTo(0,0); }

function buildPrintHTML(o){
  return `<div class="preview"><div style="text-align:center"><div style="color:#c8102e;font-size:26px;font-weight:bold">PUMA <span style="color:#111">ENERGY PNG</span></div><div style="font-size:12px;letter-spacing:2px">PUMA ENERGY PNG LIMITED — OPERATIONS</div></div><h3 style="text-align:center">WORK ORDER REQUEST</h3>
  <table style="width:100%;font-size:14px;border-collapse:collapse" border="1" cellpadding="6"><tr><td><b>Work Order No:</b> ${o.woNo}</td><td><b>Date Raised:</b> ${o.date}</td></tr><tr><td><b>Site:</b> ${o.site}</td><td><b>Location:</b> ${o.loc}</td></tr><tr><td><b>Requested By:</b> ${o.requestedBy}</td><td><b>Dept:</b> ${o.dept}</td></tr><tr><td><b>Equipment:</b> ${o.equipment}</td><td><b>Priority:</b> ${o.priority}</td></tr><tr><td><b>Due Date:</b> ${o.dueDate}</td><td><b>Status:</b> ${o.status}</td></tr><tr><td colspan="2"><b>Source of Hazard:</b> ${o.source}</td></tr></table>
  <h3>Hazard / Problem</h3><p>${o.problem}</p><h3>Work Required</h3><p style="white-space:pre-line">${o.workReq}</p><h3>Assigned To</h3><p>${o.assignedTo||'-'}</p><h3>Photos</h3>${o.photos?.map(p=>`<img src="${p.src}" style="width:100%;max-height:300px;object-fit:cover;margin-bottom:8px">`).join('')||'No photo'}<h3>Completion / Remarks</h3><p>${o.remarks||'-'}</p><br><br><p>Requested By: ____________________ &nbsp;&nbsp; Supervisor: ____________________ &nbsp;&nbsp; Date: __________</p></div>`;
}
function viewWO(id){ const o=orders.find(x=>x.id===id); if(!o) return; document.getElementById('previewBox').innerHTML=buildPrintHTML(o)+'<button class="btn dark noPrint" onclick="window.print()">🖨️ Print / Save as PDF</button>'; document.getElementById('previewBox').style.display='block'; showTab('form'); window.scrollTo(0,document.getElementById('previewBox').offsetTop); }
function previewWO(){ const o=collect(); document.getElementById('previewBox').innerHTML=buildPrintHTML(o)+'<button class="btn dark noPrint" onclick="window.print()">🖨️ Print / Save as PDF</button>'; document.getElementById('previewBox').style.display='block'; window.scrollTo(0,document.getElementById('previewBox').offsetTop); }
function printSingle(id){ const o=orders.find(x=>x.id===id); if(!o) return; document.getElementById('printArea').innerHTML=buildPrintHTML(o); document.getElementById('printArea').style.display='block'; window.print(); setTimeout(()=>{document.getElementById('printArea').style.display='none';},500); }

// --- EXPORT EXCEL (CSV opens in Excel) ---
function exportExcel(){
  const list=getFiltered().length?getFiltered():orders;
  if(!list.length){ alert('No work orders to export'); return; }
  let csv='Work Order No,Date Raised,Due Date,Site,Location,Requested By,Department,Equipment,Priority,Source of Hazard,Hazard / Problem,Work Required,Assigned To,Status,Remarks,Photos Count\n';
  list.forEach(o=>{
    const esc=v=>'"'+String(v||'').replace(/"/g,'""').replace(/\n/g,' ')+'"';
    csv+=[o.woNo,o.date,o.dueDate,o.site,o.loc,o.requestedBy,o.dept,o.equipment,o.priority,o.source,o.problem,o.workReq,o.assignedTo,o.status,o.remarks,(o.photos||[]).length].map(esc).join(',')+'\n';
  });
  const blob=new Blob(['\ufeff'+csv],{type:'text/csv'}); const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download='PUMA_Work_Orders_'+new Date().toISOString().slice(0,10)+'.csv'; a.click();
}
renderList();
</script>
</body>
</html>
