// ===== TEA SENSE — SALES INTELLIGENCE DASHBOARD v2.0 =====
const DB_KEY='teasense_db_v2';
function getDB(){try{return JSON.parse(localStorage.getItem(DB_KEY))||initDB();}catch{return initDB();}}
function saveDB(db){localStorage.setItem(DB_KEY,JSON.stringify(db));}
function initDB(){return{dailySales:[],distRetailBills:[],ssBills:[],distStocks:[],ssStocks:[],payments:[],schemes:[],skuMap:[],uploadLog:[]};}

// LOGO
window.addEventListener('DOMContentLoaded',()=>{
  const logo=document.getElementById('sidebarLogo');
  if(logo&&typeof LOGO_B64!=='undefined')logo.src=LOGO_B64;
  document.getElementById('todayDate').textContent=new Date().toLocaleDateString('en-IN',{weekday:'short',year:'numeric',month:'short',day:'numeric'});
  populateFilterDropdowns();renderDashboard();renderSKUMap();
});

// NAV
const pageTitles={dashboard:'Overview Dashboard',upload:'Upload Data',schemes:'Schemes & Pricing','sku-map':'SKU Mapping',sales:'Sales Dashboard',verify:'Sales Verification',billing:'SS → Distributor Billing',stock:'Stock Audit',payments:'Payment Tracking',backup:'Backup & Export'};
function showPage(name){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(a=>a.classList.remove('active'));
  const pg=document.getElementById('page-'+name);if(pg)pg.classList.add('active');
  const nav=document.querySelector('[data-page="'+name+'"]');if(nav)nav.classList.add('active');
  document.getElementById('pageTitle').textContent=pageTitles[name]||name;
  document.getElementById('sidebar').classList.remove('open');
  if(name==='dashboard')renderDashboard();
  if(name==='sales'){populateFilterDropdowns();renderSales();}
  if(name==='payments')renderPayments();
  if(name==='billing')renderBilling();
  if(name==='schemes')renderSchemes();
  if(name==='sku-map')renderSKUMap();
  if(name==='backup')renderUploadHistory();
  if(name==='verify'||name==='stock')populateFilterDropdowns();
}
document.querySelectorAll('.nav-item').forEach(a=>{a.addEventListener('click',e=>{e.preventDefault();showPage(a.dataset.page);});});
document.getElementById('menuToggle').addEventListener('click',()=>{document.getElementById('sidebar').classList.toggle('open');});

// CHARTS
let chartInstances={};
function destroyChart(id){if(chartInstances[id]){chartInstances[id].destroy();delete chartInstances[id];}}
const CC=['#E8732A','#F5A05A','#5C3D1E','#8B5E3C','#B0956F','#4CAF50','#1565C0','#9C27B0','#00838F','#E53935'];

// SKU RESOLUTION
function normSKU(s){return String(s).toLowerCase().replace(/[\s\-_.]/g,'');}
function resolveSKU(raw,db){
  if(!raw)return raw;
  const n=normSKU(raw);
  for(const m of(db.skuMap||[])){
    if(normSKU(m.masterSKU)===n)return m.masterSKU;
    for(const a of(m.aliases||[]))if(normSKU(a)===n)return m.masterSKU;
  }
  return raw;
}
function getProductForSKU(master,db){const m=(db.skuMap||[]).find(x=>x.masterSKU===master);return m?m.product:master;}

// UPLOAD
let pendingUpload=null;
function dragOver(e,id){e.preventDefault();document.getElementById(id).classList.add('drag-over');}
function dragLeave(id){document.getElementById(id).classList.remove('drag-over');}
function dropFile(e,id,type){e.preventDefault();dragLeave(id);processUploadedFile(e.dataTransfer.files[0],id,type);}
function handleFile(input,id,type){processUploadedFile(input.files[0],id,type);}
function processUploadedFile(file,dzId,type){
  if(!file)return;
  const ext=file.name.split('.').pop().toLowerCase();
  const dz=document.getElementById(dzId);
  dz.classList.add('uploaded');dz.querySelector('.dz-icon').textContent='✅';dz.querySelector('p').textContent=file.name;
  if(ext==='pdf'){showToast('PDF uploaded — use Excel/CSV for auto-import');logUpload(type,file.name,0);return;}
  const reader=new FileReader();
  reader.onload=e=>{
    try{
      const wb=XLSX.read(e.target.result,{type:'binary',cellDates:true});
      const ws=wb.Sheets[wb.SheetNames[0]];
      const data=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
      if(data.length<2){showToast('File appears empty');return;}
      const headers=data[0].map(h=>String(h).trim());
      pendingUpload={type,file:file.name,headers,rows:data.slice(1)};
      showMapper(type,headers);
    }catch(err){showToast('Could not read file: '+err.message);}
  };
  reader.readAsBinaryString(file);
}

// MAPPER
const FIELD_DEFS={
  daily_sale:[{key:'date',label:'Date',r:1},{key:'so',label:'SO Name',r:1},{key:'asm',label:'ASM',r:0},{key:'rsm',label:'RSM',r:0},{key:'state',label:'State',r:0},{key:'dist',label:'Distributor',r:0},{key:'sku',label:'SKU/Product',r:1},{key:'product',label:'Product (if separate)',r:0},{key:'kgs',label:'Qty (Kgs)',r:1},{key:'amount',label:'Amount (₹)',r:1},{key:'retailer',label:'Retailer',r:0}],
  dist_retail:[{key:'date',label:'Bill Date',r:1},{key:'dist',label:'Distributor',r:1},{key:'retailer',label:'Retailer',r:0},{key:'sku',label:'SKU',r:1},{key:'kgs',label:'Qty (Kgs)',r:1},{key:'amount',label:'Amount (₹)',r:1},{key:'billNo',label:'Bill No.',r:0}],
  ss_dist:[{key:'date',label:'Bill Date',r:1},{key:'ss',label:'Super Stockist',r:1},{key:'dist',label:'Distributor',r:1},{key:'sku',label:'SKU',r:1},{key:'kgs',label:'Qty (Kgs)',r:1},{key:'amount',label:'Amount (₹)',r:1},{key:'billNo',label:'Bill No.',r:0}],
  stock:[{key:'date',label:'Stock Date',r:0},{key:'entity',label:'Dist/SS Name',r:0},{key:'sku',label:'SKU',r:1},{key:'kgs',label:'Qty (Kgs)',r:1}],
};
const MK='teasense_mappings';
function getSavedMappings(){try{return JSON.parse(localStorage.getItem(MK))||{};}catch{return{};}}
function saveMappingForType(type,m){const all=getSavedMappings();all[type]=m;localStorage.setItem(MK,JSON.stringify(all));}
function nn(s){return String(s).toLowerCase().replace(/[\s\-_]/g,'');}
function showMapper(type,headers){
  const defs=FIELD_DEFS[type]||[];const saved=getSavedMappings()[type]||{};
  const grid=document.getElementById('mapperGrid');
  document.getElementById('mapperFileName').textContent=pendingUpload.file;
  grid.innerHTML='';
  defs.forEach(f=>{
    const div=document.createElement('div');div.className='map-row';
    div.innerHTML='<label>'+f.label+(f.r?' *':'')+'</label><select id="map_'+f.key+'"><option value="">— skip —</option>'+headers.map((h,i)=>'<option value="'+i+'"'+(saved[f.key]==i?' selected':'')+'>'+h+'</option>').join('')+'</select>';
    if(saved[f.key]===undefined){const auto=headers.findIndex(h=>nn(h).includes(nn(f.key))||nn(f.label).includes(nn(h)));if(auto>=0)div.querySelector('select').value=auto;}
    grid.appendChild(div);
  });
  document.getElementById('mapperPanel').classList.remove('hidden');
  document.getElementById('mapperPanel').scrollIntoView({behavior:'smooth'});
}
function closeMapper(){document.getElementById('mapperPanel').classList.add('hidden');pendingUpload=null;}
function saveMapping(){
  if(!pendingUpload)return;
  const defs=FIELD_DEFS[pendingUpload.type]||[];const mapping={};
  defs.forEach(f=>{const sel=document.getElementById('map_'+f.key);if(sel&&sel.value!=='')mapping[f.key]=parseInt(sel.value);});
  const missing=defs.filter(f=>f.r&&mapping[f.key]===undefined).map(f=>f.label);
  if(missing.length){showToast('Map required: '+missing.join(', '));return;}
  saveMappingForType(pendingUpload.type,mapping);
  importData(pendingUpload.type,pendingUpload.rows,mapping,pendingUpload.file);
  closeMapper();
}
function importData(type,rows,mapping,filename){
  const db=getDB();let count=0;
  const stType=document.getElementById('stockTypeSelect')?.value||'dist';
  const stDate=document.getElementById('stockDate1')?.value||'';
  const stEntity=document.getElementById('stockEntity1')?.value||'';
  rows.forEach(row=>{
    if(row.every(c=>c===''||c===null||c===undefined))return;
    const rec={};Object.entries(mapping).forEach(([key,idx])=>{rec[key]=row[idx]!==undefined?row[idx]:'';});
    rec.kgs=parseFloat(rec.kgs)||0;rec.amount=parseFloat(rec.amount)||0;
    rec.date=normalizeDate(rec.date)||(type==='stock'?stDate:null);
    if(!rec.date||rec.kgs===0)return;
    rec.masterSKU=resolveSKU(rec.sku||'',db);count++;
    if(type==='daily_sale')db.dailySales.push(rec);
    if(type==='dist_retail')db.distRetailBills.push(rec);
    if(type==='ss_dist'){db.ssBills.push(rec);autoAddBillToLedger(db,rec);}
    if(type==='stock'){
      if(!rec.entity)rec.entity=stEntity;
      if(stType==='ss')db.ssStocks.push({date:rec.date,ss:rec.entity,sku:rec.sku,masterSKU:rec.masterSKU,kgs:rec.kgs});
      else db.distStocks.push({date:rec.date,dist:rec.entity,sku:rec.sku,masterSKU:rec.masterSKU,kgs:rec.kgs});
    }
  });
  logUpload(type,filename,count,db);saveDB(db);populateFilterDropdowns();
  showToast('Imported '+count+' records from '+filename);
  updateUploadHistory(type,filename,count);
}
function autoAddBillToLedger(db,bill){if(!bill.dist||!bill.amount)return;(db.payments=db.payments||[]).push({id:Date.now()+Math.random(),dist:bill.dist,state:'',date:bill.date,type:'bill',amount:bill.amount,ref:bill.billNo||'Auto from SS Bill'});}
function normalizeDate(val){
  if(!val)return null;
  if(val instanceof Date)return val.toISOString().split('T')[0];
  if(typeof val==='number'){const d=new Date((val-25569)*86400*1000);return d.toISOString().split('T')[0];}
  const s=String(val).trim();
  const m=s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if(m)return(m[3].length===2?'20'+m[3]:m[3])+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0');
  if(s.match(/^\d{4}-\d{2}-\d{2}/))return s.substring(0,10);
  return null;
}
function logUpload(type,filename,count,db){db.uploadLog=db.uploadLog||[];db.uploadLog.unshift({date:new Date().toISOString(),type,filename,records:count});if(db.uploadLog.length>200)db.uploadLog=db.uploadLog.slice(0,200);}
function updateUploadHistory(type,filename,count){const map={daily_sale:'hist1',dist_retail:'hist2',ss_dist:'hist3',stock:'hist4'};const el=document.getElementById(map[type]);if(el)el.innerHTML='<small>✅ '+filename+' ('+count+' records, '+new Date().toLocaleTimeString('en-IN')+')</small>';}

// FILTER DROPDOWNS
function populateFilterDropdowns(){
  const db=getDB();
  const states=[...new Set(db.dailySales.map(r=>r.state).filter(Boolean))].sort();
  const rsms=[...new Set(db.dailySales.map(r=>r.rsm).filter(Boolean))].sort();
  const asms=[...new Set(db.dailySales.map(r=>r.asm).filter(Boolean))].sort();
  const sos=[...new Set(db.dailySales.map(r=>r.so).filter(Boolean))].sort();
  const dists=[...new Set([...db.dailySales.map(r=>r.dist),...db.ssBills.map(r=>r.dist),...db.distStocks.map(r=>r.dist)].filter(Boolean))].sort();
  const ssList=[...new Set(db.ssBills.map(r=>r.ss).filter(Boolean))].sort();
  const months=[...new Set(db.dailySales.map(r=>r.date?r.date.substring(0,7):'').filter(Boolean))].sort().reverse();
  function fill(id,arr,all){const el=document.getElementById(id);if(!el)return;const cur=el.value;el.innerHTML='<option value="">'+(all||'All')+'</option>'+arr.map(v=>'<option value="'+v+'">'+v+'</option>').join('');if(arr.includes(cur))el.value=cur;}
  fill('salesState',states,'All States');fill('salesRSM',rsms,'All RSMs');fill('salesASM',asms,'All ASMs');fill('salesSO',sos,'All SOs');
  fill('verifyDist',dists,'— Select Distributor —');fill('billingDist',dists,'All Distributors');fill('billingSS',ssList,'All Super Stockists');fill('stockSS',ssList,'— Select Super Stockist —');
  const vm=document.getElementById('verifyMonth');if(vm)vm.innerHTML='<option value="">— Select Month —</option>'+months.map(m=>{const[y,mo]=m.split('-');return'<option value="'+m+'">'+new Date(y,mo-1).toLocaleString('en-IN',{month:'long',year:'numeric'})+'</option>';}).join('');
  const sm=document.getElementById('salesMonth');if(sm)sm.innerHTML='<option value="">— Month —</option>'+months.map(m=>{const[y,mo]=m.split('-');return'<option value="'+m+'">'+new Date(y,mo-1).toLocaleString('en-IN',{month:'short',year:'2-digit'})+'</option>';}).join('');
  const tf=document.getElementById('trendFilter');if(tf){const c=tf.value;tf.innerHTML='<option value="">All India</option>'+states.map(s=>'<option value="'+s+'">'+s+'</option>').join('');tf.value=c;}
  const dl=document.getElementById('distDatalist');if(dl)dl.innerHTML=dists.map(d=>'<option value="'+d+'">').join('');
  const srf=document.getElementById('schemeRegionFilter');if(srf){const regions=[...new Set((db.schemes||[]).map(s=>s.region))].sort();srf.innerHTML='<option value="">All Regions</option>'+regions.map(r=>'<option>'+r+'</option>').join('');}
}

// OVERVIEW
function renderDashboard(){
  const db=getDB();
  const today=new Date().toISOString().split('T')[0];
  const ts=db.dailySales.filter(r=>r.date===today);
  const tk=ts.reduce((s,r)=>s+r.kgs,0),ta=ts.reduce((s,r)=>s+r.amount,0);
  document.getElementById('kpi-kgs').textContent=tk?fmtKgs(tk):'—';
  document.getElementById('kpi-revenue').textContent=ta?fmtAmt(ta):'—';
  const out=calcOutstanding(db);
  document.getElementById('kpi-outstanding').textContent=out.total>0?fmtAmt(out.total):'—';
  document.getElementById('kpi-overdue').textContent=out.over60>0?fmtAmt(out.over60):'—';
  renderTrendChart(db,document.getElementById('trendFilter')?.value||'');
  renderSKUPie(db);renderTopSOs(db);renderDueList(db);
}
function renderTrendChart(db,sf){
  destroyChart('salesTrendChart');const bm={};
  db.dailySales.filter(r=>!sf||r.state===sf).forEach(r=>{const m=r.date?r.date.substring(0,7):'Unknown';bm[m]=(bm[m]||0)+r.kgs;});
  const months=Object.keys(bm).sort();
  if(!months.length){document.getElementById('trendNoData').style.display='flex';return;}
  document.getElementById('trendNoData').style.display='none';
  chartInstances['salesTrendChart']=new Chart(document.getElementById('salesTrendChart'),{type:'bar',data:{labels:months.map(m=>{const[y,mo]=m.split('-');return new Date(y,mo-1).toLocaleString('en-IN',{month:'short',year:'2-digit'});}),datasets:[{label:'Kgs',data:months.map(m=>bm[m]),backgroundColor:'#E8732A',borderRadius:6}]},options:{responsive:true,plugins:{legend:{display:false}},scales:{y:{beginAtZero:true,grid:{color:'#f0e8dc'}},x:{grid:{display:false}}}}});
}
function renderSKUPie(db){
  destroyChart('skuPieChart');const bs={};
  db.dailySales.forEach(r=>{const k=r.masterSKU||r.sku||'Unknown';bs[k]=(bs[k]||0)+r.kgs;});
  const s=Object.entries(bs).sort((a,b)=>b[1]-a[1]).slice(0,8);
  if(!s.length){document.getElementById('skuNoData').style.display='flex';return;}
  document.getElementById('skuNoData').style.display='none';
  chartInstances['skuPieChart']=new Chart(document.getElementById('skuPieChart'),{type:'doughnut',data:{labels:s.map(([k])=>k),datasets:[{data:s.map(([,v])=>v),backgroundColor:CC,borderWidth:0}]},options:{responsive:true,cutout:'60%',plugins:{legend:{position:'bottom',labels:{font:{size:11},boxWidth:12}}}}});
}
function renderTopSOs(db){
  const cm=new Date().toISOString().substring(0,7);const bso={};
  db.dailySales.filter(r=>r.date&&r.date.startsWith(cm)).forEach(r=>{if(!bso[r.so])bso[r.so]={asm:r.asm||'',state:r.state||'',kgs:0,amount:0};bso[r.so].kgs+=r.kgs;bso[r.so].amount+=r.amount;});
  const s=Object.entries(bso).sort((a,b)=>b[1].kgs-a[1].kgs).slice(0,8);if(!s.length)return;
  document.getElementById('soEmptyState').classList.add('hidden');document.getElementById('soTable').classList.remove('hidden');
  const total=s.reduce((t,[,v])=>t+v.kgs,0);
  document.getElementById('soTableBody').innerHTML=s.map(([name,v])=>'<tr><td><strong>'+name+'</strong></td><td>'+v.asm+'</td><td>'+v.state+'</td><td>'+fmtKgs(v.kgs)+'</td><td>'+fmtAmt(v.amount)+'</td><td><span style="color:var(--orange);font-weight:600">'+pct(v.kgs,total)+'%</span></td></tr>').join('');
}
function renderDueList(db){
  const out=calcOutstandingByDist(db);const d=out.filter(x=>x.total>0).sort((a,b)=>b.total-a.total).slice(0,6);
  if(!d.length)return;
  document.getElementById('dueEmptyState').classList.add('hidden');document.getElementById('dueList').classList.remove('hidden');
  document.getElementById('dueList').innerHTML=d.map(x=>'<div class="due-item'+(x.over60>0?' danger':'')+'"><span class="due-name">'+x.dist+'</span><span class="due-amount'+(x.over60>0?' danger':'')+'">'+fmtAmt(x.total)+'</span></div>').join('');
}

// SCHEMES
let activeRegion='';
function renderSchemes(){
  const db=getDB();populateFilterDropdowns();
  const schemes=db.schemes||[];
  if(!schemes.length){document.getElementById('schemesEmpty').classList.remove('hidden');document.getElementById('schemesContent').classList.add('hidden');return;}
  document.getElementById('schemesEmpty').classList.add('hidden');document.getElementById('schemesContent').classList.remove('hidden');
  const regions=[...new Set(schemes.map(s=>s.region))].sort();
  if(!activeRegion||!regions.includes(activeRegion))activeRegion=regions[0];
  document.getElementById('regionTabs').innerHTML=regions.map(r=>'<button class="region-tab'+(r===activeRegion?' active':'')+'" onclick="setSchemeRegion(\''+r+'\')">'+r+'</button>').join('');
  const rs=schemes.filter(s=>s.region===activeRegion).sort((a,b)=>b.validFrom.localeCompare(a.validFrom));
  const vs=document.getElementById('schemeVersionSelect');vs.innerHTML=rs.map(s=>'<option value="'+s.id+'">'+s.validFrom+' — '+(s.desc||'Scheme')+'</option>').join('');
  document.getElementById('schemeTableTitle').textContent=activeRegion+' — Price & Scheme Details';
  renderSchemeDetail();
}
function setSchemeRegion(r){activeRegion=r;renderSchemes();}
function renderSchemeDetail(){
  const db=getDB();const selId=document.getElementById('schemeVersionSelect')?.value;
  const scheme=selId?(db.schemes||[]).find(s=>s.id===selId):null;if(!scheme)return;
  document.getElementById('schemeDetailBody').innerHTML=(scheme.products||[]).map((p,i)=>'<tr><td>'+(i+1)+'</td><td><strong>'+(p.product||'')+'</strong></td><td>'+(p.grammage||'')+'</td><td>'+(p.cartonPack||'')+'</td><td>'+fmtAmt2(p.ssPrice)+'</td><td>'+fmtAmt2(p.dbPrice)+'</td><td>'+fmtAmt2(p.retailerPrice)+'</td><td>'+fmtAmt2(p.mrp)+'</td><td>'+(p.addlMargin||'—')+'</td><td>'+(p.consumerScheme||'—')+'</td><td>'+(p.schemeQty||'—')+'</td><td>'+(p.schemePct?p.schemePct.toFixed(1)+'%':'—')+'</td><td>'+scheme.validFrom+'</td></tr>').join('');
}
function showSchemeModal(){document.getElementById('schemeModal').classList.remove('hidden');document.getElementById('schemeValidFrom').value=new Date().toISOString().split('T')[0];}
function closeSchemeModal(){document.getElementById('schemeModal').classList.add('hidden');}
function saveSchemeSheet(){
  const region=document.getElementById('schemeRegion').value.trim();const validFrom=document.getElementById('schemeValidFrom').value;const desc=document.getElementById('schemeDesc').value.trim();
  if(!region||!validFrom){showToast('Region and Valid From required');return;}
  const db=getDB();const id='scheme_'+Date.now();(db.schemes=db.schemes||[]).push({id,region,validFrom,desc,products:[]});
  saveDB(db);closeSchemeModal();renderSchemes();showToast('Scheme sheet created for '+region);
}
function importSchemeExcel(input){
  const file=input.files[0];if(!file)return;
  const reader=new FileReader();
  reader.onload=e=>{
    try{
      const wb=XLSX.read(e.target.result,{type:'binary'});const db=getDB();let total=0;
      wb.SheetNames.forEach(sName=>{
        const ws=wb.Sheets[sName];const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
        let region='';
        for(let r=0;r<5;r++){const c=String(rows[r]?.[1]||'').trim();if(c&&!c.includes('NaN')&&c.length>1){region=c;break;}}
        if(!region)region=sName;
        let hRow=-1;
        for(let r=0;r<10;r++){if(rows[r]&&rows[r].some(c=>String(c).toUpperCase().includes('PRODUCT'))){hRow=r;break;}}
        if(hRow<0)return;
        const hdrs=rows[hRow].map(h=>String(h).trim().toUpperCase());
        const col=k=>hdrs.findIndex(h=>h.includes(k));
        const cP=col('PRODUCT'),cG=col('GRAMMAGE'),cC=col('CARTON');
        const cSS=col('SS'),cDB=col('DB'),cR=col('RETAILER'),cM=col('MRP'),cA=col('ADDITIONAL'),cCS=col('CONSUMER SCHEME'),cSQ=col('SCHEME QTY'),cSP=col('SCHEME %');
        const products=[];
        for(let r=hRow+1;r<rows.length;r++){
          const row=rows[r];const sno=row[0];if(!sno||String(sno).includes('MARGIN')||String(sno).trim()==='')continue;
          const product=String(row[cP]||'').trim();if(!product)continue;
          products.push({product,grammage:row[cG]||'',cartonPack:row[cC]||'',ssPrice:parseFloat(row[cSS])||0,dbPrice:parseFloat(row[cDB])||0,retailerPrice:parseFloat(row[cR])||0,mrp:parseFloat(row[cM])||0,addlMargin:row[cA]||'',consumerScheme:row[cCS]||'',schemeQty:row[cSQ]||'',schemePct:parseFloat(row[cSP])||0});
          autoAddSKUMaster(db,product,String(row[cG]||''),region);
        }
        const id='scheme_'+Date.now()+'_'+total;
        (db.schemes=db.schemes||[]).push({id,region,validFrom:new Date().toISOString().split('T')[0],desc:file.name,products});
        total++;
      });
      saveDB(db);renderSchemes();populateFilterDropdowns();showToast('Imported '+total+' region scheme(s)');
    }catch(err){showToast('Error: '+err.message);}
  };
  reader.readAsBinaryString(file);
}
function autoAddSKUMaster(db,product,grammage,region){
  if(!product)return;db.skuMap=db.skuMap||[];
  const exists=db.skuMap.find(m=>normSKU(m.masterSKU)===normSKU(product));
  if(exists){if(!exists.regions.includes(region))exists.regions.push(region);return;}
  db.skuMap.push({masterSKU:product,product:product,grammage:grammage+'g',aliases:[],regions:[region]});
}

// SKU MAP
function renderSKUMap(){
  const db=getDB();const maps=db.skuMap||[];
  const dl=document.getElementById('masterSKUList');if(dl)dl.innerHTML=maps.map(m=>'<option value="'+m.masterSKU+'">').join('');
  if(!maps.length){document.getElementById('skuMapEmpty').classList.remove('hidden');document.getElementById('skuMapTableWrap').classList.add('hidden');return;}
  document.getElementById('skuMapEmpty').classList.add('hidden');document.getElementById('skuMapTableWrap').classList.remove('hidden');
  const q=(document.getElementById('skuMapSearch')?.value||'').toLowerCase();
  const f=maps.filter(m=>!q||normSKU(m.masterSKU).includes(normSKU(q))||(m.aliases||[]).some(a=>normSKU(a).includes(normSKU(q))));
  document.getElementById('skuMapBody').innerHTML=f.map((m,i)=>'<tr><td><strong>'+m.masterSKU+'</strong></td><td>'+(m.product||'—')+'</td><td>'+(m.grammage||'—')+'</td><td><div class="alias-chips">'+((m.aliases||[]).map(a=>'<span class="alias-chip">'+a+'</span>').join('')||'<span style="color:var(--text-muted);font-size:12px">No aliases yet</span>')+'</div></td><td>'+((m.regions||[]).join(', ')||'All')+'</td><td><button class="btn-outline small" onclick="editSKUMap('+i+')">Edit</button> <button class="btn-outline small" style="color:var(--red);border-color:var(--red)" onclick="deleteSKUMap('+i+')">Del</button></td></tr>').join('');
}
function filterSKUMap(){renderSKUMap();}
function showSKUMapModal(idx){
  document.getElementById('skuMapModal').classList.remove('hidden');
  document.getElementById('skuMapModalTitle').textContent=idx!==undefined?'Edit SKU Mapping':'Add SKU Alias';
  if(idx!==undefined){const m=getDB().skuMap[idx];document.getElementById('masterSKUInput').value=m.masterSKU;document.getElementById('skuProductName').value=m.product||'';document.getElementById('skuGrammage').value=m.grammage||'';document.getElementById('skuAliases').value=(m.aliases||[]).join(', ');document.getElementById('skuRegions').value=(m.regions||[]).join(', ');document.getElementById('skuMapModal').dataset.editIdx=idx;}
  else{['masterSKUInput','skuProductName','skuGrammage','skuAliases','skuRegions'].forEach(id=>document.getElementById(id).value='');delete document.getElementById('skuMapModal').dataset.editIdx;}
}
function closeSKUMapModal(){document.getElementById('skuMapModal').classList.add('hidden');}
function editSKUMap(i){showSKUMapModal(i);}
function deleteSKUMap(i){const db=getDB();db.skuMap.splice(i,1);saveDB(db);renderSKUMap();showToast('SKU mapping deleted');}
function saveSKUMap(){
  const master=document.getElementById('masterSKUInput').value.trim();const aliases=document.getElementById('skuAliases').value.split(',').map(s=>s.trim()).filter(Boolean);
  if(!master){showToast('Master SKU name required');return;}
  const db=getDB();db.skuMap=db.skuMap||[];
  const ei=document.getElementById('skuMapModal').dataset.editIdx;
  const entry={masterSKU:master,product:document.getElementById('skuProductName').value.trim(),grammage:document.getElementById('skuGrammage').value.trim(),aliases,regions:document.getElementById('skuRegions').value.split(',').map(s=>s.trim()).filter(Boolean)};
  if(ei!==undefined)db.skuMap[parseInt(ei)]=entry;else db.skuMap.push(entry);
  saveDB(db);closeSKUMapModal();renderSKUMap();showToast('SKU mapping saved: '+master+' ('+aliases.length+' aliases)');
}
function exportSKUMap(){const db=getDB();const rows=(db.skuMap||[]).map(m=>({'Master SKU':m.masterSKU,'Product':m.product,'Grammage':m.grammage,'Aliases':(m.aliases||[]).join(' | '),'Regions':(m.regions||[]).join(', ')}));const ws=XLSX.utils.json_to_sheet(rows);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'SKU Map');XLSX.writeFile(wb,'teasense_sku_map_'+new Date().toISOString().split('T')[0]+'.xlsx');showToast('SKU Map exported');}
function importSKUMap(input){const file=input.files[0];if(!file)return;const reader=new FileReader();reader.onload=e=>{const wb=XLSX.read(e.target.result,{type:'binary'});const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);const db=getDB();db.skuMap=db.skuMap||[];let added=0;rows.forEach(r=>{if(!r['Master SKU'])return;db.skuMap.push({masterSKU:r['Master SKU'],product:r['Product']||'',grammage:r['Grammage']||'',aliases:(r['Aliases']||'').split('|').map(s=>s.trim()).filter(Boolean),regions:(r['Regions']||'').split(',').map(s=>s.trim()).filter(Boolean)});added++;});saveDB(db);renderSKUMap();showToast('Imported '+added+' SKU mappings');};reader.readAsBinaryString(file);}
function autoDetectAliases(){const db=getDB();const all=[...new Set([...db.dailySales.map(r=>r.sku),...db.ssBills.map(r=>r.sku),...db.distStocks.map(r=>r.sku)].filter(Boolean))];const masters=new Set((db.skuMap||[]).map(m=>normSKU(m.masterSKU)));const u=all.filter(s=>!masters.has(normSKU(s)));if(!u.length){showToast('All SKUs already mapped ✅');return;}showToast('Found '+u.length+' unmapped SKU(s): '+u.slice(0,3).join(', ')+'...');}

// SALES
function renderSales(){
  const db=getDB();const data=getFilteredSales(db);
  const tK=data.reduce((s,r)=>s+r.kgs,0),tA=data.reduce((s,r)=>s+r.amount,0);
  document.getElementById('pi-kgs').textContent=tK?fmtKgs(tK):'—';document.getElementById('pi-amt').textContent=tA?fmtAmt(tA):'—';
  document.getElementById('pi-sos').textContent=new Set(data.map(r=>r.so)).size||'—';document.getElementById('pi-dists').textContent=new Set(data.map(r=>r.dist).filter(Boolean)).size||'—';
  renderProductChart(data,db);renderStateChart(data);renderHierarchyTable(data);renderSKUDetailTable(data,skuView,db);
}
function getFilteredSales(db){const mo=document.getElementById('salesMonth')?.value||'',st=document.getElementById('salesState')?.value||'',rs=document.getElementById('salesRSM')?.value||'',as=document.getElementById('salesASM')?.value||'',so=document.getElementById('salesSO')?.value||'';return db.dailySales.filter(r=>(!mo||(r.date&&r.date.startsWith(mo)))&&(!st||r.state===st)&&(!rs||r.rsm===rs)&&(!as||r.asm===as)&&(!so||r.so===so));}
function applySalesFilters(){renderSales();}
function resetSalesFilters(){['salesMonth','salesState','salesRSM','salesASM','salesSO'].forEach(id=>{const el=document.getElementById(id);if(el)el.value='';});renderSales();}
function renderProductChart(data,db){
  destroyChart('productChart');const bp={};
  data.forEach(r=>{const k=r.product||getProductForSKU(r.masterSKU||r.sku,db)||r.sku||'Unknown';bp[k]=(bp[k]||0)+r.kgs;});
  const s=Object.entries(bp).sort((a,b)=>b[1]-a[1]);
  if(!s.length){document.getElementById('productNoData').style.display='flex';return;}document.getElementById('productNoData').style.display='none';
  chartInstances['productChart']=new Chart(document.getElementById('productChart'),{type:'bar',data:{labels:s.map(([k])=>k),datasets:[{label:'Kgs',data:s.map(([,v])=>v),backgroundColor:CC,borderRadius:6}]},options:{indexAxis:'y',responsive:true,plugins:{legend:{display:false}},scales:{x:{beginAtZero:true,grid:{color:'#f0e8dc'}},y:{grid:{display:false}}}}});
}
function renderStateChart(data){
  destroyChart('stateChart');const bs={};data.forEach(r=>{bs[r.state||'Unknown']=(bs[r.state||'Unknown']||0)+r.amount;});
  const s=Object.entries(bs).sort((a,b)=>b[1]-a[1]).slice(0,8);
  if(!s.length){document.getElementById('stateNoData').style.display='flex';return;}document.getElementById('stateNoData').style.display='none';
  chartInstances['stateChart']=new Chart(document.getElementById('stateChart'),{type:'bar',data:{labels:s.map(([k])=>k),datasets:[{label:'Amount',data:s.map(([,v])=>v),backgroundColor:'#5C3D1E',borderRadius:6}]},options:{indexAxis:'y',responsive:true,plugins:{legend:{display:false}},scales:{x:{beginAtZero:true,grid:{color:'#f0e8dc'}},y:{grid:{display:false}}}}});
}
function renderHierarchyTable(data){
  const rows={};const total=data.reduce((s,r)=>s+r.kgs,0);
  data.forEach(r=>{const k=(r.rsm||'—')+'|'+(r.asm||'—')+'|'+(r.so||'—')+'|'+(r.state||'—');if(!rows[k])rows[k]={rsm:r.rsm||'—',asm:r.asm||'—',so:r.so||'—',state:r.state||'—',skus:new Set(),kgs:0,amount:0};rows[k].skus.add(r.sku);rows[k].kgs+=r.kgs;rows[k].amount+=r.amount;});
  const arr=Object.values(rows).sort((a,b)=>b.kgs-a.kgs);
  if(!arr.length){document.getElementById('hierarchyEmpty').classList.remove('hidden');document.getElementById('hierarchyWrap').classList.add('hidden');return;}
  document.getElementById('hierarchyEmpty').classList.add('hidden');document.getElementById('hierarchyWrap').classList.remove('hidden');
  document.getElementById('hierarchyBody').innerHTML=arr.map(r=>'<tr><td>'+r.rsm+'</td><td>'+r.asm+'</td><td><strong>'+r.so+'</strong></td><td>'+r.state+'</td><td>'+r.skus.size+'</td><td>'+fmtKgs(r.kgs)+'</td><td>'+fmtAmt(r.amount)+'</td><td><span style="color:var(--orange);font-weight:600">'+pct(r.kgs,total)+'%</span></td></tr>').join('');
  const tK=arr.reduce((s,r)=>s+r.kgs,0),tA=arr.reduce((s,r)=>s+r.amount,0);
  document.getElementById('hierarchyFoot').innerHTML='<tr><td colspan="5"><strong>TOTAL</strong></td><td><strong>'+fmtKgs(tK)+'</strong></td><td><strong>'+fmtAmt(tA)+'</strong></td><td><strong>100%</strong></td></tr>';
}
let skuView='sku';
function toggleSKUView(v){skuView=v;document.querySelectorAll('.toggle-btn').forEach((b,i)=>b.classList.toggle('active',['sku','product','dist'][i]===v));const db=getDB();renderSKUDetailTable(getFilteredSales(db),v,db);}
function renderSKUDetailTable(data,view,db){
  const grouped={};data.forEach(r=>{const k=view==='sku'?(r.masterSKU||r.sku||'Unknown'):view==='product'?(r.product||getProductForSKU(r.masterSKU||r.sku,db)||'Unknown'):(r.dist||'Unknown');if(!grouped[k])grouped[k]={kgs:0,amount:0,count:0};grouped[k].kgs+=r.kgs;grouped[k].amount+=r.amount;grouped[k].count+=1;});
  const arr=Object.entries(grouped).sort((a,b)=>b[1].kgs-a[1].kgs);const total=arr.reduce((s,[,v])=>s+v.kgs,0);const label=view==='sku'?'SKU':view==='product'?'Product':'Distributor';
  if(!arr.length){document.getElementById('skuTableEmpty').classList.remove('hidden');document.getElementById('skuTableWrap').classList.add('hidden');return;}
  document.getElementById('skuTableEmpty').classList.add('hidden');document.getElementById('skuTableWrap').classList.remove('hidden');
  document.getElementById('skuDetailHead').innerHTML='<tr><th>'+label+'</th><th>Transactions</th><th>Total Kgs</th><th>Total Amount</th><th>% of Total</th></tr>';
  document.getElementById('skuDetailBody').innerHTML=arr.map(([k,v])=>'<tr><td><strong>'+k+'</strong></td><td>'+v.count+'</td><td>'+fmtKgs(v.kgs)+'</td><td>'+fmtAmt(v.amount)+'</td><td><div style="display:flex;align-items:center;gap:8px"><div style="height:6px;width:'+Math.round(pct(v.kgs,total)*1.2)+'px;background:var(--orange);border-radius:3px;max-width:80px"></div><span style="color:var(--orange);font-weight:600">'+pct(v.kgs,total)+'%</span></div></td></tr>').join('');
}

// VERIFICATION
function runVerification(){
  const dist=document.getElementById('verifyDist').value;const month=document.getElementById('verifyMonth').value;
  if(!dist||!month){showToast('Select Distributor and Month');return;}
  const db=getDB();const[y,mo]=month.split('-');const start=y+'-'+mo+'-01';const end=y+'-'+mo+'-'+new Date(y,mo,0).getDate();
  const openR=db.distStocks.filter(r=>r.dist===dist&&r.date<=start).sort((a,b)=>b.date.localeCompare(a.date));
  const closeR=db.distStocks.filter(r=>r.dist===dist&&r.date>=start&&r.date<=end);
  const sales=db.dailySales.filter(r=>r.dist===dist&&r.date>=start&&r.date<=end);
  const purch=db.ssBills.filter(r=>r.dist===dist&&r.date>=start&&r.date<=end);
  const allSKUs=[...new Set([...openR,...closeR,...sales,...purch].map(r=>r.masterSKU||r.sku).filter(Boolean))];
  if(!allSKUs.length){showToast('No data for this distributor/month');return;}
  const results=allSKUs.map(sku=>{
    const opening=sumKgs(openR.filter(r=>(r.masterSKU||r.sku)===sku));const purchase=sumKgs(purch.filter(r=>(r.masterSKU||r.sku)===sku));const sold=sumKgs(sales.filter(r=>(r.masterSKU||r.sku)===sku));const expected=opening+purchase-sold;
    const aR=closeR.filter(r=>(r.masterSKU||r.sku)===sku).sort((a,b)=>b.date.localeCompare(a.date));const actual=aR.length?sumKgs(aR.slice(0,1)):null;const variance=actual!==null?actual-expected:null;
    const vp=expected!==0&&variance!==null?Math.abs(variance/expected)*100:0;const status=actual===null?'no-data':vp<2?'match':vp<10?'warning':'danger';
    return{sku,opening,purchase,sold,expected,actual,variance,status};
  });
  const matched=results.filter(r=>r.status==='match').length,warnings=results.filter(r=>r.status==='warning').length,disc=results.filter(r=>r.status==='danger').length,noData=results.filter(r=>r.status==='no-data').length;
  document.getElementById('verifySummaryCards').innerHTML=[{label:'Matched',val:matched,c:'var(--green)'},{label:'Minor Variance',val:warnings,c:'var(--amber)'},{label:'Discrepancies',val:disc,c:'var(--red)'},{label:'No Closing Data',val:noData,c:'var(--text-muted)'}].map(x=>'<div class="kpi-card" style="border-left:4px solid '+x.c+'"><div class="kpi-body"><div class="kpi-label">'+x.label+'</div><div class="kpi-value" style="color:'+x.c+';font-size:28px">'+x.val+'</div></div></div>').join('');
  document.getElementById('verifyTableBody').innerHTML=results.map(r=>'<tr><td><strong>'+r.sku+'</strong></td><td>'+fmtKgs(r.opening)+'</td><td>+'+fmtKgs(r.purchase)+'</td><td>−'+fmtKgs(r.sold)+'</td><td>'+fmtKgs(r.expected)+'</td><td>'+(r.actual!==null?fmtKgs(r.actual):'<span style="color:var(--text-muted)">N/A</span>')+'</td><td>'+(r.variance!==null?(r.variance>=0?'+':'')+fmtKgs(r.variance):'—')+'</td><td>'+(r.status!=='no-data'?'<span class="badge '+r.status+'">'+(r.status==='match'?'✅ Match':r.status==='warning'?'⚠️ Minor':'❌ Discrepancy')+'</span>':'—')+'</td></tr>').join('');
  document.getElementById('verifyEmpty').classList.add('hidden');document.getElementById('verifyResults').classList.remove('hidden');
}

// BILLING
function renderBilling(){const db=getDB();populateFilterDropdowns();updateBillingDisplay(db.ssBills);}
function applyBillingFilters(){const db=getDB();const fr=document.getElementById('billingFrom').value,to=document.getElementById('billingTo').value,ss=document.getElementById('billingSS').value,dist=document.getElementById('billingDist').value;updateBillingDisplay(db.ssBills.filter(r=>(!fr||r.date>=fr)&&(!to||r.date<=to)&&(!ss||r.ss===ss)&&(!dist||r.dist===dist)));}
function updateBillingDisplay(data){
  document.getElementById('b-value').textContent=data.length?fmtAmt(data.reduce((s,r)=>s+r.amount,0)):'—';document.getElementById('b-kgs').textContent=data.length?fmtKgs(data.reduce((s,r)=>s+r.kgs,0)):'—';document.getElementById('b-count').textContent=data.length||'—';document.getElementById('b-avg').textContent=data.length?fmtAmt(data.reduce((s,r)=>s+r.amount,0)/data.length):'—';
  renderBillingTrend(data);renderBillingPie(data);renderBillingTable(data);
}
function renderBillingTrend(data){destroyChart('billingTrendChart');const bm={};data.forEach(r=>{const m=r.date?r.date.substring(0,7):'Unknown';bm[m]=(bm[m]||0)+r.amount;});const months=Object.keys(bm).sort();if(!months.length){document.getElementById('billingNoData').style.display='flex';return;}document.getElementById('billingNoData').style.display='none';chartInstances['billingTrendChart']=new Chart(document.getElementById('billingTrendChart'),{type:'line',data:{labels:months.map(m=>{const[y,mo]=m.split('-');return new Date(y,mo-1).toLocaleString('en-IN',{month:'short',year:'2-digit'});}),datasets:[{label:'Billing',data:months.map(m=>bm[m]),borderColor:'#E8732A',backgroundColor:'rgba(232,115,42,.1)',fill:true,tension:.4,pointBackgroundColor:'#E8732A'}]},options:{responsive:true,plugins:{legend:{display:false}},scales:{y:{beginAtZero:true,grid:{color:'#f0e8dc'}},x:{grid:{display:false}}}}});}
function renderBillingPie(data){destroyChart('billingDistPie');const bd={};data.forEach(r=>{bd[r.dist||'Unknown']=(bd[r.dist||'Unknown']||0)+r.amount;});const s=Object.entries(bd).sort((a,b)=>b[1]-a[1]).slice(0,8);if(!s.length){document.getElementById('billingPieNoData').style.display='flex';return;}document.getElementById('billingPieNoData').style.display='none';chartInstances['billingDistPie']=new Chart(document.getElementById('billingDistPie'),{type:'doughnut',data:{labels:s.map(([k])=>k),datasets:[{data:s.map(([,v])=>v),backgroundColor:CC,borderWidth:0}]},options:{responsive:true,cutout:'60%',plugins:{legend:{position:'bottom',labels:{font:{size:11},boxWidth:12}}}}});}
function renderBillingTable(data){const s=[...data].sort((a,b)=>(b.date||'').localeCompare(a.date||'')).slice(0,300);if(!s.length){document.getElementById('billingTableEmpty').classList.remove('hidden');document.getElementById('billingTableWrap').classList.add('hidden');return;}document.getElementById('billingTableEmpty').classList.add('hidden');document.getElementById('billingTableWrap').classList.remove('hidden');document.getElementById('billingTableBody').innerHTML=s.map(r=>'<tr><td>'+(r.date||'—')+'</td><td>'+(r.ss||'—')+'</td><td>'+(r.dist||'—')+'</td><td><strong>'+(r.masterSKU||r.sku||'—')+'</strong></td><td>'+fmtKgs(r.kgs)+'</td><td>'+fmtAmt(r.amount)+'</td><td>'+(r.billNo||'—')+'</td></tr>').join('');}

// STOCK AUDIT
let lastStockAuditData=null;
function runStockAudit(){
  const ss=document.getElementById('stockSS').value;const from=document.getElementById('stockFrom').value;const to=document.getElementById('stockTo').value;
  if(!ss){showToast('Select a Super Stockist');return;}
  const db=getDB();
  const openR=(db.ssStocks||[]).filter(r=>r.ss===ss&&(!from||r.date<=from)).sort((a,b)=>b.date.localeCompare(a.date));
  const billed=db.ssBills.filter(r=>r.ss===ss&&(!from||r.date>=from)&&(!to||r.date<=to));
  const closeR=(db.ssStocks||[]).filter(r=>r.ss===ss&&(!to||r.date>=to));
  const allSKUs=[...new Set(billed.map(r=>r.masterSKU||r.sku).filter(Boolean))];
  if(!allSKUs.length){showToast('No billing data for this SS in period');return;}
  const results=allSKUs.map(sku=>{
    const opening=sumKgs(openR.filter(r=>(r.masterSKU||r.sku)===sku));const billedKg=sumKgs(billed.filter(r=>(r.masterSKU||r.sku)===sku));const expected=opening-billedKg;
    const aR=closeR.filter(r=>(r.masterSKU||r.sku)===sku).sort((a,b)=>b.date.localeCompare(a.date));const actual=aR.length?sumKgs(aR.slice(0,1)):null;const variance=actual!==null?actual-expected:null;
    const status=actual===null?'no-data':Math.abs(variance||0)<1?'match':Math.abs(variance||0)<5?'warning':'danger';
    return{sku,opening,billedKg,expected,actual,variance,status};
  });
  lastStockAuditData={ss,from,to,results};
  document.getElementById('stockAuditEmpty').classList.add('hidden');document.getElementById('stockAuditResults').classList.remove('hidden');
  document.getElementById('stockAuditKPIs').innerHTML=[{label:'Total Billed to Dists',val:fmtKgs(results.reduce((s,r)=>s+r.billedKg,0))},{label:'SKUs Tracked',val:results.length},{label:'Discrepancies',val:results.filter(r=>r.status==='danger').length}].map(c=>'<div class="kpi-card mini"><div class="kpi-label">'+c.label+'</div><div class="kpi-value">'+c.val+'</div></div>').join('');
  document.getElementById('stockAuditBody').innerHTML=results.map(r=>'<tr><td><strong>'+r.sku+'</strong></td><td>'+fmtKgs(r.opening)+'</td><td>—</td><td>−'+fmtKgs(r.billedKg)+'</td><td>'+fmtKgs(r.expected)+'</td><td>'+(r.actual!==null?fmtKgs(r.actual):'<span style="color:var(--text-muted)">N/A</span>')+'</td><td>'+(r.variance!==null?(r.variance>=0?'+':'')+fmtKgs(r.variance):'—')+'</td><td>'+(r.status!=='no-data'?'<span class="badge '+r.status+'">'+(r.status==='match'?'✅ Match':r.status==='warning'?'⚠️ Minor':'❌ Discrepancy')+'</span>':'—')+'</td></tr>').join('');
}
function downloadStockExcel(){if(!lastStockAuditData){showToast('Run stock audit first');return;}const{ss,from,to,results}=lastStockAuditData;const wb=XLSX.utils.book_new();const rows=results.map(r=>({'SKU':r.sku,'Opening (Kgs)':r.opening,'Billed to Dist (Kgs)':r.billedKg,'Expected Closing':r.expected,'Actual Closing':r.actual||'','Variance':r.variance||'','Status':r.status}));const ws=XLSX.utils.json_to_sheet(rows);XLSX.utils.book_append_sheet(wb,ws,ss+' Stock');XLSX.writeFile(wb,'stock_'+(ss||'').replace(/\s/g,'_')+'_'+(from||'all')+'_to_'+(to||'latest')+'.xlsx');showToast('Stock report downloaded');}

// PAYMENTS
function renderPayments(){
  const db=getDB();populateFilterDropdowns();const out=calcOutstandingByDist(db);
  const t=out.reduce((s,d)=>s+d.total,0),t30=out.reduce((s,d)=>s+d.d30,0),t60=out.reduce((s,d)=>s+d.d60,0),t60p=out.reduce((s,d)=>s+d.over60,0);
  document.getElementById('pay-total').textContent=t>0?fmtAmt(t):'—';document.getElementById('pay-30').textContent=t30>0?fmtAmt(t30):'—';document.getElementById('pay-60').textContent=t60>0?fmtAmt(t60):'—';document.getElementById('pay-60plus').textContent=t60p>0?fmtAmt(t60p):'—';
  if(t>0){document.getElementById('agingBarWrap').classList.remove('hidden');document.getElementById('agSeg30').style.width=pct(t30,t)+'%';document.getElementById('agSeg60').style.width=pct(t60,t)+'%';document.getElementById('agSeg60p').style.width=pct(t60p,t)+'%';}
  if(!out.length)return;document.getElementById('paymentEmpty').classList.add('hidden');document.getElementById('paymentTableWrap').classList.remove('hidden');
  document.getElementById('paymentTableBody').innerHTML=out.map(d=>'<tr><td><strong>'+d.dist+'</strong></td><td>'+(d.state||'—')+'</td><td>'+fmtAmt(d.opening)+'</td><td>'+fmtAmt(d.billed)+'</td><td>'+fmtAmt(d.paid)+'</td><td><strong style="color:'+(d.total>0?'var(--red)':'var(--green)')+'">'+fmtAmt(d.total)+'</strong></td><td>'+fmtAmt(d.d30)+'</td><td>'+fmtAmt(d.d60)+'</td><td><strong style="color:var(--red)">'+fmtAmt(d.over60)+'</strong></td><td>'+(d.avgDays>0?d.avgDays+' days':'—')+'</td><td><button class="btn-outline small" onclick="showTxHistory(\''+d.dist+'\')">View</button></td></tr>').join('');
}
function calcOutstanding(db){const bd=calcOutstandingByDist(db);return{total:bd.reduce((s,d)=>s+d.total,0),d30:bd.reduce((s,d)=>s+d.d30,0),d60:bd.reduce((s,d)=>s+d.d60,0),over60:bd.reduce((s,d)=>s+d.over60,0)};}
function calcOutstandingByDist(db){
  const today=new Date();const dists=[...new Set((db.payments||[]).map(p=>p.dist).filter(Boolean))];
  return dists.map(dist=>{
    const recs=(db.payments||[]).filter(p=>p.dist===dist).sort((a,b)=>(a.date||'').localeCompare(b.date||''));
    let balance=0,opening=0,billed=0,paid=0,payDays=[],lastBD=null;
    recs.forEach(r=>{if(r.type==='opening'){balance+=r.amount;opening+=r.amount;}if(r.type==='bill'){balance+=r.amount;billed+=r.amount;lastBD=r.date;}if(r.type==='payment'){if(lastBD&&r.date){const d=Math.round((new Date(r.date)-new Date(lastBD))/86400000);if(d>=0)payDays.push(d);}balance-=r.amount;paid+=r.amount;}});
    const unpaid=recs.filter(r=>r.type==='bill');let d30=0,d60=0,over60=0;unpaid.forEach(b=>{const age=Math.round((today-new Date(b.date))/86400000);if(age<=30)d30+=b.amount;else if(age<=60)d60+=b.amount;else over60+=b.amount;});
    let rem=(db.payments||[]).filter(p=>p.dist===dist&&p.type==='payment').reduce((s,r)=>s+r.amount,0);
    if(rem>d30){rem-=d30;d30=0;}else{d30-=rem;rem=0;}if(rem>d60){rem-=d60;d60=0;}else{d60-=rem;rem=0;}over60=Math.max(0,over60-rem);
    const avgDays=payDays.length?Math.round(payDays.reduce((s,d)=>s+d,0)/payDays.length):0;
    const state=(db.payments||[]).find(p=>p.dist===dist&&p.state)?.state||'';
    return{dist,state,opening,billed,paid,total:Math.max(0,balance),d30:Math.max(0,d30),d60:Math.max(0,d60),over60:Math.max(0,over60),avgDays};
  }).filter(d=>d.total>0||d.billed>0);
}
function filterDistTable(){const q=document.getElementById('distSearch').value.toLowerCase();document.querySelectorAll('#paymentTableBody tr').forEach(row=>{row.style.display=row.textContent.toLowerCase().includes(q)?'':'none';});}
function showTxHistory(dist){const db=getDB();const recs=(db.payments||[]).filter(p=>p.dist===dist).sort((a,b)=>(b.date||'').localeCompare(a.date||''));document.getElementById('txDistName').textContent=dist;let running=0;const rows=[...recs].reverse().map(r=>{if(r.type!=='payment')running+=r.amount;else running-=r.amount;return'<tr><td>'+(r.date||'—')+'</td><td><span class="badge '+(r.type==='payment'?'match':'warning')+'">'+(r.type==='opening'?'Opening':r.type==='bill'?'Bill':'✅ Payment')+'</span></td><td style="color:'+(r.type==='payment'?'var(--green)':'var(--red)')+'">'+(r.type==='payment'?'-':'+')+fmtAmt(r.amount)+'</td><td>'+(r.ref||'—')+'</td><td><strong>'+fmtAmt(Math.max(0,running))+'</strong></td></tr>';}).reverse().join('');document.getElementById('txTableBody').innerHTML=rows;document.getElementById('txHistoryCard').style.display='block';document.getElementById('txHistoryCard').scrollIntoView({behavior:'smooth'});}
function closeTxHistory(){document.getElementById('txHistoryCard').style.display='none';}
function showPaymentModal(){document.getElementById('paymentModal').classList.remove('hidden');document.getElementById('entryDate').value=new Date().toISOString().split('T')[0];}
function closePaymentModal(){document.getElementById('paymentModal').classList.add('hidden');}
function savePaymentEntry(){const type=document.getElementById('entryType').value;const dist=document.getElementById('entryDist').value.trim();const state=document.getElementById('entryState').value.trim();const date=document.getElementById('entryDate').value;const amount=parseFloat(document.getElementById('entryAmount').value);const ref=document.getElementById('entryRef').value;if(!dist||!date||!amount){showToast('Fill required fields');return;}const db=getDB();(db.payments=db.payments||[]).push({id:Date.now(),dist,state,date,type,amount,ref});saveDB(db);closePaymentModal();renderPayments();showToast((type==='payment'?'Payment':'Entry')+' of '+fmtAmt(amount)+' saved for '+dist);}

// BACKUP
function backupFullDB(){const db=getDB();const blob=new Blob([JSON.stringify(db,null,2)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='teasense_backup_'+new Date().toISOString().split('T')[0]+'.json';a.click();showToast('Full backup downloaded');}
function restoreDB(){document.getElementById('restoreFile').click();}
function doRestore(input){const file=input.files[0];if(!file)return;const reader=new FileReader();reader.onload=e=>{try{const db=JSON.parse(e.target.result);saveDB(db);showToast('Database restored from backup');renderDashboard();}catch(err){showToast('Error: '+err.message);}};reader.readAsText(file);}
function exportToExcel(){
  const db=getDB();const type=document.getElementById('exportDataType').value;const from=document.getElementById('exportFrom').value;const to=document.getElementById('exportTo').value;
  const wb=XLSX.utils.book_new();const fd=(arr,dk='date')=>arr.filter(r=>(!from||(r[dk]||'')>=from)&&(!to||(r[dk]||'')<=to));
  function addSheet(name,arr){if(arr.length){const ws=XLSX.utils.json_to_sheet(arr);XLSX.utils.book_append_sheet(wb,ws,name);}}
  if(type==='all'||type==='daily_sale')addSheet('Daily Sales',fd(db.dailySales));
  if(type==='all'||type==='ss_dist')addSheet('SS Billing',fd(db.ssBills));
  if(type==='all'||type==='dist_stock')addSheet('Dist Stocks',fd(db.distStocks));
  if(type==='all'||type==='ss_stock')addSheet('SS Stocks',fd(db.ssStocks||[]));
  if(type==='all'||type==='payments')addSheet('Payments',fd(db.payments||[]));
  if(wb.SheetNames.length===0){showToast('No data for selected filters');return;}
  XLSX.writeFile(wb,'teasense_export_'+type+'_'+new Date().toISOString().split('T')[0]+'.xlsx');showToast('Excel export downloaded');
}
function downloadStockReport(){const db=getDB();const type=document.getElementById('stockExportType').value;const entity=document.getElementById('stockExportEntity').value.trim();const from=document.getElementById('stockExportFrom').value;const to=document.getElementById('stockExportTo').value;const arr=(type==='ss'?(db.ssStocks||[]):db.distStocks).filter(r=>(!entity||(type==='ss'?r.ss:r.dist)===entity)&&(!from||r.date>=from)&&(!to||r.date<=to));if(!arr.length){showToast('No stock data for selected filters');return;}const wb=XLSX.utils.book_new();const ws=XLSX.utils.json_to_sheet(arr);XLSX.utils.book_append_sheet(wb,ws,'Stock Report');XLSX.writeFile(wb,'teasense_stock_'+type+'_'+(entity||'all')+'_'+new Date().toISOString().split('T')[0]+'.xlsx');showToast('Stock report downloaded');}
function renderUploadHistory(){const db=getDB();const list=document.getElementById('uploadHistoryList');if(!db.uploadLog||!db.uploadLog.length){list.innerHTML='<div class="empty-state"><p>No uploads yet</p></div>';return;}const tl={daily_sale:'Daily Sale',dist_retail:'Dist Billing',ss_dist:'SS Billing',stock:'Stock Report'};list.innerHTML=db.uploadLog.slice(0,30).map(u=>'<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid var(--cream-dk)"><div><div style="font-size:13px;font-weight:500">'+u.filename+'</div><div style="font-size:11px;color:var(--text-muted)">'+(tl[u.type]||u.type)+' • '+u.records+' records</div></div><div style="font-size:11px;color:var(--text-muted)">'+new Date(u.date).toLocaleDateString('en-IN')+'</div></div>').join('');}
function exportTable(tableId){const table=document.getElementById(tableId);if(!table)return;const wb=XLSX.utils.book_new();const ws=XLSX.utils.table_to_sheet(table);XLSX.utils.book_append_sheet(wb,ws,'Export');XLSX.writeFile(wb,'teasense_'+tableId+'_'+new Date().toISOString().split('T')[0]+'.xlsx');showToast('Exported to Excel');}

// UTILS
function fmtAmt(n){if(!n||isNaN(n))return'₹0';if(n>=1e7)return'₹'+(n/1e7).toFixed(2)+'Cr';if(n>=1e5)return'₹'+(n/1e5).toFixed(2)+'L';return'₹'+Number(n).toLocaleString('en-IN',{maximumFractionDigits:0});}
function fmtAmt2(n){if(!n||isNaN(n))return'—';return'₹'+Number(n).toFixed(2);}
function fmtKgs(n){if(!n||isNaN(n))return'0 Kg';if(n>=1000)return(n/1000).toFixed(2)+' MT';return Number(n).toFixed(1)+' Kg';}
function pct(p,t){if(!t)return'0';return((p/t)*100).toFixed(1);}
function sumKgs(arr){return arr.reduce((s,r)=>s+(r.kgs||0),0);}
function showToast(msg){const t=document.getElementById('toast');t.textContent=msg;t.classList.remove('hidden');clearTimeout(window._tt);window._tt=setTimeout(()=>t.classList.add('hidden'),3800);}
