'use strict';
const M=window.DashboardModel,$=id=>document.getElementById(id),F=new Intl.NumberFormat('vi-VN',{minimumFractionDigits:1,maximumFractionDigits:1}),I=new Intl.NumberFormat('vi-VN',{maximumFractionDigits:0});
const fmt=v=>M.finite(v)?F.format(v):'—',bn=v=>M.finite(v)?v/1e9:null,esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const COLORS=['#2580ca','#16a69e','#8496d1','#e5ae4d','#54b8d7','#977cba','#a1bb85','#e68e7c','#6492b3','#5fc0b2','#a695c4'];
const state={book:null,targets:null,report:null,handle:null,url:'',busy:false,charts:{},cumulativeMonths:[]};let db;let nativeOffline=false,nativeSource=null;
const offlineReport=document.documentElement.dataset.offlineReport==='true';
const defaultReportUrl=/^https?:$/.test(location.protocol)?document.documentElement.dataset.reportUrl||'':'';
function toast(s){$('toast').textContent=s;$('toast').hidden=false;clearTimeout(toast.timer);toast.timer=setTimeout(()=>$('toast').hidden=true,6000);}
function settingsMessage(s){$('settings-message').textContent=s;}
const drive=window.DashboardDrive;
const isDriveSource=source=>source?.kind==='google-drive';
$('drive-client').value=drive.savedClient();
async function connectDrive(reuseGrant = false){
 if(state.busy)return;
 const clientId=reuseGrant?drive.savedClient():$('drive-client').value.trim();
 setBusy(true);
 try{
  await drive.authorize(clientId,{reuseGrant});
 }catch(e){
  settingsMessage(e.message);
  if(reuseGrant)toast(e.message+' Bạn có thể thử lại trong Cài đặt dữ liệu.');
  return;
 }finally{setBusy(false);}
 await scanReports(drive.source,true);
}
$('connect-drive').onclick=()=>connectDrive();
$('welcome').querySelector('form').addEventListener('submit',()=>{
 if(isDriveSource(state.folder)&&drive.savedClient()&&!drive.connected())connectDrive(true);
});
function openSettings(){$('settings-dialog').showModal();}
$('settings').onclick=$('settings-side').onclick=openSettings;document.querySelectorAll('.open-settings').forEach(x=>x.onclick=openSettings);
$('close-settings').onclick=$('done-settings').onclick=()=>$('settings-dialog').close();$('close-detail').onclick=()=>$('detail-dialog').close();
for(const dialog of document.querySelectorAll('dialog'))dialog.addEventListener('click',e=>{if(e.target===dialog){const r=dialog.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)dialog.close();}});
function openDB(){return new Promise((resolve,reject)=>{if(!window.indexedDB)return reject(Error('Không hỗ trợ lưu trình duyệt.'));const q=indexedDB.open('dong-nai-revenue-v31',1);q.onupgradeneeded=()=>q.result.createObjectStore('state');q.onsuccess=()=>{db=q.result;resolve();};q.onerror=()=>reject(q.error);});}
function get(key){return new Promise((resolve,reject)=>{const q=db.transaction('state').objectStore('state').get(key);q.onsuccess=()=>resolve(q.result);q.onerror=()=>reject(q.error);});}
function put(key,value){return new Promise((resolve,reject)=>{const t=db.transaction('state','readwrite');t.objectStore('state').put(value,key);t.oncomplete=resolve;t.onerror=()=>reject(t.error);t.onabort=()=>reject(t.error);});}
async function persist(){if(db)await put('sources',nativeOffline?{reportUnit:$('report-target-unit').value}:{book:isDriveSource(state.folder)?null:state.book,reportUnit:$('report-target-unit').value,folder:state.folder,entries:isDriveSource(state.folder)?[]:state.entries,handle:state.handle,url:state.url});}
async function fileBook(file){const w=XLSX.read(await file.arrayBuffer(),{type:'array'});return {historySchema:3,name:file.name,readAt:new Date().toISOString(),date1904:!!w.Workbook?.WBProps?.date1904,sheets:w.SheetNames.filter(name=>['so thu theo don vi','chi tieu nam','thu noi dia','lich su chot thang','lich su tong so thu','thue thanh pho dong nai','thue co so 1'].includes(M.norm(name))||M.categorySheet(name)||M.cumulativeSheetYear(name)||!w.SheetNames.some(sheet=>M.norm(sheet)==='so thu theo don vi')).map(name=>({name,rows:XLSX.utils.sheet_to_json(w.Sheets[name],{header:1,raw:true,defval:null,blankrows:false})}))};}
function reportYear(name){
 if(name.startsWith('~$')||!/\.xlsx$/i.test(name))return null;
 const years=[...new Set(name.match(/20\d{2}/g)||[])];
 return years.length===1?Number(years[0]):null;
}
function excelCandidate(name){return !name.startsWith('~$')&&/\.xlsx$/i.test(name);}
function folderPeriods(entries){
 const periods=new Map(),closed=new Map();
 const ordered=[...entries].sort((a,b)=>a.date.localeCompare(b.date)||a.modified-b.modified||a.book.name.localeCompare(b.book.name));
 for(const entry of ordered){
  const month=entry.date.slice(0,7);
  const live=M.readReport(entry.book);
  for(const [key,record] of M.closingPeriods(entry.book,live)){
   if(key.slice(0,4)!==String(entry.year)||key>month)continue;
   const prior=closed.get(key);
   if(prior){
    const best=(prior.record.phase||0)>(record.phase||0)?prior.record:record;
    const other=best===record?prior.record:record;
    record.values={...other.values,...best.values};
    record.phase=best.phase;
   }
   closed.set(key,{entry,record});
  }
  periods.set(month,{entry,live:true});
 }
 const latest=ordered.at(-1);
 for(const [key,{entry}] of closed){
  if(key!==latest?.date.slice(0,7))periods.set(key,{entry,live:false});
 }
 return {periods,closed};
}
async function scanReports(source,interactive){
 if(state.busy)return;
 setBusy(true);
 try{
  const files=[];
  if(isDriveSource(source)){
   files.push(...await drive.listFiles(source.folderId));
  }else if(typeof source==='string'){
   const base=new URL(source,location.href);
   if(!/^https?:$/.test(base.protocol)||!base.pathname.endsWith('/'))throw Error('Nhập URL thư mục IIS kết thúc bằng /.');
   const response=await fetch(base,{cache:'no-store'});
   if(!response.ok)throw Error(nativeOffline?'Chưa đọc được thư mục Excel đã lưu (HTTP '+response.status+'). Kiểm tra ổ đĩa/mạng hoặc chọn lại thư mục.':'Không đọc được danh sách thư mục IIS (HTTP '+response.status+').');
   const html=new DOMParser().parseFromString(await response.text(),'text/html');
   const seen=new Set();
   for(const link of html.querySelectorAll('a[href]')){
    const url=new URL(link.getAttribute('href'),base);
    if(url.origin!==base.origin||new URL('.',url).pathname!==base.pathname||seen.has(url.pathname))continue;
    const name=decodeURIComponent(url.pathname.split('/').pop());
    if(!excelCandidate(name))continue;
    seen.add(url.pathname);
    files.push({name,getFile:async()=>{
     const r=await fetch(url,{cache:'no-store'});
     if(!r.ok)throw Error('Không đọc được '+name+' (HTTP '+r.status+').');
     return new File([await r.blob()],name,{lastModified:Date.parse(r.headers.get('Last-Modified'))||0});
    }});
   }
  }else{
   let permission=await source.queryPermission({mode:'read'});
   if(permission!=='granted'&&interactive)permission=await source.requestPermission({mode:'read'});
   if(permission!=='granted')throw Error('Bấm Cập nhật để cho phép Chrome đọc lại thư mục.');
   for await(const item of source.values())if(item.kind==='file'&&excelCandidate(item.name))files.push(item);
  }
  const previous=source===state.folder?state.entries||[]:[];
  const result=[],skipped=[];
  for(const item of files){
   const old=previous.find(entry=>entry.book.name===item.name&&entry.revision===item.revision);
   if(isDriveSource(source)&&old?.book.historySchema===3&&old.revision===item.revision&&old.modified===item.modified&&old.size===item.size){result.push(old);continue;}
   const file=await item.getFile(),year=reportYear(file.name);
   if(typeof source!=='string'&&!interactive&&old?.book.historySchema===3&&old.modified===file.lastModified&&old.size===file.size){result.push(old);continue;}
   try{
    const book=await fileBook(file);
    if(!book.sheets.some(sheet=>M.norm(sheet.name)==='so thu theo don vi')){skipped.push(file.name);continue;}
    validateReport(book);
    const report=M.readReport(book);
    if(year&&report.date.year!==year)throw Error('Năm trong tên file khác năm báo cáo');
    result.push({year:year??report.date.year,date:revenueDate(report),book,modified:file.lastModified,size:file.size,revision:item.revision});
   }catch(e){
    skipped.push(file.name+' ('+e.message+')');
   }
  }
  if(!result.length)throw Error('Chưa có file báo cáo hợp lệ mang năm trong tên. '+skipped.join(', '));
  const changed=result.length!==previous.length||result.some(entry=>!previous.includes(entry));
  if(changed||interactive||state.folder!==source){
   state.folder=source;state.entries=result;state.handle=null;state.url='';
   $('report-url').value=typeof source==='string'?source:'';
   state.book=folderPeriods(result).periods.get(result.map(entry=>entry.date.slice(0,7)).sort().at(-1)).entry.book;
   render();await persist();
  }
  const message=skipped.length?'Bỏ qua file không hợp lệ: '+skipped.join(', '):'';
  settingsMessage(message);
  if(interactive)toast(message||'Đã liên kết '+result.length+' file báo cáo.');
 }catch(e){if(isDriveSource(source)){settingsMessage(e.message);$('updated-at').title=e.message;if(!state.book)renderEmpty(e.message);}else if(source===state.folder||!state.book)syncError(e.message);else settingsMessage(e.message);if(interactive)toast(e.message);}
 finally{setBusy(false);}
}
$('link-folder').onclick=async()=>{
 if(nativeOffline)return chooseNative('folder');
 if(!window.showDirectoryPicker){settingsMessage('Để chọn thư mục trên máy, mở bằng Chrome qua HTTPS hoặc bản Offline. Với IIS, nhập URL thư mục kết thúc bằng /.');return;}
 try{await scanReports(await window.showDirectoryPicker({mode:'read'}),true);}catch(e){if(e.name!=='AbortError')settingsMessage(e.message);}
};
function setBusy(value){state.busy=value;['link-folder','pick-report','link-report','refresh','connect-url','save-folder-path','connect-drive','drive-client'].forEach(id=>$(id).disabled=value);}
async function importFile(file,handle=null){if(state.busy)return;setBusy(true);try{const book=await fileBook(file);validateReport(book);state.folder=null;state.entries=[];state.book=book;state.handle=handle;state.fileStamp=handle?file.lastModified+':'+file.size:null;state.url='';$('report-url').value='';render();await persist();toast('Đã đọc '+file.name);settingsMessage('');}catch(e){settingsMessage(e.message);toast(e.message);}finally{setBusy(false);}}
$('pick-report').onclick=()=>{if(nativeOffline)return chooseNative('file');$('file-input').value='';$('file-input').click();};
$('file-input').onchange=e=>{const file=e.target.files[0];if(file)importFile(file);};
$('link-report').onclick=async()=>{if(nativeOffline)return chooseNative('file');if(!window.showOpenFilePicker){$('report-url').closest('details').open=true;settingsMessage('Để tự cập nhật qua IIS, nhập đường dẫn web của file Excel ở mục bên dưới.');return;}try{const [h]=await window.showOpenFilePicker({types:[{description:'Excel',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}],multiple:false});await importFile(await h.getFile(),h);}catch(e){if(e.name!=='AbortError')settingsMessage(e.message);}};
$('report-target-unit').onchange=async()=>{try{render();await persist();}catch(e){settingsMessage(e.message);}};
function validateReport(book){
 const report=M.readReport(book);
 M.reportTargets(book,$('report-target-unit').value,report.date.year);
}
function syncError(message){
 settingsMessage(message);
 state.book=null;state.entries=[];renderEmpty(message);
 $('updated-at').textContent='Chưa cập nhật được Excel';
 $('updated-at').title=message;
}
function resolveReportUrl(url){
 if(/^[a-z]:|^\\\\|^file:/i.test(url)){
  throw Error('IIS cần đường dẫn web của file Excel, ví dụ /baocao/BaoCaoThu_TongHop.xlsx.');
 }
 const parsed=new URL(url,location.href);
 if(!/^https?:$/.test(parsed.protocol))throw Error('Đường dẫn Excel cần dùng HTTP/HTTPS.');
 return parsed;
}
async function connectUrl(url,interactive){
 if(url.trim().endsWith('/'))return scanReports(url,interactive);
 if(state.busy)return;
 setBusy(true);
 const replacingSource=url!==state.url;
 try{
  const parsed=resolveReportUrl(url);
  const filename=nativeOffline&&nativeSource?.name?nativeSource.name:decodeURIComponent(parsed.pathname.split('/').pop()||'BaoCaoThu.xlsx');
  parsed.searchParams.set('_updated',Date.now());
  const response=await fetch(parsed.href,{cache:'no-store',signal:AbortSignal.timeout(20000)});
  if(!response.ok)throw Error(offlineReport
   ?'Không đọc được file Excel đã chọn (HTTP '+response.status+'). Kiểm tra file ở đường dẫn cũ hoặc chạy Chon_lai_file_Excel.cmd.'
   :'HTTP '+response.status+' khi đọc '+filename+'. Kiểm tra đường dẫn và thử mở file Excel trực tiếp qua IIS.');
  const book=await fileBook(new File([await response.blob()],filename));
  validateReport(book);
  state.folder=null;state.entries=[];state.book=book;
  state.url=url;
  state.handle=null;
  $('report-url').value=url;
  render();
  settingsMessage('');
  try{await persist();}catch{settingsMessage('Đã đọc Excel nhưng trình duyệt không lưu được liên kết.');}
  if(interactive)toast('Đã cập nhật từ '+filename);
 }catch(e){
  const message=e.name==='TimeoutError'?'Nguồn Excel phản hồi quá lâu. Trang sẽ thử lại nếu nguồn đã được liên kết.':'Không đọc được Excel. '+e.message;
  if(replacingSource)settingsMessage(message);
  else syncError(message);
  if(interactive)toast(message);
 }finally{setBusy(false);}
}
$('connect-url').onclick=()=>{
 if(nativeOffline){settingsMessage('Bản Offline dùng nguồn Excel đã lưu trong Windows. Hãy chọn Excel hoặc liên kết thư mục.');return;}
 const url=$('report-url').value.trim();
 if(url)connectUrl(url,true);
};
async function readNativeSource(){
 let r;
 try{r=await fetch('/__source',{cache:'no-store',signal:AbortSignal.timeout(5000)});}
 catch{throw Error('Không liên lạc được bộ mở Dashboard. Hãy chạy lại Mo_Dashboard.exe.');}
 if(!r.ok)throw Error('Không liên lạc được bộ mở Dashboard. Hãy chạy lại Mo_Dashboard.exe.');
 const status=await r.json();
 if(status.service!=='DashboardThuDongNaiOffline'||!['none','file','folder'].includes(status.mode))throw Error('Không nhận diện được bộ mở Dashboard.');
 return status;
}
function setNativeMode(){
 nativeOffline=true;
 $('report-url').closest('details').hidden=true;
 $('native-folder-path').hidden=false;
 $('clear-saved').textContent='Đọc lại nguồn đã lưu';
 $('settings-dialog').querySelector('.privacy-note').textContent='Đường dẫn Excel được lưu trong hồ sơ Windows, dùng lại khi mở máy hoặc đổi port. Dữ liệu chỉ được đọc trên máy này.';
}
$('save-folder-path').onclick=async()=>{
 if(!nativeOffline||state.busy)return;
 const path=$('folder-path').value.trim();
 if(!path){settingsMessage('Nhập đường dẫn thư mục Excel trước.');return;}
 setBusy(true);let saved=false;
 try{
  const r=await fetch('/__source/set-folder?path='+encodeURIComponent(path),{method:'POST',headers:{'X-Dashboard-Source':'choose'},cache:'no-store'});
  const result=await r.json();
  if(!r.ok||!result.selected)throw Error(result.message||'Không lưu được đường dẫn.');
  saved=true;settingsMessage('Đã lưu đường dẫn thư mục Excel.');
 }catch(e){settingsMessage(e.message);toast(e.message);}
 finally{setBusy(false);}
 if(saved){state.entries=[];state.book=null;renderEmpty('Đang đọc nguồn Excel vừa liên kết…');await refresh(true);}
};
$('folder-path').addEventListener('keydown',event=>{if(event.key==='Enter'){event.preventDefault();$('save-folder-path').click();}});
async function chooseNative(kind){
 if(state.busy)return;
 setBusy(true);
 settingsMessage('Hãy chọn '+(kind==='folder'?'thư mục':'file Excel')+' trong cửa sổ Windows.');
 let selected=false;
 try{
  const response=await fetch('/__source/pick-'+kind,{method:'POST',headers:{'X-Dashboard-Source':'choose'},cache:'no-store'});
  if(!response.ok)throw Error('Không mở/lưu được nguồn Excel. Có thể dùng Chon_lai_file_Excel.cmd hoặc Chon_thu_muc_Excel.cmd.');
  selected=(await response.json()).selected;
  settingsMessage('');
 }catch(e){settingsMessage(e.message);toast(e.message);}
 finally{setBusy(false);}
 if(selected){$('folder-path').value='';state.entries=[];state.book=null;renderEmpty('Đang đọc nguồn Excel vừa liên kết…');await refresh(true);}
}
async function refresh(interactive=false){
 if(state.busy)return;
 if(nativeOffline){
  setBusy(true);
  let status;
  try{status=await readNativeSource();}
  catch(e){syncError(e.message);if(interactive)toast(e.message);return;}
  finally{setBusy(false);}
  if(nativeSource&&(nativeSource.mode!==status.mode||(nativeSource.path&&status.path&&nativeSource.path!==status.path))){state.book=null;state.entries=[];renderEmpty('Đang đọc nguồn Excel mới…');if(document.activeElement!==$('folder-path'))$('folder-path').value='';}
  nativeSource=status;
  $('saved-folder-path').textContent=status.mode==='folder'?'Đường dẫn đã lưu: '+(status.path||status.name):'Chưa lưu đường dẫn thư mục.';
  if(document.activeElement!==$('folder-path')&&!$('folder-path').value)$('folder-path').value=status.mode==='folder'?(status.path||''):'';
  state.handle=null;
  state.folder=status.mode==='folder'?'/reports/':null;
  state.url=status.mode==='file'?'/BaoCaoThu_TongHop.xlsx':'';
  if(!status.available){
   syncError(status.mode==='none'?'Chưa chọn nguồn Excel. Hãy vào Cài đặt dữ liệu để chọn.':'Không tìm thấy '+(status.mode==='folder'?'thư mục ':'file Excel ')+status.name+'. Kiểm tra ổ đĩa/mạng hoặc chọn lại nguồn. Dashboard sẽ tự thử lại sau 30 giây.');
   if(interactive)toast($('updated-at').title);
   return;
  }
  if(state.folder)return scanReports(state.folder,interactive);
  if(state.url)return connectUrl(state.url,interactive);
  return;
 }
 if(isDriveSource(state.folder)&&!drive.connected()){
  if(interactive&&drive.savedClient())return connectDrive(true);
  const message='Bấm Vào ngay hoặc Cập nhật để kết nối lại Google Drive.';
  settingsMessage(message);
  if(!state.book)renderEmpty(message);
  if(interactive)openSettings();
  return;
 }
 if(state.folder)return scanReports(state.folder,interactive);
 if(state.url)return connectUrl(state.url,interactive);
 const handle=state.handle;
 if(!handle){
  if(interactive){$('report-url').closest('details').open=true;openSettings();}
  return;
 }
 setBusy(true);
 try{
  let permission=await handle.queryPermission({mode:'read'});
  if(permission!=='granted'&&interactive)permission=await handle.requestPermission({mode:'read'});
  if(permission!=='granted')throw Error('Cần cấp lại quyền đọc. Bấm Cập nhật để chọn Cho phép.');
  const file=await handle.getFile();
  const stamp=file.lastModified+':'+file.size;
  if(stamp===state.fileStamp&&!interactive&&!$('updated-at').title)return;
  const book=await fileBook(file);
  validateReport(book);
  state.folder=null;state.entries=[];state.book=book;
  render();
  state.fileStamp=stamp;
  settingsMessage('');
  try{await persist();}catch{settingsMessage('Đã đọc Excel nhưng trình duyệt không lưu được liên kết.');}
  if(interactive)toast('Đã cập nhật từ '+file.name);
 }catch(e){
  const message=e.name==='NotFoundError'?'Không còn thấy file đã liên kết. Kiểm tra tên file hoặc chọn lại file trong thư mục cũ.':e.message;
  syncError(message);
  if(interactive)toast(message);
 }finally{setBusy(false);}
}
$('refresh').onclick=()=>refresh(true);
setInterval(()=>{if(document.visibilityState==='visible')refresh();},30000);
document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible')refresh();});
$('clear-saved').onclick=async()=>{
 if(state.busy)return;
 if(nativeOffline){state.book=null;state.entries=[];state.fileStamp=null;await refresh(true);return;}
 drive.clearToken();
 state.folder=null;state.entries=[];state.book=null;
 state.targets=null;
 state.handle=null;
 state.fileStamp=null;
 state.url=defaultReportUrl;
 $('report-url').value=state.url;
 render();
 settingsMessage('');
 await persist();
 if(state.url)refresh();
 toast('Đã xóa nguồn đã nhập.');
};
const navLinks = [...document.querySelectorAll('.sidebar nav a')];
function updateCurrentSection(){
 const current = navLinks.find(link=>link.hash===location.hash) ?? navLinks[0];
 for(const link of navLinks){
  link.classList.toggle('active',link===current);
  if(link===current)link.setAttribute('aria-current','location');
  else link.removeAttribute('aria-current');
 }
}
window.addEventListener('hashchange',updateCurrentSection);
updateCurrentSection();
Chart.defaults.font.family="'Noto Sans', 'Segoe UI', Arial, sans-serif";Chart.defaults.font.size=12;Chart.defaults.plugins.legend.display=false;Chart.defaults.plugins.tooltip.padding=14;Chart.defaults.plugins.tooltip.cornerRadius=9;Chart.defaults.plugins.tooltip.titleFont={size:14,weight:'bold'};Chart.defaults.plugins.tooltip.bodyFont={size:12};
const themeRoot=document.documentElement;
const themeButton=$('theme-toggle');
const THEME_ICON_MOON=`<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M20.9 13.4A9 9 0 0 1 10.6 3.1 9 9 0 1 0 20.9 13.4Z"/></svg>`;
const THEME_ICON_SUN=`<svg aria-hidden="true" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2.2M12 19.8V22M4.93 4.93l1.56 1.56M17.51 17.51l1.56 1.56M2 12h2.2M19.8 12H22M4.93 19.07l1.56-1.56M17.51 6.49l1.56-1.56"/></svg>`;
function themeColor(light,dark){
 return themeRoot.dataset.theme==='dark'?dark:light;
}
function updateThemeButton(){
 const dark=themeRoot.dataset.theme==='dark';
 themeButton.setAttribute('aria-pressed',dark);
 themeButton.setAttribute('aria-label',dark?'Bật nền sáng':'Bật nền tối');
 themeButton.setAttribute('title',dark?'Bật nền sáng':'Bật nền tối');
 themeButton.innerHTML=dark?THEME_ICON_SUN:THEME_ICON_MOON;
}
function updateChartTheme(){
 updateThemeButton();
 Chart.defaults.color=themeColor('#879fb5','#acbfd3');
 Chart.defaults.plugins.tooltip.backgroundColor=themeColor('#123955','#213b56');
}
updateChartTheme();
themeButton.addEventListener('click',()=>{
 themeRoot.dataset.theme=themeColor('dark','light');
 try{localStorage.setItem('dong-nai-dashboard-theme',themeRoot.dataset.theme);}catch{}
 updateChartTheme();
 if(state.report){
  renderAnnualRevenue();
  renderChartsTable();
  renderMonthly();
  renderShare();
 }
});
// All horizontal lines share the actual label exclusion rectangles on each frame.
function rankingLabelRects(chart){
 const {ctx,chartArea:area}=chart;
 const values=chart.data.datasets[0].data;
 const bars=chart.getDatasetMeta(0).data;
 ctx.save(); ctx.font='800 12px "Noto Sans", "Segoe UI", sans-serif';
 ctx.textAlign='center';ctx.textBaseline='bottom';
 const maxWidth=Math.max(1,Math.min(88,area.width/Math.max(1,values.length)-4));
 const result=bars.flatMap((bar,i)=>{
  const value=values[i];
  if(!bar||!M.finite(value)||!M.finite(bar.x)||!M.finite(bar.y))return [];
  const label=fmt(value)+'%', y=bar.y-7;
  const metrics=ctx.measureText(label),w=Math.min(metrics.width,maxWidth);
  const ascent=Math.max(15,metrics.actualBoundingBoxAscent||0),descent=Math.max(3,metrics.actualBoundingBoxDescent||0);
  return [{value,label,x:bar.x,y,width:maxWidth,left:bar.x-w/2-6,right:bar.x+w/2+6,top:y-ascent-5,bottom:y+descent+5}];
 });
 ctx.restore(); return result;
}
function drawRankingLine(ctx,area,y,boxes,color,dash,width){
 if(!M.finite(y)||y<area.top-0.01||y>area.bottom+0.01)return;
 const gaps=boxes.filter(b=>y>=b.top-width&&y<=b.bottom+width).sort((a,b)=>a.left-b.left);
 ctx.strokeStyle=color;ctx.lineWidth=width;ctx.setLineDash(dash);ctx.lineCap='butt';
 let x=area.left;ctx.beginPath();
 for(const gap of gaps){
  const end=Math.min(area.right,gap.left);
  if(end>x){ctx.moveTo(x,y);ctx.lineTo(end,y);}
  x=Math.max(x,gap.right);
 }
 if(x<area.right){ctx.moveTo(x,y);ctx.lineTo(area.right,y);}
 ctx.stroke();
}
const thresholdPlugin={
 id:'thresholdLabels',
 beforeDatasetsDraw(chart,args,opts){
  if(!opts?.active||!chart.scales.y1)return;
  const {ctx,chartArea:area}=chart,scale=chart.scales.y1;
  const boxes=rankingLabelRects(chart);
  ctx.save();
  scale.ticks.forEach((tick,i)=>drawRankingLine(ctx,area,scale.getPixelForTick(i),boxes,themeColor('#edf3f8','#34485e'),[],1));
  ctx.restore();
 },
 afterDatasetsDraw(chart,args,opts){
  if(!opts?.active||!chart.scales.y1)return;
  const {ctx,chartArea:area}=chart,scale=chart.scales.y1;
  const boxes=rankingLabelRects(chart);
  ctx.save();
  for(const line of opts.lines||[])drawRankingLine(ctx,area,scale.getPixelForValue(line.value),boxes,line.color,line.dash||[6,4],1.5);
  // Labels are always last, with an additional outline to preserve contrast.
  ctx.textAlign='center';ctx.textBaseline='bottom';ctx.font='800 12px "Noto Sans", "Segoe UI", sans-serif';
  for(const box of boxes){
   const status=benchmarkStatus(box.value,opts.benchmark);
   ctx.fillStyle=status==='below'?themeColor('#bc304a','#ff9fb0'):status==='met'?themeColor('#166534','#6bdc8c'):themeColor('#234865','#e1edf8');
   drawChartLabel(ctx,box.label,box.x,box.y,box.width);
  }
  ctx.restore();
 }
};
Chart.register(thresholdPlugin);
function drawChartLabel(ctx,text,x,y,maxWidth=Infinity){
 if(maxWidth<=0)return;
 const width=Math.min(ctx.measureText(text).width,maxWidth);
 ctx.save();
 ctx.strokeStyle=themeColor('#fffdf5','#16283b');
 ctx.lineWidth=3;
 ctx.lineJoin='round';
 ctx.strokeText(text,x,y,width);
 ctx.restore();
 ctx.fillText(text,x,y,width);
}
function barScale(values,referenceValues=[]){
 const known=values.filter(M.finite);
 const min=Math.min(0,...known);
 const max=Math.max(0,...known,...referenceValues.filter(M.finite));
 return {min,max:max>min?max:1};
}
function replaceChart(id,config){state.charts[id]?.destroy();state.charts[id]=new Chart($(id),config);}
function dashboardRows(){
 return M.enrich(state.report,state.targets);
}
function rankingBenchmark(){
 return M.progress(state.report.hasTreasury||state.report.historical?state.report.nsnnAnnual:null,state.targets?.total);
}
function benchmarkStatus(value,benchmark){
 if(!M.finite(value)||!M.finite(benchmark))return '';
 return value>=benchmark?'met':'below';
}
function showProgress(valueId,fillId,noteId,rate,budget,label='Dự toán năm'){
 $(valueId).textContent=M.finite(rate)?fmt(rate)+'%':'—';
 $(fillId).style.width=(M.finite(rate)?Math.max(0,Math.min(rate,100)):0)+'%';
 $(noteId).textContent=budget>0?`${label} ${fmt(bn(budget))} tỷ đồng`:`Chưa có ${label.toLowerCase()}`;
}
let selectedPeriod='';
$('global-year').onchange=()=>{
 const year=$('global-year').value;
 selectedPeriod=state.periodKeys.find(key=>key.startsWith(year+'-'));
 render();
};
$('global-month').onchange=()=>{selectedPeriod=$('global-month').value;render();};
function renderEmpty(message='Chưa có dữ liệu Excel nguồn. Hãy chọn file hoặc thư mục báo cáo.'){
 state.report=null;state.targets=null;state.periodKeys=[];
 for(const chart of Object.values(state.charts))chart.destroy();
 state.charts={};
 document.querySelector('main').classList.add('no-source-data');
 $('source-empty-message').textContent=message;
 $('report-year').textContent='—';$('source-date').textContent='Chưa có dữ liệu';$('top-date').textContent='Chưa có báo cáo';
 $('source-name').textContent='Thu nội địa không kể dầu thô - Kho bạc';
 for(const id of ['global-month','global-year']){$(id).replaceChildren(new Option('—',''));$(id).disabled=true;}
 $('report-status').textContent=message;$('targets-status').textContent='';$('updated-at').textContent=message;
}
function render(){
 if(!state.book){renderEmpty();return;}
 document.querySelector('main').classList.remove('no-source-data');
 $('global-month').disabled=false;$('global-year').disabled=false;
 const folder=state.folder&&state.entries?.length?folderPeriods(state.entries):null;
 let book=state.book,live=M.readReport(book),months=M.closingPeriods(book,live);
 const current=revenueDate(live).slice(0,7);
 state.periodKeys=folder?[...folder.periods.keys()].sort().reverse():[...new Set([current,...months.keys()])].filter(key=>key<=current).sort().reverse();
 if(selectedPeriod&&!state.periodKeys.includes(selectedPeriod))selectedPeriod='';
 const key=selectedPeriod||state.periodKeys[0];
 const selection=folder?.periods.get(key);
 if(selection){
  book=selection.entry.book;live=M.readReport(book);
  months=new Map([...folder.closed].map(([period,item])=>[period,item.record]));
 }
 const year=key.slice(0,4);
 $('global-year').replaceChildren(...[...new Set(state.periodKeys.map(key=>key.slice(0,4)))].map(y=>new Option(y,y)));
 $('global-year').value=year;
 $('global-month').replaceChildren(...state.periodKeys.filter(key=>key.startsWith(year+'-')).map(k=>new Option(k.slice(5)+(k===current?' · hiện tại':''),k)));
 $('global-month').value=key;
 const r=(selection?selection.live:key===current)?live:M.historicalReport(book,live,key,months);
 state.report=r;
 state.targets=r.date.year===live.date.year?M.reportTargets(book,$('report-target-unit').value,r.date.year):null;
 const monthTitle=r.historical?'tháng '+key.slice(5)+'/'+year:'tháng hiện tại';
 $('monthly-title').textContent='Tiến độ hoàn thành thu trong '+monthTitle;
 $('monthly-details-title').textContent='Chi tiết tiến độ thu '+monthTitle;
 $('monthly-nav-title').textContent='Tiến độ '+monthTitle;
 $('report-year').textContent=r.date.year;$('top-date').textContent='Báo cáo '+r.date.label;$('source-date').textContent='Số liệu đến ngày '+r.date.label;$('source-name').textContent='Thu nội địa không kể dầu thô - Kho bạc';
 $('period-title').textContent=`Số thu NSNN · Tháng ${r.date.month}/${r.date.year}`;
 $('kpi-period').textContent=fmt(bn(r.nsnnPeriod));$('kpi-nsnn').textContent=fmt(bn(r.nsnnAnnual));
 renderRevenueTrends(r);
 const changes=M.revenueDayChanges(r);
 renderDayChange('period-delta',changes.date,changes.period);
 renderDayChange('nsnn-delta',changes.date,changes.annual);
 if(r.historical){
  const note=`Lũy kế đến tháng ${r.date.month}/${r.date.year}`;
  $('period-delta').textContent=note;
  $('nsnn-delta').textContent=note;
  $('period-delta').title=M.finite(r.nsnnPeriod)?'':'Thiếu tổng lũy kế tháng này hoặc tháng trước trong Excel nguồn';
  $('nsnn-delta').title=M.finite(r.nsnnAnnual)?'':'Chưa đủ số liệu tổng NSNN trong Excel nguồn';
 }else{$('period-delta').title='';$('nsnn-delta').title='';}
 const overall=M.progress(r.hasTreasury||r.historical?r.nsnnAnnual:null,state.targets?.total);
 showProgress('kpi-rate','overall-fill','budget-note',overall,state.targets?.total);
 const dnlAnnual=r.dnl?.annual;
 $('kpi-dnl').textContent=fmt(bn(dnlAnnual));
 $('dnl-note').textContent=M.finite(dnlAnnual)
  ?'Lũy kế đến '+r.date.label
  :'Chưa có số thu lũy kế DNL trong báo cáo';
 $('report-status').textContent=(state.handle?'Đã liên kết · tự đọc mỗi 30 giây':state.url?(offlineReport?'Excel trên máy · tự cập nhật mỗi 30 giây':'Đọc từ IIS · tự cập nhật mỗi 30 giây'):'Đang dùng bản đã đọc')+' · '+r.source;$('targets-status').textContent=state.targets?'Chỉ tiêu năm · '+state.targets.source:'Chưa đọc được sheet Chỉ tiêu năm từ file báo cáo tổng hợp.';
 if(folder)$('report-status').textContent='Thư mục '+(nativeOffline?nativeSource?.name||state.folder:state.folder.name||state.folder)+' · '+state.entries.length+' file · '+book.name;
 $('updated-at').title='';
 $('updated-at').textContent='Đã đọc '+(state.book.readAt?new Date(state.book.readAt).toLocaleString('vi-VN'):'báo cáo '+r.date.label);
 renderAnnualRevenue();renderChartsTable();renderMonthly();renderShare();
}
function renderDayChange(id,date,difference){
 const label=date.split('-').reverse().join('/');
 const element=$(id);
 element.classList.toggle('positive',difference>0);
 element.classList.toggle('negative',difference<0);
 if(!M.finite(difference)){
  element.textContent='Chưa có số liệu để so với '+label;
 }else if(difference===0){
  element.textContent='Chưa thay đổi so với '+label;
 }else{
  const absolute=bn(Math.abs(difference));
  const value=absolute<.05?'dưới 0,1':fmt(absolute);
  element.textContent=(difference>0?'Tăng ':'Giảm ')+value+' tỷ đồng so với '+label;
 }
}
const barColors = {
 budget: ['#8bc2f3','#a2cff5'], actual: ['#8adac2','#a5e4cf'],
 amount: ['#82bff1','#99cef6'], dtpl: ['#76d4c4','#91ddce'],
 below: ['#f095a6','#f5aab6'],
 warning: ['#ffb475','#ffb475']
};
function barColor(context,key,horizontal=false){
 const [strong,light]=barColors[key];
 const {ctx,chartArea}=context.chart;
 if(!chartArea||context.active||strong===light)return strong;
 const {right,top}=chartArea;
 const axis=horizontal?'x':'y';
 const value=context.parsed?.[axis];
 const scale=context.chart.getDatasetMeta(context.datasetIndex).vScale;
 const base=scale.getBasePixel();
 const edge=horizontal?right:top;
 const end=M.finite(value)?scale.getPixelForValue(value):edge;
 const gradient=horizontal
  ?ctx.createLinearGradient(base,0,end,0)
  :ctx.createLinearGradient(0,base,0,end);
 gradient.addColorStop(0,strong);
 gradient.addColorStop(1,light);
 return gradient;
}
const annualRateFormat=new Intl.NumberFormat('vi-VN',{minimumFractionDigits:2,maximumFractionDigits:2});
$('annual-revenue-scope').onchange=()=>{if(state.report)renderAnnualUnits();};
function renderAnnualRevenue(){
 const r=state.report;
 const rows=M.revenueOverview(r,state.targets);
 $('annual-revenue-title').textContent='Tổng quan số thu NSNN năm '+r.date.year;
 $('annual-revenue-date').textContent='Lũy kế đến '+r.date.label+' · Tỷ đồng';
 const totalRate=M.progress(rows[0].annual,rows[0].dtpl);
 $('annual-revenue-rate').textContent=M.finite(totalRate)
  ? annualRateFormat.format(totalRate)+'% dự toán năm'
  : 'Chưa có dự toán năm để đối chiếu';
 $('annual-details-body').innerHTML=rows.map(row=>{
  const ratio=M.progress(row.annual,row.dtpl);
  const percent=M.finite(ratio)?annualRateFormat.format(ratio)+'%':'—';
  return '<tr><th scope="row">'+esc(row.name)+'</th><td>'+fmt(bn(row.dtpl))+
   '</td><td class="actual-cell">'+fmt(bn(row.annual))+'</td><td'+(ratio>=100?' class="ratio-met"':'')+'>'+
   percent+'</td></tr>';
 }).join('');
 renderAnnualChart('annual',rows,498);
 renderAnnualUnits();
}

function renderAnnualUnits(){
 const r=state.report,unitOptions=$('annual-unit-options');
 if(!unitOptions.children.length){
  for(const unit of r.rows)unitOptions.append(new Option(unit.name,'unit:'+unit.id));
 }
 const scope=$('annual-revenue-scope').value;
 const rows=dashboardRows().filter(unit=>scope==='all'||scope==='unit:'+unit.id||scope==='local'&&unit.id!==0);
 $('annual-units-date').textContent='Lũy kế đến '+r.date.label+' · Tỷ đồng';
 renderAnnualChart('annual-units',rows,0);
}

function renderAnnualChart(prefix,rows,minWidth){
 const rates=rows.map(row=>M.progress(row.annual,row.dtpl));
 const scale=barScale(rows.flatMap(row=>[bn(row.dtpl),bn(row.annual)]));
 const chartId=prefix+'-revenue-chart';
 $(chartId).setAttribute('aria-label',rows.map((row,index)=>
  row.name+': dự toán '+fmt(bn(row.dtpl))+', thực hiện '+fmt(bn(row.annual))+
   ' tỷ đồng'+(M.finite(rates[index])?', đạt '+annualRateFormat.format(rates[index])+' phần trăm':'')).join('; '));
 const missingActual=rows.filter(row=>!M.finite(row.annual));
 const note=$(prefix+'-data-note');
 note.hidden=missingActual.length===0;
 note.textContent=missingActual.length
  ? 'Chưa có số thực hiện: '+missingActual.map(row=>row.name).join(', ')+'.'
  : '';
 const fitAllUnits=prefix==='annual-units'&&rows.length>1;
 const wrapper=$(prefix+'-chart-wrap');
 wrapper.style.minWidth=minWidth+'px';
 wrapper.style.maxWidth=rows.length===1?'360px':'';
 wrapper.style.marginInline=rows.length===1?'auto':'';
 if(minWidth){
  const scroll=$(prefix+'-chart-scroll'),hint=$(prefix+'-scroll-hint');
  scroll.scrollLeft=0;
  hint.hidden=scroll.scrollWidth<=scroll.clientWidth;
  if(hint.hidden)scroll.removeAttribute('tabindex');
  else scroll.tabIndex=0;
 }

 const barGroupShare=.78;
 const valueLabels={
  id:'annualValueLabels',
  afterDatasetsDraw(chart){
   const {ctx,chartArea}=chart;
   const ratePoints=chart.getDatasetMeta(2).data;
   ctx.save();
   ctx.textAlign='center';
   ctx.textBaseline='bottom';
   const groupWidth=chartArea.width/rows.length;
   const valueLabelWidth=groupWidth*barGroupShare/2-2;
   for(const [i,row] of rows.entries()){
    const bars=[row.dtpl,row.annual].flatMap((value,j)=>{
     const bar=chart.getDatasetMeta(j).data[i];
     return bar&&M.finite(value)&&M.finite(bar.x)&&M.finite(bar.y)?[{x:bar.x,y:bar.y,value}]:[];
    });
    if(!bars.length)continue;
    ctx.font='700 11px "Noto Sans", "Segoe UI", sans-serif';
    ctx.fillStyle=themeColor('#234865','#e1edf8');
    for(const bar of bars){
     const label=fmt(bn(bar.value));
     if(!fitAllUnits||valueLabelWidth>=25){
      const pairWidth=bars.length===2?Math.abs(bars[0].x-bars[1].x)-5:Infinity;
      drawChartLabel(ctx,label,bar.x,bar.y-4,Math.min(pairWidth,fitAllUnits?valueLabelWidth:Infinity));
     }
    }
    const percent=rates[i],point=ratePoints[i];
    if(!M.finite(percent)||!point||point.skip||(fitAllUnits&&groupWidth<42))continue;
    ctx.font='800 12px "Noto Sans", "Segoe UI", sans-serif';
    const rateLabel=annualRateFormat.format(percent)+'%';
    const textWidth=Math.min(ctx.measureText(rateLabel).width,groupWidth-10);
    if(textWidth<=0)continue;
    const halfWidth=textWidth/2+4;
    let lineTop=point.y;
    for(const neighbor of [ratePoints[i-1],ratePoints[i+1]]){
     if(!neighbor||neighbor.skip||neighbor.x===point.x)continue;
     const fraction=Math.min(1,halfWidth/Math.abs(neighbor.x-point.x));
     lineTop=Math.min(lineTop,point.y+(neighbor.y-point.y)*fraction);
    }
    let labelY=Math.min(point.y-8,lineTop-5);
    for(const bar of bars){
     if(Math.abs(bar.y-4-labelY)<19)labelY=Math.min(labelY,bar.y-23);
    }
    labelY=Math.max(18,labelY);
    ctx.fillStyle=themeColor('#166534','#6bdc8c');
    drawChartLabel(ctx,rateLabel,point.x,labelY,textWidth);
   }
   ctx.restore();
  }
 };
 replaceChart(chartId,{
  type:'bar',
  data:{labels:rows.map(row=>row.short),datasets:[
   {label:'Số thu DTPL yêu cầu',order:1,data:rows.map(row=>bn(row.dtpl)),backgroundColor:c=>barColor(c,'budget')},
   {label:'Số thu lũy kế',order:1,data:rows.map(row=>bn(row.annual)),backgroundColor:c=>barColor(c,'actual')},
   {type:'line',label:'% hoàn thành dự toán',yAxisID:'completion',data:rates,spanGaps:false,
    borderColor:themeColor('#166534','#6bdc8c'),borderWidth:2.5,pointBackgroundColor:themeColor('#166534','#6bdc8c'),pointBorderColor:themeColor('#fff','#16283b'),
    pointBorderWidth:1.5,pointRadius:4,pointHoverRadius:6}
  ]},
  plugins:[valueLabels],
  options:{
   responsive:true,maintainAspectRatio:false,layout:{padding:{top:44,left:5,right:12}},
   animation:{duration:matchMedia('(prefers-reduced-motion: reduce)').matches?0:250},
   interaction:{mode:'index',intersect:false},
   datasets:{bar:{borderRadius:6,...(fitAllUnits?{categoryPercentage:barGroupShare,barPercentage:.84}:{barThickness:prefix==='annual'?40:36})}},
   plugins:{tooltip:{callbacks:{
    title:items=>rows[items[0].dataIndex].name,
    label:item=>item.dataset.type==='line'
     ?item.dataset.label+': '+annualRateFormat.format(item.parsed.y)+'%'
     :item.dataset.label+': '+fmt(item.parsed.y)+' tỷ đồng'
   }}},
   scales:{
    x:{grid:{display:false},border:{display:false},ticks:{
     autoSkip:false,maxRotation:0,color:themeColor('#456580','#bad0e4'),
     font:({chart})=>({size:fitAllUnits&&chart.width<600?9:12,weight:prefix==='annual-units'?600:400}),
     callback:function(value,index){
      const name=rows[index].short;
      if(!fitAllUnits||this.chart.width>=600)return name;
      return name.startsWith('TCS ')?name.split(' '):['VP','TP'];
     }
    }},
    y:{...scale,border:{display:false,dash:[3,4]},grid:{color:themeColor('#edf3f9','#34485e')},
     ticks:{includeBounds:false,maxTicksLimit:5,color:themeColor('#55718a','#b4c9dd'),callback:value=>I.format(value)}},
    completion:{type:'linear',position:'right',display:rates.some(M.finite),beginAtZero:true,suggestedMax:100,
     grid:{drawOnChartArea:false},border:{display:false},
     ticks:{maxTicksLimit:5,color:themeColor('#166534','#6bdc8c'),callback:value=>I.format(value)+'%'}}
   }
  }
 });
}
$('ranking-mode').onchange=()=>{if(state.report)renderChartsTable();};
const dtplRankingTitle='Xếp hạng theo tỉ lệ hoàn thành DTPL cả năm của VP Thuế TP và 10 Thuế cơ sở';
function renderChartsTable(){
 const r=state.report,cumulative=$('ranking-mode').value==='cumulative';
 const overall=cumulative?null:rankingBenchmark();
 const key=cumulative?'cumulative':'dtplRate';
 const rows=M.rank(dashboardRows().map(row=>({...row,cumulative:row.annual})),key)
  .map((row,index)=>({...row,rank:row.rank===null?null:index+1,status:benchmarkStatus(row.dtplRate,overall)}));
 const monthLabel=' đến '+r.date.label;
 const closeLabel='';
 $('compare-title').textContent=cumulative?'Xếp hạng số thu lũy kế'+monthLabel:dtplRankingTitle;
 $('compare-description').textContent=cumulative
  ?('VP Thuế TP và 10 Thuế cơ sở · Tỷ đồng'+closeLabel)
  :('Số thu lũy kế đến '+r.date.label+' · VP Thuế TP và 10 Thuế cơ sở.'+
    (M.finite(overall)?' Đường cam = tổng thu NSNN lũy kế / tổng dự toán năm.':''));
 $('ranking-key').hidden=!M.finite(overall);
 const series=cumulative?'Số thu lũy kế':'Hoàn thành DTPL';
 $('ranking-series-label').textContent=series;
 $('comparison-chart').setAttribute('aria-label',$('compare-title').textContent);
 const values=rows.map(row=>cumulative?bn(row.cumulative):row.dtplRate);
 const datasets=[{
  label:series,data:values,yAxisID:'y1',
  borderRadius:8,maxBarThickness:36,categoryPercentage:.77,barPercentage:.84,
  backgroundColor:context=>{
   const status=rows[context.dataIndex]?.status;
   return barColor(context,status==='below'?'below':status==='met'?'dtpl':cumulative?'actual':'amount');
  }
 }];
 const lines=cumulative?[]:[{value:100,label:'Đạt chỉ tiêu năm · 100%',color:themeColor('#438cb9','#8ed0fa')}];
 if(M.finite(overall))lines.push({value:overall,label:'Đạt bình quân DTPL · '+fmt(overall)+'%',color:themeColor('#a84815','#ffc093'),dash:[3,4]});
 const thresholdLegend=$('ranking-threshold-legend');
 thresholdLegend.hidden=!lines.length;
 thresholdLegend.replaceChildren(...lines.map(line=>{
  const item=document.createElement('span');
  item.className='ranking-threshold-item';item.style.color=line.color;
  const sample=document.createElement('i');sample.setAttribute('aria-hidden','true');
  item.append(sample,document.createTextNode(line.label));return item;
 }));
 const yRange=barScale(values,lines.map(line=>line.value));
 $('chart-empty-text').textContent=cumulative?'Chưa có số liệu lũy kế theo tháng trong file báo cáo.':'Chưa có số liệu dự toán cho phạm vi này.';
 $('chart-empty').hidden=values.some(M.finite);
 const unit=cumulative?' tỷ đồng':'%';
 replaceChart('comparison-chart',{
  type:'bar',data:{labels:rows.map(row=>row.short),datasets},
  options:{
   responsive:true,maintainAspectRatio:false,layout:{padding:{top:34,right:4}},
   animation:{duration:matchMedia('(prefers-reduced-motion: reduce)').matches?0:350},
   interaction:{mode:'index',intersect:false},
   plugins:{legend:{display:false},thresholdLabels:{lines,active:!cumulative,benchmark:overall},tooltip:{callbacks:{
    title:items=>rows[items[0].dataIndex].name,
    label:context=>series+': '+fmt(context.parsed.y)+unit,
    afterBody:items=>{
     if(cumulative)return [];
     const row=rows[items[0].dataIndex];
     return [`Trong kỳ: ${fmt(bn(row.period))} tỷ đồng`,`Dự toán năm: ${fmt(bn(row.dtpl))} tỷ đồng`];
    }
   }}},
   scales:{
    x:{grid:{display:false},border:{display:false},ticks:{font:{size:12,weight:600},color:context=>{
      if(cumulative)return themeColor('#53718a','#b4c9dd');
      const row=rows[context.tick?.value??context.index];
      return row?.status==='below'?themeColor('#bc304a','#ff9fb0'):row?.status==='met'?themeColor('#087363','#85dfcc'):themeColor('#53718a','#b4c9dd');
     },maxRotation:30,minRotation:0}},
    y1:{position:'right',...yRange,border:{display:false,dash:[3,4]},grid:{drawOnChartArea:cumulative,color:themeColor('#edf3f8','#34485e')},
     ticks:{includeBounds:false,maxTicksLimit:7,callback:v=>I.format(v)+(cumulative?'':'%')}}
   }
  }
 });
 $('ranking-caption').textContent=(cumulative?'Đơn vị tính: tỷ đồng':'Xếp hạng theo tỷ lệ hoàn thành DTPL')+' · '+rows.length+' đơn vị';
 $('ranking-table-title').textContent=cumulative?'Bảng xếp hạng số thu lũy kế'+monthLabel:'Chi tiết bảng x'+dtplRankingTitle.slice(1);
 $('table-subtitle').textContent=cumulative?'VP Thuế TP và 10 Thuế cơ sở'+closeLabel:'Số thu lũy kế so với dự toán năm '+r.date.year;
 $('table-annual-heading').textContent=cumulative?'Số thu lũy kế (tỷ đồng)':'Lũy kế đến '+r.date.label;
 $('ranking-budget-heading').hidden=$('ranking-rate-heading').hidden=cumulative;
 $('ranking-table-order').textContent=cumulative?'Xếp theo số thu từ cao xuống thấp':'Xếp theo tiến độ từ cao xuống thấp';
 $('ranking-table-detail').hidden=cumulative;
 renderTable(rows,cumulative);
}
function rateHTML(value,status=''){return M.finite(value)?`<span class="rate-cell ${status}">${fmt(value)}%</span><div class="rate-bar"><i style="width:${Math.max(0,Math.min(value,100))}%"></i></div>`:'<span class="missing">—</span>';}
function renderTable(rows,cumulative){
 $('table-body').innerHTML=rows.map(row=>{
  const name=esc(row.name);
  const belowTarget=!cumulative&&row.status==='below';
  const unit=cumulative?`<span class="unit-name ${belowTarget?'below-target':''}">${name}</span>`:`<button class="unit-name ${belowTarget?'below-target':''}" data-unit="${row.id}">${name}</button>`;
  const dtpl=cumulative?'':`<td>${fmt(bn(row.dtpl))}</td><td>${rateHTML(row.dtplRate,row.status)}</td>`;
  return `<tr class="${belowTarget?'ranking-below-average':''}"><td><span class="rank ${row.status}">${row.rank??'—'}</span></td><td>${unit}<span class="unit-code ${belowTarget?'below-target':''}">${esc(row.codes)}</span></td><td class="money-emphasis ${belowTarget?'below-target':''}">${fmt(bn(cumulative?row.cumulative:row.annual))}</td>${dtpl}</tr>`;
 }).join('');
 $('table-body').querySelectorAll('[data-unit]').forEach(button=>button.onclick=()=>showUnit(+button.dataset.unit));
}
function revenueDate(report){
 const {year,month,day}=report.date;
 return [year,String(month).padStart(2,'0'),String(day).padStart(2,'0')].join('-');
}
function renderRevenueTrends(report){
 const current=revenueDate(report);
 const currentMonth=current.slice(0,7);
 const currentYear=current.slice(0,4);
 for(const [id,measure,prefix] of [
  ['period-arrow','period',currentMonth],
  ['nsnn-arrow','annual',currentYear]
 ]){
  const points=report.revenueHistory.filter(point=>point.date.startsWith(prefix)&&point.date<=current)
   .map(point=>({date:point.date,label:point.date.slice(8)+'/'+point.date.slice(5,7),value:point[measure]}));
  renderRevenueTrend(id,points);
 }
}
function renderRevenueTrend(id,points){
 const el=$(id),svg=el.querySelector('svg');
 const known=points.filter(point=>M.finite(point.value));
 el.hidden=known.length===0;
 $(id+'-empty').hidden=!el.hidden;
 if(el.hidden)return;
 const first=known[0],last=known.at(-1);
 const values=known.map(point=>point.value);
 const low=Math.min(...values),high=Math.max(...values);
 const width=222,offset=7,top=9,bottom=48,span=high-low;
 const time=date=>Date.parse(date);
 const totalTime=time(last.date)-time(first.date)||1;
 const xy=known.map(point=>[
  known.length===1?offset+width/2:offset+(time(point.date)-time(first.date))/totalTime*width,
  span?bottom-(point.value-low)/span*(bottom-top):(top+bottom)/2
 ]);
 const path=xy.map(([x,y],i)=>{
  if(!i)return 'M'+x+' '+y;
  const [px,py]=xy[i-1];
  const mid=(px+x)/2;
  const lastPoint=i===xy.length-1;
  const tail=lastPoint?[x-(x-px)*.25,y-(y-py)*.25]:[mid,y];
  return 'C'+mid+' '+py+' '+tail.join(' ')+' '+x+' '+y;
 }).join(' ');
 const [x,y]=xy.at(-1),[px,py]=xy.at(-2)??[x,y];
 const angle=Math.atan2(y-py,x-px),arrowLength=6;
 const wing=theta=>[x-arrowLength*Math.cos(theta),y-arrowLength*Math.sin(theta)].join(' ');
 el.classList.toggle('down',last.value<first.value);
 el.classList.toggle('flat',last.value===first.value);
 svg.querySelector('.trend-guides').setAttribute('d','M7 9H229 M7 29H229 M7 49H229');
 svg.querySelector('.trend-line').setAttribute('d',path);
 svg.querySelector('.trend-fill').setAttribute('d',known.length>1?path+' L'+x+' 53 H7 Z':'');
 svg.querySelector('.trend-head').setAttribute('d',known.length>1?'M'+wing(angle-.58)+' L'+x+' '+y+' L'+wing(angle+.58):'');
 svg.querySelector('.trend-points').innerHTML=xy.map(([pointX,pointY],i)=>
  `<circle ${i===xy.length-1?'class="trend-latest"':''} cx="${pointX}" cy="${pointY}" r="${i===xy.length-1?3.7:2.4}"><title>${esc(known[i].label)} · ${fmt(bn(known[i].value))} tỷ đồng</title></circle>`).join('');
 const [startLabel,endLabel]=el.querySelectorAll('figcaption span');
 const annualRange=id==='nsnn-arrow' && first.label!=='01/01';
 startLabel.textContent=annualRange?'Từ 01/01':first.label+' · '+fmt(bn(first.value));
 endLabel.textContent=annualRange||known.length>1?last.label+' · '+fmt(bn(last.value)):'';
 svg.setAttribute('aria-label','Lịch sử tổng số thu · '+known.length+' ngày · '+startLabel.textContent+
  (annualRange||known.length>1?' đến '+endLabel.textContent:'')+' tỷ đồng');
}
function renderMonthly(){
 const report=state.report;
 const {year,month,label:reportDate}=report.date;
 const monthNumber=String(month).padStart(2,'0');
 const key=year+'-'+monthNumber;
 const monthLabel=monthNumber+'/'+year;
 const thresholdLabel='Đạt nhiệm vụ thu tháng '+monthLabel;
 const monthlyRows=M.monthlyRows(report,state.targets,key,'monthly');
 const lowestRate=Math.min(...monthlyRows.map(row=>row.rate).filter(M.finite));
 const rows=M.rank(monthlyRows,'rate').map(row=>({
  ...row,
  status: !M.finite(row.rate)?'':row.rate>=100?'met':row.rate===lowestRate?'below':'warning'
 }));
 $('monthly-note').textContent='Tháng '+monthLabel+' · Số thực hiện đến '+reportDate;
 const targets=rows.map(row=>row.target).filter(M.finite);
 $('monthly-target-summary').textContent=targets.length&&targets.length===rows.length
  ?'Nhiệm vụ thu của VP và 10 Thuế cơ sở: '+fmt(bn(targets.reduce((sum,target)=>sum+target,0)))+' tỷ đồng'
  :targets.length?'Có nhiệm vụ thu của '+targets.length+'/'+rows.length+' đơn vị':'Chưa có nhiệm vụ thu tháng '+monthLabel;
 $('monthly-body').innerHTML=rows.map(row=>`<tr class="monthly-status-${row.status||'unknown'}"><td><b>${esc(row.name)}</b></td><td>${fmt(bn(row.actual))}</td><td>${fmt(bn(row.target))}</td><td>${rateHTML(row.rate,row.status)}</td></tr>`).join('');
 const known=rows.filter(row=>M.finite(row.rate));
 const chartWrap=$('monthly-chart-wrap');
 chartWrap.hidden=!known.length;
 $('monthly-empty').hidden=known.length>0;
 chartWrap.style.height=Math.max(146,known.length*34+62)+'px';
 if(!known.length){state.charts['monthly-chart']?.destroy();delete state.charts['monthly-chart'];return;}
 const chartLabels={
  id:'monthlyBarLabels',
  afterDatasetsDraw(chart){
   const {ctx,chartArea,scales}=chart;
   const threshold=scales.x.getPixelForValue(100);
   ctx.save();
   ctx.strokeStyle=themeColor('#c05621','#ffad72');
   ctx.setLineDash([4,4]);
   ctx.beginPath();
   ctx.moveTo(threshold,chartArea.top);
   ctx.lineTo(threshold,chartArea.bottom);
   ctx.stroke();
   ctx.setLineDash([]);
   ctx.font='600 11px "Noto Sans", "Segoe UI", sans-serif';
   ctx.fillStyle=themeColor('#a84815','#ffc093');
   ctx.textAlign='center';
   const label=thresholdLabel+' · 100%';
   const labelWidth=Math.min(ctx.measureText(label).width,chartArea.width);
   const labelX=Math.max(chartArea.left+labelWidth/2,Math.min(threshold,chartArea.right-labelWidth/2));
   drawChartLabel(ctx,label,labelX,chartArea.top-8,labelWidth);
   ctx.textBaseline='middle';
   ctx.fillStyle=themeColor('#123352','#e1edf8');
   chart.getDatasetMeta(0).data.forEach(({x,y},i)=>{
    const negative=known[i].rate<0;
    ctx.textAlign=negative?'right':'left';
    ctx.fillStyle=known[i].status==='met'?themeColor('#087363','#85dfcc'):known[i].status==='warning'?themeColor('#a84815','#ffc093'):themeColor('#bc304a','#ffaabb');
    drawChartLabel(ctx,fmt(known[i].rate)+'%',x+(negative?-7:7),y);
   });
   ctx.restore();
  }
 };
 const scale=barScale(known.map(row=>row.rate),[100]);
 replaceChart('monthly-chart',{
  type:'bar',plugins:[chartLabels],
  data:{labels:known.map(row=>row.short),datasets:[{
   label:'Tiến độ',data:known.map(row=>row.rate),
   backgroundColor:c=>{
    const status=known[c.dataIndex].status;
    return barColor(c,status==='met'?'dtpl':status,true);
   },
   hoverBackgroundColor:c=>known[c.dataIndex].status==='warning'?barColors.warning[0]:undefined,
   borderRadius:8,maxBarThickness:19
  }]},
  options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,layout:{padding:{top:24,right:58,left:scale.min<0?58:18}},
   plugins:{tooltip:{callbacks:{
    title:items=>known[items[0].dataIndex].name,
    label:item=>{
     const row=known[item.dataIndex];
     return [
      'Tiến độ '+fmt(row.rate)+'%',
      'Thu trong tháng: '+fmt(bn(row.actual))+' tỷ đồng',
      'Nhiệm vụ thu: '+fmt(bn(row.target))+' tỷ đồng'
     ];
    }
   }}},
   scales:{
    y:{grid:{display:false},border:{display:false},ticks:{autoSkip:false,font:{weight:600},color:themeColor('#53718a','#b4c9dd')}},
    x:{...scale,grid:{color:themeColor('#e8eff6','#34485e'),drawTicks:false},border:{display:false,dash:[3,4]},ticks:{includeBounds:false,maxRotation:0,callback:value=>I.format(value)+'%'}}
   }
  }
 });
}
function renderShare(){
 const {date,rows,dnl}=state.report;
 const units=rows.filter(unit=>M.finite(unit.annual)).map(unit=>({
  name:unit.name,short:unit.short,value:Math.max(0,unit.annual),color:COLORS[unit.id]
 }));
 if(M.finite(dnl?.annual))units.push({...dnl,value:Math.max(0,dnl.annual),color:'#c26397'});
 $('share-count').textContent=units.length+' đơn vị';
 $('share-chart').setAttribute('aria-label','Cơ cấu số thu NSNN lũy kế của '+units.length+' đơn vị');
 const total=units.reduce((sum,unit)=>sum+unit.value,0);
 const share=value=>total?fmt(value/total*100):'0,0';
 $('share-date').textContent='Lũy kế đến '+date.label;
 $('share-total').textContent=fmt(bn(total));
 replaceChart('share-chart',{
  type:'doughnut',
  data:{labels:units.map(unit=>unit.name),datasets:[{
   data:units.map(unit=>bn(unit.value)),backgroundColor:units.map(unit=>unit.color),
   borderWidth:1,borderColor:themeColor('#fff','#16283b'),hoverOffset:3
  }]},
  options:{responsive:true,maintainAspectRatio:false,cutout:'74%',plugins:{
   legend:{display:false},
   tooltip:{callbacks:{label:context=>`${fmt(context.parsed)} tỷ đồng · ${share(units[context.dataIndex].value)}%`}}
  }}
 });
 const legend=$('share-legend');
 legend.style.setProperty('--share-legend-rows',Math.ceil(units.length/2));
 legend.innerHTML=units.map(unit=>`<div class="legend-row" title="${esc(unit.name)}"><i class="dot" style="background:${unit.color}"></i><span>${esc(unit.short)}</span><b>${share(unit.value)}%</b></div>`).join('');
}
function showUnit(id){const r=dashboardRows().find(r=>r.id===id);$('detail-title').textContent=r.name;const items=state.report.details[id];$('detail-body').innerHTML=`<div class="detail-grid">${id===0?'':`<div class="detail-stat"><span>% Dự toán năm</span><b>${M.finite(r.dtplRate)?fmt(r.dtplRate)+'%':'—'}</b></div>`}<div class="detail-stat"><span>Số thu trong kỳ · tỷ đồng</span><b>${fmt(bn(r.period))}</b></div></div><div class="detail-formula"><b>Nguồn:</b> ${esc(r.source)}<br><b>Công thức:</b> ${esc(r.formula)}</div>${items?`<h3>Chi tiết theo tiểu mục · số thu trong kỳ</h3><div class="detail-items"><table class="mini-table"><thead><tr><th>Tiểu mục</th><th>Tỷ đồng</th></tr></thead><tbody>${[...items].sort((a,b)=>b.amount-a.amount).map(i=>`<tr><td>${esc(i.item)}</td><td>${fmt(bn(i.amount))}</td></tr>`).join('')}</tbody></table></div>`:'<p>File hiện có tổng số thu Kho bạc của đơn vị này; chưa có chi tiết tiểu mục.</p>'}`;$('detail-dialog').showModal();}
(async()=>{
 try{
  await openDB();
  const saved=await get('sources');
  if(saved){
   state.folder=isDriveSource(saved.folder)?drive.source:saved.folder||null;state.entries=[];state.handle=saved.handle||null;
   state.url=saved.url||'';
   // A manually imported workbook is already an Excel source, not the bundled sample.
   if(!state.folder&&!state.handle&&!state.url&&saved.book?.readAt)state.book=saved.book;
   $('report-target-unit').value=saved.reportUnit||'auto';
  }
 }catch(e){console.warn('Lưu trình duyệt chưa sẵn sàng.');}
 const nativeMode=new URLSearchParams(location.search).get('source');
 if(offlineReport&&location.hostname==='127.0.0.1'){
  try{await readNativeSource();setNativeMode();}
  catch(e){if(nativeMode==='auto'){setNativeMode();}}
 }
 if(nativeOffline){state.book=null;state.folder=null;state.entries=[];state.handle=null;state.url='';renderEmpty('Đang khôi phục nguồn Excel đã lưu trong Windows…');await refresh();return;}
 // IIS and standalone browser modes retain their own saved source.
 if(offlineReport&&nativeMode==='folder'){state.book=null;state.entries=[];state.folder='/reports/';state.url='';state.handle=null;}
 if(offlineReport&&nativeMode==='file'&&!state.folder&&!state.handle&&!state.url&&!state.book){state.url=defaultReportUrl;}
 if(!state.url&&!state.handle&&!state.folder&&!state.book){state.url=defaultReportUrl;}
 $('report-url').value=state.url;
 try{render();}catch(e){state.book=null;state.entries=[];renderEmpty('Nguồn đã lưu không còn phù hợp. '+e.message);}
 if(state.folder||state.handle||state.url)refresh();
})();
