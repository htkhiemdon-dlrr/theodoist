(function(root){
'use strict';
const norm=v=>String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/gi,'d').toLowerCase().replace(/\s+/g,' ').trim();
const finite=v=>typeof v==='number'&&Number.isFinite(v);
function amount(value){
 if(finite(value))return value;if(value==null||value===''||typeof value==='boolean')return null;
 let s=String(value).trim().replace(/[\s\u00a0\u202f]/g,'');let neg=s.startsWith('(')&&s.endsWith(')');if(neg)s=s.slice(1,-1);
 if(/^-?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s))s=s.replace(/,/g,'');
 else if(/^-?\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s))s=s.replace(/\./g,'').replace(',','.');
 else if(/^-?\d+(?:,\d+)?$/.test(s))s=s.replace(',','.');
 if(!/^[+-]?\d+(?:\.\d+)?$/.test(s))throw Error('Số tiền chưa hợp lệ: '+String(value));
 return Number(s)*(neg?-1:1);
}
function unitId(name,codes=''){
 const n=norm(name),c=String(codes);const m=n.match(/(?:thue co so|tcs)\s*(?:so\s*)?(10|[1-9])\b/);if(m)return +m[1];
 if(/^(?:vp|van phong|thue thanh pho dong nai|thue tp dong nai|tinh quan ly|khoi cac phong qlht|khoi vp|khoi van phong)/.test(n)||c.includes('7001')&&c.includes('7501'))return 0;
 return null;
}
function cumulativeSheetYear(name){
 const match=norm(name).match(/^luy ke den thang(?:\s+nam)?\s*[-_()]?\s*(20\d{2})\s*\)?$/);
 return match?Number(match[1]):null;
}
function targetSheet(name){
 return /^chi tieu nam(?: 20\d{2})?$/.test(norm(name));
}
function categorySheet(name){
 const n=norm(name).replace(/[,_\-()]/g,' ').replace(/\s+/g,' ').trim();
 return /^(?:so thu )?(?:nd|nha dat|tien su dung dat) (?:xskt|xo so kien thiet|xo so) (?:dnl|doanh nghiep lon)(?: den thang)?(?: nam)?(?: 20\d{2})?$/.test(n);
}
function monthHeading(value){
 const n=norm(value);
 const m=n.match(/^(?:thang\s*|t\s*)(0?[1-9]|1[0-2])(?=$|[\s/()\-–—])/);
 if(!m)return null;
 const phase=Number(n.match(/chot\s+lan\s+(\d+)/)?.[1]??0);
 const stamp=n.match(/\d{1,2}\/\d{1,2}\/20\d{2}/)?.[0];
 return {month:String(Number(m[1])).padStart(2,'0'),phase,date:stamp?dateParts(stamp).label:''};
}
function categoryField(label){
 const n=norm(label).replace(/^[\d.]+\s+/,'');
 if(/^(?:(?:so )?thu (?:tu )?)?(?:dnl|doanh nghiep lon)$/.test(n))return 'dnl';
 if(/^(?:(?:so )?thu (?:tu |ve )?)?(?:cac khoan thu (?:tu |ve )?)?nha\s*,?\s*dat$/.test(n))return 'property';
 return revenueCategory(n.replace(/^so thu /,'thu '));
}
function cumulativeMonths(book){
 const months=new Map();
 for(const sheet of book.sheets){
  const year=cumulativeSheetYear(sheet.name);
  if(!year)continue;
  const headerIndex=sheet.rows.findIndex(row=>row.some(cell=>norm(cell)==='don vi'));
  if(headerIndex<0)continue;
  const header=sheet.rows[headerIndex],nameIndex=header.findIndex(cell=>norm(cell)==='don vi');
  const units=sheet.rows.slice(headerIndex+1).map(row=>[unitId(row[nameIndex])??(categoryField(row[nameIndex])==='dnl'?'dnl':null),row]);
  header.forEach((cell,index)=>{
   const parsed=monthHeading(cell);
   if(!parsed)return;
   const {month,phase,date}=parsed,key=year+'-'+month;
   const sortDate=date.split('/').reverse().join('');
   const previous=months.get(key);
   if(previous&&(phase<previous.phase||phase===previous.phase&&sortDate<previous.sortDate))return;
   const values={};
   for(const [id,row] of units){
    if(id===null)continue;
    try{
     const value=amount(row[index]);
     if(finite(value))values[id]=value;
    }catch{}
   }
   if(Object.keys(values).length)months.set(key,{key,label:month+'/'+year,phase,date,sortDate,values});
  });
 }
 return [...months.values()].sort((a,b)=>b.key.localeCompare(a.key));
}
function dateParts(text){const m=String(text).match(/(\d{1,2})\/(\d{1,2})\/(20\d{2})/);if(!m)throw Error('Thiếu ngày báo cáo trong tiêu đề cột lũy kế.');return {day:+m[1],month:+m[2],year:+m[3],label:`${m[1].padStart(2,'0')}/${m[2].padStart(2,'0')}/${m[3]}`};}
function revenueCategory(label){
 const name=norm(label).replace(/^[\d.]+\s+/,'');
 if(/^(?:thu (?:tu )?)?tien su dung dat$/.test(name))return 'land';
 if(/^(?:thu (?:tu )?(?:hoat dong )?)?(?:xo so|so xo) kien thiet$/.test(name))return 'lottery';
 if(/^(?:tong )?thu (?:noi dia )?tru (?:tien su dung )?dat va xo so(?: kien thiet)?$/.test(name))return 'other';
 return null;
}
function historyTime(value,date1904){
 if(finite(value)){
  if(value<0||value>2958465)return NaN;
  const epoch=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,value<60?31:30);
  return epoch+Math.round(value*86400000);
 }
 const text=String(value??'').trim().replace(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/,
  (_,day,month,year)=>year+'-'+month.padStart(2,'0')+'-'+day.padStart(2,'0'));
 const match=text.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,6}))?)?)?$/);
 if(!match)return NaN;
 const [,year,month,day,hour='0',minute='0',second='0',fraction='0']=match;
 const time=Date.UTC(+year,+month-1,+day,+hour,+minute,+second,+fraction.slice(0,3).padEnd(3,'0'));
 return +hour<24&&+minute<60&&+second<60&&new Date(time).toISOString().startsWith(`${year}-${month}-${day}`)?time:NaN;
}
function readRevenueHistory(book){
 const sheet=book.sheets.find(s=>norm(s.name)==='lich su tong so thu');
 const byDay=new Map();
 for(const [stamp,periodValue,annualValue] of sheet?.rows.slice(1)??[]){
  const time=historyTime(stamp,book.date1904);
  if(!finite(time))continue;
  let period=null,annual=null;
  try{period=amount(periodValue);}catch{}
  try{annual=amount(annualValue);}catch{}
  if(!finite(period)&&!finite(annual))continue;
  const date=new Date(time).toISOString().slice(0,10);
  if(!byDay.has(date)||time>=byDay.get(date).time)byDay.set(date,{date,time,period,annual});
 }
 return [...byDay.values()].sort((a,b)=>a.time-b.time);
}
function revenueDayChanges(report){
 const {year,month,day}=report.date;
 const date=new Date(Date.UTC(year,month-1,day-1)).toISOString().slice(0,10);
 const previous=report.revenueHistory.find(entry=>entry.date===date);
 return {
  date,
  period: finite(report.nsnnPeriod)&&report.hasTreasury&&day>1&&finite(previous?.period)?report.nsnnPeriod-previous.period:null,
  annual: report.hasTreasury&&finite(previous?.annual)?report.nsnnAnnual-previous.annual:null
 };
}
function annualDayChange(report){
 const {date,annual}=revenueDayChanges(report);
 return {date,difference:annual};
}
function readReport(book){
 const sheet=book.sheets.find(s=>norm(s.name)==='so thu theo don vi');if(!sheet)throw Error('Cần sheet Số thu theo đơn vị trong file tổng hợp 1.59.');
 const hi=sheet.rows.findIndex(r=>r.some(x=>norm(x)==='don vi'));if(hi<0)throw Error('Không tìm thấy tiêu đề Đơn vị.');
 const h=sheet.rows[hi].map(norm),find=fn=>h.findIndex(fn);
 const col={name:find(x=>x==='don vi'),codes:find(x=>x==='ma cqt'),base:find(x=>/luy ke (?:den t|dau nam)/.test(x)),annual:find(x=>x.includes('luy ke den ngay')),period:find(x=>x.includes('trong ky')),source:find(x=>x==='nguon so thu'),formula:find(x=>x==='cong thuc ap dung')};
 if([col.base,col.annual,col.period].some(i=>i<0))throw Error('File cần ba cột: lũy kế tháng trước, lũy kế đến ngày và NSNN trong kỳ.');
 const date=dateParts(sheet.rows[hi][col.annual]);const rows=[],seen=new Set(),warnings=[];
 let dnl=null;
 for(const r of sheet.rows.slice(hi+1)){
  if(norm(r[col.name])==='doanh nghiep lon'){
   if(dnl)throw Error('Trùng dòng Doanh nghiệp lớn.');
   dnl={name:'Doanh nghiệp lớn',short:'DNL',base:amount(r[col.base]),period:amount(r[col.period]),annual:amount(r[col.annual])};
   continue;
  }
  const id=unitId(r[col.name],r[col.codes]);if(id===null)continue;if(seen.has(id))throw Error('Trùng đơn vị '+r[col.name]);seen.add(id);
  const base=amount(r[col.base]),period=amount(r[col.period]);if(!finite(base)||!finite(period))throw Error('Thiếu số thu của '+r[col.name]);
  const annual=amount(r[col.annual])??base+period;if(Math.abs(annual-base-period)>.1)warnings.push('Cột lũy kế của '+r[col.name]+' chưa khớp mốc tháng + trong kỳ.');
  rows.push({id,name:id===0?'VP Thuế TP Đồng Nai':`Thuế cơ sở ${id}`,short:id===0?'VP Thuế TP':`TCS ${id}`,codes:String(r[col.codes]??''),base,period,annual,source:r[col.source]||'',formula:r[col.formula]||''});
 }
 if(rows.length!==11)throw Error(`Cần đủ VP và 10 Thuế cơ sở; hiện đọc được ${rows.length} đơn vị.`);
 rows.sort((a,b)=>a.id-b.id);
 let nsnnPeriod=null,nsnnAnnual=null;
 const categoryAnnual={};
 const total=book.sheets.find(s=>norm(s.name)==='thu noi dia');
 if(total){
  const headers=(total.rows[0]??[]).map(norm);
  const periodIndex=headers.indexOf('nsnn trong ky'),annualIndex=headers.indexOf('nsnn luy ke');
  let propertyAnnual=null;
  for(const row of total.rows.slice(1)){
   if(row.some(cell=>norm(cell).includes('thu noi dia khong ke dau tho'))){
    nsnnPeriod=amount(row[periodIndex]);nsnnAnnual=amount(row[annualIndex]);
   }
   const category=row.map(revenueCategory).find(Boolean);
   const isProperty=!category&&row.some(cell=>/^cac khoan thu (?:tu|ve) nha\s*,?\s*dat$/.test(norm(cell)));
   if(!category&&!isProperty)continue;
   let value;
   try{value=amount(row[annualIndex]);}catch{continue;}
   if(!finite(value))continue;
   if(category)categoryAnnual[category]=value;
   else propertyAnnual=value;
  }
  categoryAnnual.property=propertyAnnual;
 }
 const sum=key=>rows.reduce((s,r)=>s+r[key],dnl?.[key]??0);
 const monthKey=(year,month)=>year+'-'+String(month).padStart(2,'0');
 const monthEnds={};
 const journal=book.sheets.find(s=>norm(s.name)==='lich su chot thang');
 for(const r of journal?.rows.slice(1)??[]){
  const dateMatch=String(r[0]).match(/^(20\d{2})-(0[1-9]|1[0-2])/);
  const id=unitId(r[1]);
  if(!dateMatch||id===null)continue;
  const key=monthKey(+dateMatch[1],+dateMatch[2]);
  const value=amount(r[4]);
  if(finite(value))(monthEnds[key]??={})[id]=value;
 }
 const baseMatch=String(sheet.rows[hi][col.base]).match(/T(\d{1,2})\/(20\d{2})/i);
 if(baseMatch){
  const key=monthKey(+baseMatch[2],+baseMatch[1]);
  const closing=monthEnds[key]??={};
  for(const row of rows)closing[row.id]??=row.base;
 }
 const details={};for(const id of [0,1]){const itemSheet=book.sheets.find(s=>norm(s.name)===(id===0?'thue thanh pho dong nai':'thue co so 1'));if(itemSheet)details[id]=itemSheet.rows.slice(1).filter(r=>/^\d+$/.test(String(r[0]))).map(r=>({item:String(r[0]),amount:amount(r[1])}));}
 return {date,rows,dnl,nsnnPeriod:nsnnPeriod??sum('period'),nsnnAnnual:nsnnAnnual??sum('annual'),hasTreasury:finite(nsnnAnnual),categoryAnnual,sumAnnual:sum('annual'),sumPeriod:sum('period'),sumBase:sum('base'),baseTitle:sheet.rows[hi][col.base],monthEnds,details,warnings,source:book.name,revenueHistory:readRevenueHistory(book)};
}
function closingPeriods(book,report){
 const months=new Map(Object.entries(report.monthEnds).map(([key,values])=>[key,{key,values:{...values}}]));
 const journal=book.sheets.find(sheet=>norm(sheet.name)==='lich su chot thang');
 const dnlDates=new Map();
 for(const row of journal?.rows.slice(1)??[]){
  const key=String(row[0]).slice(0,7);
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(key)||norm(row[1])!=='doanh nghiep lon')continue;
  const stamp=String(row[6]||row[0]);
  if((dnlDates.get(key)||'')>stamp)continue;
  const entry=months.get(key)||{key,values:{}};
  const value=amount(row[4]);
  if(finite(value)){entry.values.dnl=value;months.set(key,entry);dnlDates.set(key,stamp);}
 }
 for(const entry of cumulativeMonths(book)){
  const saved=months.get(entry.key);
  months.set(entry.key,{...entry,values:{...saved?.values,...entry.values}});
 }
 const previous=new Date(Date.UTC(report.date.year,report.date.month-1,0)).toISOString().slice(0,7);
 if(months.has(previous)&&finite(report.dnl?.base))months.get(previous).values.dnl??=report.dnl.base;
 // Monthly categories are read from the linked workbook only.
 for(const sheet of book.sheets){
  if(!categorySheet(sheet.name))continue;
  const name=norm(sheet.name);
  const explicitYear=name.match(/20\d{2}/)?.[0];
  const legacy=name==='so thu nd, xskt, dnl den thang';
  if(legacy&&book.sheets.some(other=>norm(other.name)==='nd xskt dnl 2026'))continue;
  const year=Number(explicitYear??(legacy?2026:report.date.year));
  const hi=sheet.rows.findIndex(row=>row.some(cell=>monthHeading(cell)));
  if(hi<0)continue;
  const header=sheet.rows[hi], priorities=new Map();
  for(const row of sheet.rows.slice(hi+1)){
   const field=row.map(categoryField).find(Boolean);
   if(!field)continue;
   header.forEach((heading,i)=>{
    const m=monthHeading(heading);
    if(!m)return;
    const key=year+'-'+m.month;
    const entry=months.get(key);
    if(!entry)return;
    let value;try{value=amount(row[i]);}catch{return;}
    if(!finite(value))return;
    const priority=m.phase+':'+m.date.split('/').reverse().join('');
    const id=key+':'+field,old=priorities.get(id);
    if(old&&(old.phase>m.phase||old.phase===m.phase&&old.priority>priority))return;
    entry.values[field]=value;priorities.set(id,{phase:m.phase,priority});
   });
  }
 }
 return months;
}
function historicalReport(book,live,key,months){
 const [year,month]=key.split('-').map(Number);
 const end=new Date(Date.UTC(year,month,0)).toISOString().slice(0,10);
 const previous=new Date(Date.UTC(year,month-1,0)).toISOString().slice(0,7);
 const entry=months.get(key),values=entry.values;
 const amounts=id=>{
  const annual=values[id]??null,base=month===1?0:months.get(previous)?.values[id]??null;
  return {annual,base,period:finite(annual)&&finite(base)?annual-base:null};
 };
 const rows=live.rows.map(row=>({...row,...amounts(row.id),source:'Lũy kế tháng '+key.slice(5)+'/'+year,formula:'Trong kỳ = lũy kế tháng này trừ lũy kế tháng trước.'}));
 const dnl={name:'Doanh nghiệp lớn',short:'DNL',...amounts('dnl')};
 const totalAt=period=>{
  const saved=months.get(period)?.values;
  const parts=saved&&[...live.rows.map(row=>saved[row.id]),saved.dnl];
  if(parts?.every(finite))return parts.reduce((a,b)=>a+b,0);
  // Only use an actual month-end total from the same linked workbook, never a bundled snapshot.
  const [y,m]=period.split('-').map(Number);
  const lastDay=new Date(Date.UTC(y,m,0)).toISOString().slice(0,10);
  const exact=live.revenueHistory.find(item=>item.date===lastDay);
  return finite(exact?.annual)?exact.annual:null;
 };
 const nsnnAnnual=totalAt(key),opening=month===1?0:totalAt(previous);
 const nsnnPeriod=finite(nsnnAnnual)&&finite(opening)?nsnnAnnual-opening:null;
 const history=[];
 let lastAnnual=0;
 for(let m=1;m<=month;m++){
  const annual=totalAt(year+'-'+String(m).padStart(2,'0'));
  history.push({date:new Date(Date.UTC(year,m,0)).toISOString().slice(0,10),annual,period:finite(annual)&&finite(lastAnnual)?annual-lastAnnual:null});
  lastAnnual=annual;
 }
 const monthEnds=Object.fromEntries([...months].map(([k,v])=>[k,v.values]));

 return {...live,date:dateParts(end.split('-').reverse().join('/')),rows,dnl,details:{},
  monthEnds,categoryAnnual:{land:values.land,property:values.property,lottery:values.lottery,other:values.other},historical:true,hasTreasury:false,
  nsnnAnnual,nsnnPeriod,revenueHistory:history};
}
function targetFactor(sheet,headerRow,annualColumn,unit){
 if(unit!=='auto')return Number(unit);
 if(!targetSheet(sheet.name))return 1000000;
 const heading=norm(sheet.rows.slice(0,headerRow+1).flat().join(' '));
 if(heading.includes('ty dong'))return 1000000000;
 if(heading.includes('trieu dong'))return 1000000;
 if(heading.includes('nghin dong')||heading.includes('ngan dong'))return 1000;
 if(/\bvnd\b|\(dong\)|(?:dvt|don vi tinh)\s*[:=]\s*dong\b/.test(heading))return 1;
 // The consolidated workbook has appeared with annual targets in đồng and in nghìn đồng.
 const largestAnnualTarget=sheet.rows.slice(headerRow+1).reduce((max,row)=>Math.max(max,Math.abs(amount(row[annualColumn])??0)),0);
 return largestAnnualTarget>=1e12?1:1000;
}
function readTargets(book,multiplier,year,optional=false){
 let found=null;
 for(const sheet of book.sheets){const hi=sheet.rows.findIndex(r=>r.some(x=>norm(x)==='don vi'));if(hi<0)continue;const h=sheet.rows[hi].map(norm),name=h.indexOf('don vi');
 const dtpl=h.findIndex(x=>!x.includes('%')&&!/\bt(?:hang\s*)?\d{1,2}\s*\//.test(x)&&(x.includes('dtpl')||x.startsWith('du toan')));
 const data={},teams={},categoryTargets={};let total=null;
 const monthColumns=h.flatMap((heading,index)=>{
  const match=heading.match(/\bt(?:hang\s*)?(0?[1-9]|1[0-2])\s*\/\s*(20\d{2})\b/);
  return match&&(heading.includes('dtpl')||heading.includes('nhiem vu thu'))&&!heading.includes('%')
   ?[[index,match[2]+'-'+match[1].padStart(2,'0')]]:[];
 });
 if(dtpl<0&&!monthColumns.length)continue;
 const factor=targetFactor(sheet,hi,dtpl>=0?dtpl:monthColumns[0]?.[0],multiplier);
 for(const r of sheet.rows.slice(hi+1)){if(!r[name])continue;const n=norm(r[name]),id=unitId(r[name]),annual=amount(r[dtpl]),v={dtpl:finite(annual)?annual*factor:null};
 v.months={};
 for(const [index,key] of monthColumns){
  const target=amount(r[index]);
  if(finite(target))v.months[key]=target*factor;
 }
 if(id!==null){if(data[id])throw Error('Trùng dự toán của '+r[name]);data[id]=v;}
 const category=/^(?:so thu tu|cac khoan thu (?:tu|ve)) nha\s*,?\s*dat$/.test(n)
  ?'land':n==='so thu tu xo so kien thiet'?'lottery':revenueCategory(r[name]);
 if(category&&finite(v.dtpl))categoryTargets[category]=v.dtpl;
 const m=n.match(/(?:qldn|qlhtdn|quan ly.*doanh nghiep)\s*(?:so\s*)?([1-4])\b/);if(m)teams[+m[1]]=v;
 if(/^(tong thu nsnn|tong cong|tong thu|tong so|tong cua tat ca don vi)$/.test(n))total=v.dtpl;
 }
 if(!data[0]&&[1,2,3,4].every(i=>teams[i]))data[0]={dtpl:[1,2,3,4].every(i=>finite(teams[i].dtpl))?[1,2,3,4].reduce((s,i)=>s+teams[i].dtpl,0):null};
 if(!finite(total)&&Array.from({length:11},(_,i)=>i).every(i=>data[i]?.dtpl>0))total=Object.values(data).reduce((s,r)=>s+r.dtpl,0);
 const years=[...String(sheet.rows.slice(0,hi+1).flat().join(' ')).matchAll(/20\d{2}/g)].map(m=>+m[0]);if(years.length&&!years.includes(year))throw Error('Năm dự toán chưa khớp năm báo cáo '+year+'.');
 found={data,total,categoryTargets,source:book.name};break;}
 if(!found&&!optional)throw Error('Cần cột Đơn vị và Dự toán năm / DTPL hoặc DTPL tháng.');return found;
}
function reportTargets(book,unit,year,liveYear=year){
 const named=book.sheets.find(sheet=>norm(sheet.name)==='chi tieu nam '+year);
 if(named)return readTargets({...book,sheets:[named]},unit,year,true);
 const legacy=liveYear===year?book.sheets.find(sheet=>norm(sheet.name)==='chi tieu nam'):null;
 if(!legacy)return null;
 const header=legacy.rows.findIndex(row=>row.some(value=>norm(value)==='don vi'));
 const years=legacy.rows.slice(0,header+1).flat().join(' ').match(/\b20\d{2}\b/g)||[];
 return !years.length||years.includes(String(year))?readTargets({...book,sheets:[legacy]},unit,year,true):null;
}
function revenueOverview(report,targets){
 const actual=report.categoryAnnual, budget=targets?.categoryTargets??{};
 const usesProperty=!finite(actual.land)&&finite(actual.property);
 const land=usesProperty?actual.property:actual.land;
 const remainder=(total,landAmount,lottery)=>[total,landAmount,lottery].every(finite)?total-landAmount-lottery:null;
 return [
  {name:report.hasTreasury?'Tổng thu nội địa':'Tổng số thu theo đơn vị',short:report.hasTreasury?['Tổng thu','nội địa']:['Tổng thu','theo đơn vị'],annual:report.nsnnAnnual,dtpl:targets?.total??null},
  {name:'Tiền sử dụng đất',short:['Tiền sử','dụng đất'],annual:land??null,dtpl:budget.land??null},
  {name:'Xổ số kiến thiết',short:['Xổ số','kiến thiết'],annual:actual.lottery??null,dtpl:budget.lottery??null},
  {name:'Thu trừ tiền sử dụng đất và xổ số',short:['Thu trừ tiền sử dụng đất','và xổ số'],annual:actual.other??remainder(report.hasTreasury||report.historical?report.nsnnAnnual:null,land,actual.lottery),dtpl:budget.other??remainder(targets?.total,budget.land,budget.lottery)}
 ];
}
const progress=(actual,target)=>finite(actual)&&target>0?actual/target*100:null;
function availableMonths(report,targets){
 const current=report.date.year+'-'+String(report.date.month).padStart(2,'0');
 const targetMonths=Object.values(targets?.data??{}).flatMap(row=>Object.keys(row.months??{}));
 const months=new Set([current,...Object.keys(report.monthEnds),...targetMonths]);
 return [...months].filter(month=>month.startsWith(String(report.date.year))&&month<=current).sort();
}
function monthlyRows(report,targets,key,basis){
 const current=report.date.year+'-'+String(report.date.month).padStart(2,'0');
 const month=Number(key.slice(5));
 const previous=key.slice(0,5)+String(month-1).padStart(2,'0');
 return report.rows.map(row=>{
  const b=targets?.data?.[row.id];
  const closing=report.monthEnds[key]?.[row.id];
  const opening=month===1?0:report.monthEnds[previous]?.[row.id];
  const inYear=basis==='annual';
  const actual=key===current?(inYear?row.annual:row.period):
   inYear?closing:finite(closing)&&finite(opening)?closing-opening:null;
  const target=inYear?b?.dtpl:b?.months?.[key];
  return {...row,actual,target,rate:progress(actual,target)};
 });
}
function enrich(report,targets){return report.rows.map(r=>{const b=targets?.data?.[r.id]||{};return {...r,dtpl:b.dtpl??null,dtplRate:progress(r.annual,b.dtpl)};});}
function rank(rows,key){const sorted=[...rows].sort((a,b)=>(b[key]??-Infinity)-(a[key]??-Infinity)||a.id-b.id);let previous,position;for(let i=0;i<sorted.length;i++){const value=sorted[i][key];position=value===previous?position:i+1;sorted[i]={...sorted[i],rank:finite(value)?position:null};previous=value;}const valid=sorted.filter(r=>finite(r[key]));const cutoff=valid.length>=4?valid.at(-3)[key]:-Infinity;return sorted.map(r=>({...r,bottom:valid.length>=4&&finite(r[key])&&r[key]<=cutoff}));}
root.DashboardModel={norm,finite,amount,unitId,targetSheet,categorySheet,cumulativeSheetYear,cumulativeMonths,closingPeriods,historicalReport,readReport,readTargets,reportTargets,revenueOverview,annualDayChange,revenueDayChanges,progress,availableMonths,monthlyRows,enrich,rank};if(typeof module!=='undefined')module.exports=root.DashboardModel;
})(typeof window==='undefined'?globalThis:window);
