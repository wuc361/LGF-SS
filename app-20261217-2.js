const OWNER="wuc361",REPO="LGF-SS",ADMIN_API="https://lgf-schedule-admin.k-k-nunu.workers.dev",$=id=>document.getElementById(id);let schedules=[];
let holidayDates=[];
const weekdayNames=["日","一","二","三","四","五","六"];
function renderHolidayList(){const host=$("holidayList");if(!host)return;host.replaceChildren();const sorted=[...holidayDates].sort((a,b)=>a.date.localeCompare(b.date));if(!sorted.length){host.textContent="目前尚未建立假日資料。";return;}sorted.forEach(item=>{const d=new Date(item.date+"T12:00:00");const row=document.createElement("div");row.className="holiday-row";const date=document.createElement("strong");date.textContent=item.date.replace(/-/g,"/");const day=document.createElement("span");day.className="holiday-weekday";day.textContent="星期"+weekdayNames[d.getDay()];const label=document.createElement("span");label.textContent=item.name;const type=document.createElement("span");type.className="holiday-type";type.textContent=item.type;row.append(date,day,label,type);host.append(row);});}
async function loadHolidays(){try{const r=await fetch(ADMIN_API+"/public/holidays",{cache:"no-store"});if(!r.ok)throw Error("假日資料讀取失敗");const data=await r.json();holidayDates=Array.isArray(data.holidays)?data.holidays:[];renderHolidayList();}catch(e){$("holidayList").textContent="目前無法讀取假日資料，請稍後重新整理。";}}
function renderHolidayAdmin(){const host=$("holidayAdminList");if(!host)return;host.replaceChildren();[...holidayDates].sort((a,b)=>a.date.localeCompare(b.date)).forEach(item=>{const row=document.createElement("div");row.className="holiday-admin-row";const desc=document.createElement("span");desc.textContent=item.date+" · "+item.name+" ("+item.type+")";const edit=document.createElement("button");edit.type="button";edit.textContent="編輯";edit.onclick=()=>{ $("holidayDate").value=item.date;$("holidayName").value=item.name;$("holidayType").value=item.type;$("holidayOriginalDate").value=item.date;$("holidaySaveBtn").textContent="儲存修改";};const del=document.createElement("button");del.type="button";del.className="delete-btn";del.textContent="刪除";del.onclick=async()=>{if(!confirm("確定刪除 "+item.date+" "+item.name+"？"))return;holidayDates=holidayDates.filter(x=>x!==item);try{await saveHolidays();}catch(e){msg(e.message,true);}};row.append(desc,edit,del);host.append(row);});}
async function saveHolidays(){const payload={holidays:holidayDates};await adminRequest("/api/holidays",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(payload)});renderHolidayList();renderHolidayAdmin();$("holidayForm").reset();$("holidayOriginalDate").value="";$("holidaySaveBtn").textContent="新增假日";msg("假日資料已儲存，公開頁面已更新。");}
const uploadTimeCache=new Map();
async function getUploadTime(name){if(uploadTimeCache.has(name))return uploadTimeCache.get(name);try{const path="schedules/"+name;const r=await fetch("https://api.github.com/repos/"+OWNER+"/"+REPO+"/commits?path="+encodeURIComponent(path)+"&per_page=1",{headers:{Accept:"application/vnd.github+json"}});if(!r.ok)throw Error("GitHub API "+r.status);const data=await r.json();const iso=data?.[0]?.commit?.committer?.date||data?.[0]?.commit?.author?.date;if(!iso)throw Error("沒有上傳時間");const d=new Date(iso);const label=new Intl.DateTimeFormat("zh-TW",{timeZone:"Asia/Taipei",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",hourCycle:"h23"}).format(d).replace("/","/");uploadTimeCache.set(name,label);return label;}catch(e){return "時間讀取中";}}
async function updateUploadLabels(){const options=[...$("period").options];for(const o of options){const f=schedules[+o.value];if(!f)continue;const t=await getUploadTime(f.name);o.textContent="PP"+f.pp+" - "+t;}const rows=[...$("adminFiles").children];for(const row of rows){const n=row.querySelector("strong");if(!n)continue;const name=n.dataset.filename||n.textContent;const t=await getUploadTime(name);n.textContent=name.replace(/\.(xlsx?|pdf)$/i,"")+" - "+t+" ("+name.split(".").pop().toUpperCase()+")";}}
const dateLabel=d=>new Intl.DateTimeFormat("zh-TW",{year:"numeric",month:"2-digit",day:"2-digit"}).format(d);
function cellDate(c){if(!c||c.v==null)return null;if(typeof c.v==="number"){const p=XLSX.SSF.parse_date_code(c.v);return p&&p.y?new Date(p.y,p.m-1,p.d):null;}const s=String(c.w||c.v);let m=s.match(/(20\d{2})[\/-年](\d{1,2})[\/-月](\d{1,2})/);if(m)return new Date(+m[1],+m[2]-1,+m[3]);m=s.match(/(\d{1,2})[\/-](\d{1,2})/);if(!m)return null;const month=+m[1],day=+m[2],known=holidayDates.find(h=>{const p=String(h.date||"").match(/^(\d{4})-(\d{2})-(\d{2})$/);return p&&+p[2]===month&&+p[3]===day;});return new Date(known?+known.date.slice(0,4):new Date().getFullYear(),month-1,day);}
function sheetDates(wb){const ws=wb.Sheets[wb.SheetNames[0]],ds=[];for(let c=5;c<=18;c++){const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c})]);if(d)ds.push(d);}if(ds.length<2)return null;ds.sort((a,b)=>a-b);return {start:ds[0],end:ds.at(-1)};}
let excelFileListPromise=null;
async function loadExcelFileList(force=false){
 if(force||!excelFileListPromise){
  excelFileListPromise=(async()=>{
   const r=await fetch(ADMIN_API+"/public/excel-files",{cache:"no-store"});
   if(!r.ok)throw Error("Excel 檔案清單讀取失敗（HTTP "+r.status+"）");
   const data=await r.json();
   if(!Array.isArray(data.files))throw Error("Excel 檔案清單格式錯誤");
   excelFiles=data.files.filter(f=>f&&/^PP[0-9]+\.xlsx?$/i.test(f.name));
   excelPeriods=[...new Set(excelFiles.map(f=>Number(f.name.match(/^PP([0-9]+)/i)?.[1])).filter(Number.isFinite))].sort((a,b)=>b-a);
   return excelFiles;
  })().catch(e=>{excelFileListPromise=null;throw e;});
 }
 return excelFileListPromise;
}
async function getScheduleRange(pp){try{await loadExcelFileList();const file=excelFiles.find(f=>Number(f.name.match(/^PP([0-9]+)/i)?.[1])===Number(pp));if(!file)return null;const r=await fetch(ADMIN_API+"/public/excel-file?name="+encodeURIComponent(file.name),{cache:"no-store"});if(!r.ok)return null;const wb=XLSX.read(await r.arrayBuffer(),{type:"array",cellDates:true});return sheetDates(wb);}catch(e){console.warn("讀取 Excel 日期範圍失敗：",e);return null;}}
async function chooseNearestSchedule(){if(!schedules.length)return 0;const anchors=[];for(const f of schedules){const range=await getScheduleRange(f.pp);if(range)anchors.push({pp:+f.pp,...range});}if(!anchors.length)return 0;const today=new Date();today.setHours(0,0,0,0);const ranked=schedules.map(f=>{let range=anchors.find(x=>x.pp===+f.pp);if(!range){const near=anchors.reduce((best,x)=>Math.abs(x.pp-(+f.pp))<Math.abs(best.pp-(+f.pp))?x:best,anchors[0]);const offset=(+f.pp-near.pp)*14;range={start:new Date(near.start),end:new Date(near.end)};range.start.setDate(range.start.getDate()+offset);range.end.setDate(range.end.getDate()+offset);}const distance=today<range.start?range.start-today:today>range.end?today-range.end:0;return {pp:+f.pp,distance};});const best=ranked.sort((a,b)=>a.distance-b.distance||a.pp-b.pp)[0];return schedules.findIndex(x=>+x.pp===best.pp);}
async function loadSchedules(){try{const r=await fetch(ADMIN_API+"/public/files",{cache:"no-store"});if(r.status===404){empty("目前沒有 PDF 班表，請管理者上傳 PDF。");return;}if(!r.ok)throw Error();const data=await r.json();const fs=data.files||[];schedules=fs.map(f=>({...f,pp:f.name.match(/^PP([0-9]+)/i)[1]})).sort((a,b)=>+b.pp-+a.pp);const sel=$("period");sel.replaceChildren();if(!schedules.length){empty("目前沒有已上傳的 PDF 班表。");return;}schedules.forEach((f,i)=>{const o=document.createElement("option");o.value=i;o.textContent="PP"+f.pp+" - 上傳時間讀取中";sel.append(o);});sel.value=String(await chooseNearestSchedule());showSelected();updateUploadLabels();}catch(e){empty("目前無法讀取班表，請稍後重新整理。");}}
function empty(t){$("period").innerHTML='<option value="">目前沒有班表</option>';$("viewer").textContent=t;}
function excelColor(color){if(!color)return "";if(color.rgb)return "#"+String(color.rgb).slice(-6);if(color.argb)return "#"+String(color.argb).slice(-6);return "";}
function cssCell(c){const s=c?.s||{},f=s.font||{},a=s.alignment||{},fill=s.fill||{},b=s.border||{};let o="";const bg=excelColor(fill.fgColor)||excelColor(fill.bgColor);if(bg)o+="background-color:"+bg+";";const fc=excelColor(f.color);if(fc)o+="color:"+fc+";";if(f.bold)o+="font-weight:bold;";if(f.italic)o+="font-style:italic;";if(f.underline)o+="text-decoration:underline;";if(f.strike)o+="text-decoration:line-through;";if(f.sz)o+="font-size:"+Math.max(8,Math.min(28,f.sz))+"pt;";if(f.name)o+="font-family:'"+String(f.name).replace(/[';]/g,"")+"',sans-serif;";if(a.horizontal)o+="text-align:"+a.horizontal+";";if(a.vertical)o+="vertical-align:"+(a.vertical==="center"?"middle":a.vertical)+";";if(a.wrapText)o+="white-space:pre-wrap;";else o+="white-space:pre;";if(a.textRotation)o+="writing-mode:vertical-rl;";if(a.indent)o+="padding-left:"+(6+a.indent*8)+"px;";for(const side of ["top","right","bottom","left"]){const edge=b[side];if(edge?.style){const color=excelColor(edge.color)||"#64748b";const styles={thin:"1px",medium:"2px",thick:"3px",dotted:"1px",dashed:"1px",double:"3px"};const line=styles[edge.style]||"1px";const type=edge.style==="dotted"?"dotted":edge.style==="dashed"?"dashed":edge.style==="double"?"double":"solid";o+="border-"+side+":"+line+" "+type+" "+color+";";}}return o;}
let excelPeriods=[];let excelFiles=[];
async function loadExcelSchedule(){
 const sel=$("excelPeriod"),host=$("excelViewer");if(!sel||!host)return;
 const current=sel.value;
 try{
  await loadExcelFileList(true);
  sel.replaceChildren();
  excelPeriods.forEach(pp=>{const o=document.createElement("option");o.value=pp;o.textContent="PP"+pp;sel.append(o);});
  if(!excelPeriods.length){host.textContent="目前沒有找到 Excel 班表，請確認 schedules 資料夾內已上傳 PPxx.xlsx。";return;}
  sel.value=excelPeriods.includes(Number(current))?current:String(excelPeriods[0]);
  await showExcelSchedule();
 }catch(e){host.textContent="Excel 檔案清單讀取失敗："+e.message;}
}
let activeExcelSheet=null;
async function showExcelSchedule(){
 await loadExcelFileList();
 const pp=$("excelPeriod").value,host=$("excelViewer");if(!pp)return;
 host.textContent="正在讀取 PP"+pp+" Excel 班表…";
 try{
  const file=excelFiles.find(f=>Number(f.name.match(/^PP([0-9]+)/i)?.[1])===Number(pp));if(!file)throw Error("找不到 Excel 檔案");const r=await fetch(ADMIN_API+"/public/excel-file?name="+encodeURIComponent(file.name),{cache:"no-store"});
  if(!r.ok)throw Error("找不到 PP"+pp+" 對應的 Excel 檔案。");
  const wb=XLSX.read(await r.arrayBuffer(),{type:"array",cellDates:true}),ws=wb.Sheets[wb.SheetNames[0]];
  activeExcelSheet=ws;populateExcelMembers(ws);renderFullExcelSchedule(ws,pp);
 }catch(e){host.textContent="Excel 班表讀取失敗："+e.message;}
}
function populateExcelMembers(ws){
 const sel=$("excelMember"),result=$("excelMemberResult");if(!sel)return;
 const previous=sel.value,names=[];
 for(let rr=1;rr<=64;rr++){const c=ws[XLSX.utils.encode_cell({r:rr,c:1})],name=String(c?.w??c?.v??"").trim();if(name&&!/^(姓名|name|班別|post)$/i.test(name)&&!/^\\d+(?:\\.\\d+)?$/.test(name)&&!names.some(x=>x.row===rr))names.push({row:rr,name});}
 sel.replaceChildren();const first=document.createElement("option");first.value="";first.textContent="請選擇成員";sel.append(first);
 names.forEach(x=>{const o=document.createElement("option");o.value=String(x.row);o.textContent=x.name;sel.append(o);});
 sel.value=names.some(x=>String(x.row)===previous)?previous:"";result.hidden=true;result.replaceChildren();if(sel.value)renderExcelMember(sel.value);
}
function renderExcelMember(rowNumber){
 const ws=activeExcelSheet,sel=$("excelMember"),host=$("excelMemberResult");if(!ws||!rowNumber||!host)return;
 const rr=Number(rowNumber),name=String(ws[XLSX.utils.encode_cell({r:rr,c:1})]?.w??ws[XLSX.utils.encode_cell({r:rr,c:1})]?.v??"").trim();
 const table=document.createElement("table");table.className="excel-member-table";
 const head=document.createElement("thead"),hr=document.createElement("tr");
 ["成員","日期","星期","值班狀況"].forEach(t=>{const th=document.createElement("th");th.textContent=t;hr.append(th);});head.append(hr);table.append(head);
 const body=document.createElement("tbody");
 for(let col=5;col<=18;col++){const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:col})]);if(!d)continue;const cell=ws[XLSX.utils.encode_cell({r:rr,c:col})],value=String(cell?.w??cell?.v??"").trim(),tr=document.createElement("tr");
  const vals=[name,(d.getMonth()+1)+"/"+d.getDate(),"星期"+weekdayNames[d.getDay()],value||"—"];
  vals.forEach((v,i)=>{const td=document.createElement("td");td.textContent=v;if(i===1&&holidayInfoForDate(d)){td.classList.add("excel-holiday");td.title=holidayInfoForDate(d).name;}if(i===3&&/^(AL|SL)$/i.test(value))td.classList.add("excel-leave-code");tr.append(td);});
  if(d.getDay()===0||holidayInfoForDate(d))tr.classList.add("excel-member-holiday-row");body.append(tr);
 }
 table.append(body);host.replaceChildren();const title=document.createElement("h3");title.textContent=name+"｜PP"+$("excelPeriod").value+" 值班狀況";host.append(title,table);host.hidden=false;
}
$("excelMember").onchange=()=>renderExcelMember($("excelMember").value);
function renderFullExcelSchedule(ws,pp){
 const host=$("excelViewer");host.replaceChildren();
 const table=document.createElement("table");
 table.className="excel-grid full-excel-grid";const body=document.createElement("tbody");
 const merges=ws["!merges"]||[],covered=new Set(),mergeStarts=new Map();
 merges.forEach(m=>{if(m.s.r<=64&&m.e.r>=0&&m.s.c<=20&&m.e.c>=1){mergeStarts.set(m.s.r+","+m.s.c,m);for(let rr=m.s.r;rr<=m.e.r;rr++)for(let cc=m.s.c;cc<=m.e.c;cc++)if(rr!==m.s.r||cc!==m.s.c)covered.add(rr+","+cc);}});
 const holidayCols=new Set(),sundayCols=new Set();
 for(let col=5;col<=18;col++){const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:col})]);if(d){if(d.getDay()===0)sundayCols.add(col);if(holidayInfoForDate(d))holidayCols.add(col);}}
 for(let rr=0;rr<=64;rr++){
  const tr=document.createElement("tr"),height=ws["!rows"]?.[rr]?.hpt;if(height)tr.style.height=height+"pt";
  for(let col=1;col<=20;col++){
   if(col===4||covered.has(rr+","+col))continue;
   const cell=ws[XLSX.utils.encode_cell({r:rr,c:col})],td=document.createElement("td");
   const merge=mergeStarts.get(rr+","+col);if(merge){td.rowSpan=merge.e.r-merge.s.r+1;td.colSpan=merge.e.c-merge.s.c+1;}
   const raw=String(cell?.w??cell?.v??"").trim();
   td.textContent=(col===2||!/^[0-9]+(?:\.[0-9]+)?$/.test(raw))?raw:"";
   td.style.cssText=cssCell(cell);
   const width=ws["!cols"]?.[col]?.wpx;if(width)td.style.width=width+"px";
   if(col>=5&&col<=18&&sundayCols.has(col))td.classList.add("excel-sunday");
   if(col>=5&&col<=18&&holidayCols.has(col)){td.classList.add("excel-holiday");const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:col})]),hi=holidayInfoForDate(d);if(hi)td.title=hi.name+" ("+hi.type+")";}
   if(/^(AL|SL)$/i.test(raw))td.classList.add("excel-leave-code");
   tr.append(td);
  }
  body.append(tr);
 }
 table.append(body);const sc=document.createElement("div");sc.className="full-excel-scroll";sc.append(table);host.append(sc);
}
$("excelPeriod").onchange=showExcelSchedule;
async function showSelected(){const f=schedules[+$("period").value];if(!f)return;$("viewer").replaceChildren();const frame=document.createElement("iframe");frame.className="pdf-viewer";frame.title="PP"+f.pp+" 班表 PDF";frame.src=ADMIN_API+"/public/file?name="+encodeURIComponent(f.name);frame.setAttribute("loading","lazy");$("viewer").append(frame);}
$("period").onchange=showSelected;
async function adminRequest(p,o={}){const r=await fetch(ADMIN_API+p,{...o,credentials:"include",headers:{...(o.headers||{})}}),d=await r.json().catch(()=>({error:"伺服器回應錯誤"}));if(!r.ok)throw Error(d.error||"操作失敗");return d;}
function msg(t,err=false){$("adminMessage").textContent=t;$("adminMessage").classList.toggle("error",err);}
async function adminFiles(){const host=$("adminFiles");host.textContent="讀取中…";try{const d=await adminRequest("/api/files");host.replaceChildren();if(!d.files.length){host.textContent="目前沒有班表檔案。";return;}const names=d.files.map(f=>f.name),pairNames=name=>{const m=name.match(/^(.*)\.(pdf|xlsx?|)$/i);if(!m)return [name];const stem=m[1],ext=m[2].toLowerCase();if(ext==="pdf")return names.filter(x=>{const z=x.match(/^(.*)\.(xlsx?)$/i);return x===name||(z&&z[1].toLowerCase()===stem.toLowerCase());});if(ext==="xls"||ext==="xlsx")return names.filter(x=>{const z=x.match(/^(.*)\.pdf$/i);return x===name||(z&&z[1].toLowerCase()===stem.toLowerCase());});return [name];};const removeNames=async(list)=>{const unique=[...new Set(list)];let ok=[],fail=[];for(const name of unique){try{await adminRequest("/api/files?name="+encodeURIComponent(name),{method:"DELETE"});ok.push(name);}catch(e){fail.push(name+"："+e.message);}}return {ok,fail};};const controls=document.createElement("div");controls.className="file-bulk-controls";const allLabel=document.createElement("label"),all=document.createElement("input");all.type="checkbox";allLabel.append(all,document.createTextNode(" 全選"));const bulk=document.createElement("button");bulk.type="button";bulk.className="delete-btn";bulk.textContent="刪除勾選檔案";bulk.disabled=true;controls.append(allLabel,bulk);host.append(controls);const checks=[];const refresh=()=>{bulk.disabled=!checks.some(x=>x.checked);all.checked=checks.length>0&&checks.every(x=>x.checked);all.indeterminate=checks.some(x=>x.checked)&&!all.checked;};all.onchange=()=>{checks.forEach(x=>x.checked=all.checked);refresh();};d.files.forEach(f=>{const row=document.createElement("div");row.className="file-row";const left=document.createElement("label");left.className="file-row-select";const cb=document.createElement("input");cb.type="checkbox";cb.value=f.name;cb.setAttribute("aria-label","選取 "+f.name);cb.onchange=refresh;checks.push(cb);const n=document.createElement("strong");n.textContent=f.name;n.dataset.filename=f.name;left.append(cb,n);const b=document.createElement("button");b.className="delete-btn";b.textContent="刪除";b.onclick=async()=>{const targets=pairNames(f.name);if(!confirm("刪除以下檔案？\n"+targets.join("\n")+"\n\n同一 PP 的 PDF 與 Excel 會一起刪除。"))return;b.disabled=true;const result=await removeNames(targets);msg("刪除完成：成功 "+result.ok.length+" 個，失敗 "+result.fail.length+" 個。"+(result.fail.length?"\n"+result.fail.join("；"):""),result.fail.length>0);await adminFiles();await loadSchedules();};row.append(left,b);host.append(row);});bulk.onclick=async()=>{const selected=checks.filter(x=>x.checked).map(x=>x.value);if(!selected.length)return;const targets=[...new Set(selected.flatMap(pairNames))];if(!confirm("確定永久刪除選取檔案及其同一 PP 的配對檔案？\n"+targets.join("\n")))return;bulk.disabled=true;const result=await removeNames(targets);msg("批次刪除完成：成功 "+result.ok.length+" 個，失敗 "+result.fail.length+" 個。"+(result.fail.length?"\n"+result.fail.join("；"):""),result.fail.length>0);await adminFiles();await loadSchedules();};updateUploadLabels();}catch(e){host.textContent=e.message;}}
async function checkAdmin(){const d=await adminRequest("/api/me");if(d.login!=="admin")throw Error("登入驗證未完成，請重新登入。");$("loginBox").hidden=true;$("adminTools").hidden=false;await adminFiles();const hd=await adminRequest("/api/holidays");holidayDates=hd.holidays||[];renderHolidayList();renderHolidayAdmin();return true;}
function switchTab(tab){const views={schedule:["scheduleView","scheduleTab"],excel:["excelView","excelTab"],info:["infoView","infoTab"],manage:["manageView","manageTab"],search:["searchView","searchTab"]};Object.entries(views).forEach(([key,[view,button]])=>{$(view).hidden=key!==tab;$(button).classList.toggle("active",key===tab);});if(tab==="excel")loadExcelSchedule();}
$("scheduleTab").onclick=()=>switchTab("schedule");
$("excelTab").onclick=()=>switchTab("excel");
$("manageTab").onclick=()=>switchTab("manage");
$("infoTab").onclick=()=>switchTab("info");$("searchTab").onclick=()=>switchTab("search");
$("loginBtn").onclick=async()=>{const username=$("adminUsername").value.trim(),password=$("adminPassword").value;const b=$("loginBtn");b.disabled=true;msg("正在驗證帳號密碼…");try{await adminRequest("/auth/login",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({username,password})});$("adminPassword").value="";await checkAdmin();msg("登入成功，管理功能已開啟。");}catch(e){msg(e.message,true);}finally{b.disabled=false;}};
$("adminPassword").addEventListener("keydown",e=>{if(e.key==="Enter")$("loginBtn").click();});
$("logoutBtn").onclick=async()=>{try{await adminRequest("/auth/logout",{method:"POST"});}catch{}$("loginBox").hidden=false;$("adminTools").hidden=true;msg("已登出。");};
$("uploadBtn").onclick=async()=>{const files=[...$("scheduleFile").files];if(!files.length){msg("請選擇 PDF 或 Excel 檔案。",true);return;}const jobs=files.map(file=>{const ext=file.name.split(".").pop().toLowerCase(),match=file.name.match(/^PP([0-9]+)\.(xlsx?|pdf)$/i);return {file,pp:match?+match[1]:0,ext,name:match?"PP"+(+match[1])+"."+ext:file.name};});const btn=$("uploadBtn");btn.disabled=true;let ok=[],failed=[];try{for(let i=0;i<jobs.length;i++){const {file,pp,ext,name}=jobs[i];if(!/^(xlsx?|pdf)$/.test(ext)||!pp||pp>99){failed.push(file.name+"：檔名請使用 PP編號.pdf、PP編號.xlsx 或 PP編號.xls");continue;}if(file.size>10*1024*1024){failed.push(name+"：超過 10 MB");continue;}msg("正在上傳 "+(i+1)+"/"+jobs.length+"："+name+"…");try{const bytes=new Uint8Array(await file.arrayBuffer());let binary="";for(let j=0;j<bytes.length;j+=0x8000)binary+=String.fromCharCode(...bytes.subarray(j,j+0x8000));await adminRequest("/api/upload",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name,content:btoa(binary)})});ok.push(name);}catch(e){failed.push(name+"："+e.message);}}$("scheduleFile").value="";await adminFiles();await loadSchedules();msg("上傳完成：成功 "+ok.length+" 個，失敗 "+failed.length+" 個。"+(ok.length?"\n成功："+ok.join("、"):"")+(failed.length?"\n失敗："+failed.join("；"):""),failed.length>0);}finally{btn.disabled=false;}};

function holidayInfoForDate(date){
 if(!date)return null;
 const target=new Date(date.getFullYear(),date.getMonth(),date.getDate());
 for(const h of holidayDates){
  const start=new Date(h.date+"T12:00:00"),end=new Date(start);
  const m=String(h.name||"").match(/\(([A-Za-z]+)\s+(\d+)\s*[–-]\s*(\d+)\)/);
  if(m){const months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];const mi=months.findIndex(v=>v.toLowerCase()===m[1].slice(0,3).toLowerCase());if(mi>=0){start.setMonth(mi,+m[2]);end.setMonth(mi,+m[3]);}}
  if(target>=new Date(start.getFullYear(),start.getMonth(),start.getDate())&&target<=new Date(end.getFullYear(),end.getMonth(),end.getDate()))return h;
 }
 return null;
}
function normalizeGuardName(s){return String(s||"").normalize("NFKC").toLowerCase().replace(/[，、]/g,",").replace(/\\s+/g," ").trim();}
async function searchGuardSchedules(){
 const query=normalizeGuardName($("guardSearch").value),host=$("guardSearchResults");
 host.replaceChildren();if(!query){host.textContent="請輸入姓名後搜尋。";return;}
 const button=$("guardSearchBtn");button.disabled=true;
 const status=document.createElement("div");status.className="search-status";status.textContent="正在搜尋所有 PP Excel 班表…";host.append(status);
 try{
  await loadExcelFileList();
  const results=[],ordered=[...excelFiles].sort((a,b)=>Number(a.name.match(/[0-9]+/)[0])-Number(b.name.match(/[0-9]+/)[0]));
  for(const f of ordered){
   const pp=Number(f.name.match(/[0-9]+/)[0]);const r=await fetch(ADMIN_API+"/public/excel-file?name="+encodeURIComponent(f.name),{cache:"no-store"});
   if(!r.ok)continue;
   const wb=XLSX.read(await r.arrayBuffer(),{type:"array",cellDates:true}),ws=wb.Sheets[wb.SheetNames[0]];if(!ws)continue;
   const dates=[];for(let cc=5;cc<=18;cc++){const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:cc})]);dates.push({col:cc,date:d});}
   const range=XLSX.utils.decode_range(ws["!ref"]||"A1:U63"),rows=[];
   for(let rr=1;rr<=Math.min(range.e.r,200);rr++){
    let matched=false;
    for(let cc=1;cc<=Math.min(range.e.c,20);cc++){const val=ws[XLSX.utils.encode_cell({r:rr,c:cc})]?.v;if(val!=null&&normalizeGuardName(val).includes(query)){matched=true;break;}}
    if(!matched)continue;
    const lc=ws[XLSX.utils.encode_cell({r:rr,c:3})],label=String(lc?.w??lc?.v??"").trim();
    const cells=dates.map(x=>({date:x.date,value:ws[XLSX.utils.encode_cell({r:rr,c:x.col})]?.w??ws[XLSX.utils.encode_cell({r:rr,c:x.col})]?.v??""}));
    if(cells.some(x=>String(x.value).trim()!==""))rows.push({label,cells});
   }
   if(rows.length)results.push({pp,dates,rows});
  }
  host.replaceChildren();
  if(!results.length){host.textContent="沒有找到符合姓名的班表，請確認姓名拼法，以及該 PP 是否已上傳 Excel。";return;}
  const summary=document.createElement("section");summary.className="guard-result-summary";
  const name=document.createElement("strong");name.textContent="查詢姓名："+$("guardSearch").value.trim();
  const count=document.createElement("span");count.textContent="共找到 "+results.length+" 個 PP 期別";
  summary.append(name,count);host.append(summary);
  const scroll=document.createElement("div");scroll.className="excel-search-scroll guard-combined-scroll";
  const table=document.createElement("table");table.className="guard-excel-table guard-combined-table";
  const thead=document.createElement("thead"),weekdays=document.createElement("tr");weekdays.className="weekday-row";
  const corner=document.createElement("th");corner.textContent="星期";weekdays.append(corner);
  ["Sun","Mon","Tue","Wed","Thu","Fri","Sat","Sun","Mon","Tue","Wed","Thu","Fri","Sat"].forEach(day=>{const th=document.createElement("th");th.textContent=day;weekdays.append(th);});
  thead.append(weekdays);table.append(thead);
  const tbody=document.createElement("tbody");
  results.forEach(group=>{
   const ppRow=document.createElement("tr");ppRow.className="pp-group-row";
   const ppCell=document.createElement("th");ppCell.colSpan=15;ppCell.textContent="PP"+group.pp+"　　POST："+(group.rows[0]?.label||"—");ppRow.append(ppCell);tbody.append(ppRow);
   const dateRow=document.createElement("tr");dateRow.className="pp-date-row";
   const dateTitle=document.createElement("th");dateTitle.textContent="日期";dateRow.append(dateTitle);
   group.dates.forEach((x,i)=>{const td=document.createElement("td");td.textContent=x.date?(x.date.getMonth()+1)+"/"+x.date.getDate():"";if(i===0||i===7)td.classList.add("sunday-column");const holiday=holidayInfoForDate(x.date);if(holiday){td.classList.add("holiday-column");td.title=holiday.name+" ("+holiday.type+")";}dateRow.append(td);});tbody.append(dateRow);
   group.rows.forEach(row=>{const tr=document.createElement("tr"),th=document.createElement("th");th.textContent="班別";tr.append(th);row.cells.forEach((x,i)=>{const td=document.createElement("td");const raw=String(x.value??"").trim();td.textContent=/^[0-9]+(?:\.[0-9]+)?$/.test(raw)?"":raw;if(/^(AL|SL)$/i.test(raw))td.classList.add("leave-code");if(i===0||i===7)td.classList.add("sunday-column");const holiday=holidayInfoForDate(x.date);if(holiday){td.classList.add("holiday-column");td.title=holiday.name+" ("+holiday.type+")";}tr.append(td);});tbody.append(tr);});
  });
  table.append(tbody);scroll.append(table);host.append(scroll);
 }catch(e){host.textContent="查詢失敗："+e.message;}finally{button.disabled=false;}
}
$("guardSearchBtn").onclick=searchGuardSchedules;
$("guardSearch").addEventListener("keydown",e=>{if(e.key==="Enter")searchGuardSchedules();});
$("holidayForm").onsubmit=async e=>{e.preventDefault();const date=$("holidayDate").value,name=$("holidayName").value.trim(),type=$("holidayType").value,original=$("holidayOriginalDate").value;if(!date||!name){msg("請填寫日期及假日名稱。",true);return;}const entry={date,name,type};if(original){const i=holidayDates.findIndex(x=>x.date===original);if(i>=0)holidayDates[i]=entry;}else{if(holidayDates.some(x=>x.date===date)){msg("該日期已有假日資料，請使用編輯功能。",true);return;}holidayDates.push(entry);}try{await saveHolidays();}catch(err){msg(err.message,true);}};$("holidayForm").addEventListener("reset",()=>{setTimeout(()=>{$("holidayOriginalDate").value="";$("holidaySaveBtn").textContent="新增假日";},0);});(async function initializeApp(){await loadHolidays();await loadExcelSchedule();loadSchedules();checkAdmin().catch(()=>{$("loginBox").hidden=false;$("adminTools").hidden=true;});})();