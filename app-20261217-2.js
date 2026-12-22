const OWNER="wuc361",REPO="LGF-SS",ADMIN_API="https://lgf-schedule-admin.k-k-nunu.workers.dev",$=id=>document.getElementById(id);
let holidayDates=[];
const weekdayNames=["日","一","二","三","四","五","六"];
function renderHolidayList(){const host=$("holidayList");if(!host)return;host.replaceChildren();const sorted=[...holidayDates].sort((a,b)=>a.date.localeCompare(b.date));if(!sorted.length){host.textContent="目前尚未建立假日資料。";return;}sorted.forEach(item=>{const d=new Date(item.date+"T12:00:00");const row=document.createElement("div");row.className="holiday-row";const date=document.createElement("strong");date.textContent=item.date.replace(/-/g,"/");const day=document.createElement("span");day.className="holiday-weekday";day.textContent="星期"+weekdayNames[d.getDay()];const label=document.createElement("span");label.textContent=item.name;const type=document.createElement("span");type.className="holiday-type";type.textContent=item.type;row.append(date,day,label,type);host.append(row);});}
async function loadHolidays(){try{const r=await fetch(ADMIN_API+"/public/holidays",{cache:"no-store"});if(!r.ok)throw Error("假日資料讀取失敗");const data=await r.json();holidayDates=Array.isArray(data.holidays)?data.holidays:[];renderHolidayList();}catch(e){$("holidayList").textContent="目前無法讀取假日資料，請稍後重新整理。";}}
function renderHolidayAdmin(){const host=$("holidayAdminList");if(!host)return;host.replaceChildren();[...holidayDates].sort((a,b)=>a.date.localeCompare(b.date)).forEach(item=>{const row=document.createElement("div");row.className="holiday-admin-row";const desc=document.createElement("span");desc.textContent=item.date+" · "+item.name+" ("+item.type+")";const edit=document.createElement("button");edit.type="button";edit.textContent="編輯";edit.onclick=()=>{ $("holidayDate").value=item.date;$("holidayEndDate").value=item.endDate||item.date;$("holidayName").value=item.name;$("holidayType").value=item.type;$("holidayOriginalDate").value=item.date;$("holidaySaveBtn").textContent="儲存修改";};const del=document.createElement("button");del.type="button";del.className="delete-btn";del.textContent="刪除";del.onclick=async()=>{if(!confirm("確定刪除 "+item.date+" "+item.name+"？"))return;holidayDates=holidayDates.filter(x=>x!==item);try{await saveHolidays();}catch(e){msg(e.message,true);}};row.append(desc,edit,del);host.append(row);});}
async function saveHolidays(){const payload={holidays:holidayDates};await adminRequest("/api/holidays",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(payload)});renderHolidayList();renderHolidayAdmin();$("holidayForm").reset();$("holidayOriginalDate").value="";$("holidaySaveBtn").textContent="新增假日";msg("假日資料已儲存，公開頁面已更新。");}
const uploadTimeCache=new Map();
async function getUploadTime(name){if(uploadTimeCache.has(name))return uploadTimeCache.get(name);try{const path="schedules/"+name;const r=await fetch("https://api.github.com/repos/"+OWNER+"/"+REPO+"/commits?path="+encodeURIComponent(path)+"&per_page=1",{headers:{Accept:"application/vnd.github+json"}});if(!r.ok)throw Error("GitHub API "+r.status);const data=await r.json();const iso=data?.[0]?.commit?.committer?.date||data?.[0]?.commit?.author?.date;if(!iso)throw Error("沒有上傳時間");const d=new Date(iso);const label=new Intl.DateTimeFormat("zh-TW",{timeZone:"Asia/Taipei",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",hourCycle:"h23"}).format(d).replace("/","/");uploadTimeCache.set(name,label);return label;}catch(e){return "時間讀取中";}}
async function updateUploadLabels(){
 const options=[...$("excelPeriod").options];
 for(const o of options){const file=excelFiles.find(f=>Number(f.name.match(/^PP([0-9]+)/i)?.[1])===Number(o.value));if(!file)continue;const t=await getUploadTime(file.name);o.textContent="PP"+o.value+" - "+t;}
 const rows=[...$("adminFiles").children];
 for(const row of rows){const n=row.querySelector("strong");if(!n)continue;const name=n.dataset.filename||n.textContent;const t=await getUploadTime(name);n.textContent=name.replace(/\.xlsx?$/i,"")+" - "+t+" (EXCEL)";}
}
function alignDateWithHolidayData(date){if(!date)return null;const y=date.getFullYear(),m=date.getMonth(),day=date.getDate();const exact=holidayDates.find(h=>{const p=String(h.date||"").match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);return p&&+p[1]===y&&+p[2]===m+1&&+p[3]===day;});if(exact)return new Date(y,m,day);const source=holidayDates.find(h=>{const p=String(h.date||"").match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);return p&&+p[2]===m+1&&+p[3]===day;});return source?new Date(+String(source.date).slice(0,4),m,day):new Date(y,m,day);}
function cellDate(c){if(!c||c.v==null)return null;if(c.v instanceof Date&&!Number.isNaN(c.v.getTime()))return alignDateWithHolidayData(new Date(c.v.getFullYear(),c.v.getMonth(),c.v.getDate()));if(typeof c.v==="number"){const p=XLSX.SSF.parse_date_code(c.v);return p&&p.y?alignDateWithHolidayData(new Date(p.y,p.m-1,p.d)):null;}const s=String(c.w||c.v).trim();let m=s.match(/(20\d{2})[\/-年](\d{1,2})[\/-月](\d{1,2})/);if(m)return new Date(+m[1],+m[2]-1,+m[3]);m=s.match(/(\d{1,2})[\/-](\d{1,2})/);if(!m)return null;const month=+m[1],day=+m[2],known=holidayDates.find(h=>{const p=String(h.date||"").match(/^(\d{4})-(\d{2})-(\d{2})$/);return p&&+p[2]===month&&+p[3]===day;});return new Date(known?+known.date.slice(0,4):new Date().getFullYear(),month-1,day);}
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
async function showExcelSchedule(){
 await loadExcelFileList();
 const pp=$("excelPeriod").value,host=$("excelViewer");if(!pp)return;
 host.textContent="正在讀取 PP"+pp+" Excel 班表…";
 try{
  const file=excelFiles.find(f=>Number(f.name.match(/^PP([0-9]+)/i)?.[1])===Number(pp));if(!file)throw Error("找不到 Excel 檔案");const r=await fetch(ADMIN_API+"/public/excel-file?name="+encodeURIComponent(file.name),{cache:"no-store"});
  if(!r.ok)throw Error("找不到 PP"+pp+" 對應的 Excel 檔案。");
  const wb=XLSX.read(await r.arrayBuffer(),{type:"array",cellDates:true}),ws=wb.Sheets[wb.SheetNames[0]];
  renderFullExcelSchedule(ws,pp);
 }catch(e){host.textContent="Excel 班表讀取失敗："+e.message;}
}
function renderSideInfo(ws){
 const old=document.getElementById("excelSidePanel");if(old)old.remove();
 const oldToggle=document.getElementById("excelSideToggle");if(oldToggle)oldToggle.remove();
 const panel=document.createElement("aside");panel.id="excelSidePanel";panel.className="excel-side-panel";panel.hidden=true;
 const head=document.createElement("div");head.className="excel-side-head";
 const title=document.createElement("strong");title.textContent="代碼";
 const hide=document.createElement("button");hide.type="button";hide.className="excel-side-hide";hide.textContent="隱藏";hide.setAttribute("aria-label","隱藏代碼");
 head.append(title,hide);
 const content=document.createElement("div");content.className="excel-side-content";
 const table=document.createElement("table");table.className="excel-side-table";
 const body=document.createElement("tbody");
 let previousCode="";
 for(let rr=2;rr<=20;rr++){
  const tr=document.createElement("tr");
  const codeCell=ws[XLSX.utils.encode_cell({r:rr,c:19})],timeCell=ws[XLSX.utils.encode_cell({r:rr,c:20})];
  const code=String(codeCell?.w??codeCell?.v??"").trim();
  const differentCode=!!code&&!!previousCode&&code!==previousCode;
  for(const [col,cell] of [[19,codeCell],[20,timeCell]]){
   const td=document.createElement("td");
   td.textContent=String(cell?.w??cell?.v??"").trim();td.style.cssText=cssCell(cell);td.style.backgroundColor="#fff";
   if(differentCode)td.classList.add("excel-side-new-code");
   tr.append(td);
  }
  body.append(tr);
  if(code)previousCode=code;
 }
 table.append(body);content.append(table);panel.append(head,content);
 const toggle=document.createElement("button");toggle.type="button";toggle.id="excelSideToggle";toggle.className="excel-side-toggle";toggle.textContent="代碼";toggle.hidden=false;
 hide.onclick=()=>{panel.hidden=true;toggle.hidden=false;};
 toggle.onclick=()=>{panel.hidden=false;toggle.hidden=true;};
 document.body.append(panel,toggle);
}
function renderFullExcelSchedule(ws,pp){
 const host=$("excelViewer");host.replaceChildren();
 const table=document.createElement("table");
 table.className="excel-grid full-excel-grid";const body=document.createElement("tbody");
 const merges=ws["!merges"]||[],covered=new Set(),mergeStarts=new Map();
 merges.forEach(m=>{if(m.s.r<=62&&m.e.r>=0&&m.s.c<=18&&m.e.c>=1){mergeStarts.set(m.s.r+","+m.s.c,m);for(let rr=m.s.r;rr<=m.e.r;rr++)for(let cc=m.s.c;cc<=m.e.c;cc++)if(rr!==m.s.r||cc!==m.s.c)covered.add(rr+","+cc);}});
 const holidayCols=new Set(),sundayCols=new Set([5,12]);
 for(let col=5;col<=18;col++){const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:col})]);if(d&&holidayInfoForDate(d))holidayCols.add(col);}
 for(let rr=0;rr<=62;rr++){
  const tr=document.createElement("tr"),height=ws["!rows"]?.[rr]?.hpt;if(height)tr.style.height=height+"pt";
  for(let col=1;col<=18;col++){
   if(col===4||covered.has(rr+","+col))continue;
   const cell=ws[XLSX.utils.encode_cell({r:rr,c:col})],td=document.createElement("td");
   td.dataset.excelRow=String(rr);td.dataset.excelCol=String(col);
   if(rr<=1)td.classList.add("freeze-top");
   if(col===1)td.classList.add("freeze-left");
   const merge=mergeStarts.get(rr+","+col);if(merge){td.rowSpan=merge.e.r-merge.s.r+1;td.colSpan=merge.e.c-merge.s.c+1;}
   const raw=String(cell?.w??cell?.v??"").trim();
   td.textContent=(col===2||!/^[0-9]+(?:\.[0-9]+)?$/.test(raw))?raw:"";
   td.style.cssText=cssCell(cell);
   td.style.backgroundColor="#fff";
   const width=ws["!cols"]?.[col]?.wpx;if(width)td.style.width=width+"px";
   if(col>=5&&col<=18&&sundayCols.has(col))td.classList.add("excel-sunday");
   if(rr===1&&col>=5&&col<=18&&holidayCols.has(col)){td.classList.add("excel-holiday");const d=cellDate(ws[XLSX.utils.encode_cell({r:0,c:col})]),hi=holidayInfoForDate(d);if(hi)td.title=hi.name+" ("+hi.type+")";}
   if(col>=5&&col<=18){
    const code=raw.toUpperCase().replace(/\s+/g,"");
    if(/(^|[^A-Z])(?:AL|SL)(?=$|[^A-Z])/.test(code)||/(^|[^A-Z0-9])S4(?=$|[^A-Z0-9])/.test(code))td.classList.add("excel-code-al");
    else if(code==="XA"||code==="XA*")td.classList.add("excel-code-xa");
    else if(code==="XH"||code==="XH*")td.classList.add("excel-code-xh");
    if(/^X[AH]\*?$/.test(code))td.title=code+" 班別";
   }
   tr.append(td);
  }
  body.append(tr);
  const dividerLabels={15:"MCAC",37:"SCAC",45:"CCAC",55:"Release"};
  if(rr===7||Object.prototype.hasOwnProperty.call(dividerLabels,rr)){
   const divider=document.createElement("tr");divider.className=rr===7?"excel-heavy-divider":"excel-section-divider";if(dividerLabels[rr])divider.dataset.section=dividerLabels[rr];
   const labelCell=document.createElement("td");labelCell.colSpan=17;labelCell.textContent=dividerLabels[rr]||"";divider.append(labelCell);body.append(divider);
  }
 }
 table.append(body);const sc=document.createElement("div");sc.className="full-excel-scroll";sc.append(table);host.append(sc);
 document.querySelectorAll("[data-jump-section]").forEach(btn=>{
  btn.onclick=()=>{
   const section=String(btn.dataset.jumpSection||"").trim().toUpperCase();
   const target=Array.from(table.querySelectorAll("tr[data-section]")).find(row=>String(row.dataset.section||"").trim().toUpperCase()===section);
   if(!target)return;
   const stickyRows=Array.from(body.rows).filter(row=>row.querySelector("td.freeze-top"));
   const stickyHeight=stickyRows.slice(0,2).reduce((sum,row)=>sum+row.getBoundingClientRect().height,0);
   const targetTop=target.getBoundingClientRect().top-sc.getBoundingClientRect().top+sc.scrollTop;
   sc.scrollTo({top:Math.max(0,targetTop-stickyHeight),behavior:"smooth"});
  };
 });
 renderSideInfo(ws);
 requestAnimationFrame(()=>{
  const firstRow=body.rows[0];
  const firstHeight=firstRow?.getBoundingClientRect().height||0;
  sc.style.setProperty("--freeze-row1-height",firstHeight+"px");
 });
}
$("excelPeriod").onchange=showExcelSchedule;
async function adminRequest(p,o={}){const r=await fetch(ADMIN_API+p,{...o,credentials:"include",headers:{...(o.headers||{})}}),d=await r.json().catch(()=>({error:"伺服器回應錯誤"}));if(!r.ok)throw Error(d.error||"操作失敗");return d;}
function msg(t,err=false){$("adminMessage").textContent=t;$("adminMessage").classList.toggle("error",err);}
async function adminFiles(){
 const host=$("adminFiles");host.textContent="讀取中…";
 try{
  const d=await adminRequest("/api/files");
  const files=(d.files||[]).filter(f=>f&&/^PP[0-9]+\.xlsx?$/i.test(f.name));
  host.replaceChildren();
  if(!files.length){host.textContent="目前沒有 Excel 班表檔案。";return;}
  const removeNames=async(list)=>{let ok=[],fail=[];for(const name of [...new Set(list)]){try{await adminRequest("/api/files?name="+encodeURIComponent(name),{method:"DELETE"});ok.push(name);}catch(e){fail.push(name+"："+e.message);}}return {ok,fail};};
  const controls=document.createElement("div");controls.className="file-bulk-controls";
  const allLabel=document.createElement("label"),all=document.createElement("input");all.type="checkbox";allLabel.append(all,document.createTextNode(" 全選"));
  const bulk=document.createElement("button");bulk.type="button";bulk.className="delete-btn";bulk.textContent="刪除勾選檔案";bulk.disabled=true;controls.append(allLabel,bulk);host.append(controls);
  const checks=[];
  const refresh=()=>{bulk.disabled=!checks.some(x=>x.checked);all.checked=checks.length>0&&checks.every(x=>x.checked);all.indeterminate=checks.some(x=>x.checked)&&!all.checked;};
  all.onchange=()=>{checks.forEach(x=>x.checked=all.checked);refresh();};
  files.forEach(f=>{
   const row=document.createElement("div");row.className="file-row";
   const left=document.createElement("label");left.className="file-row-select";
   const cb=document.createElement("input");cb.type="checkbox";cb.value=f.name;cb.setAttribute("aria-label","選取 "+f.name);cb.onchange=refresh;checks.push(cb);
   const n=document.createElement("strong");n.textContent=f.name;n.dataset.filename=f.name;left.append(cb,n);
   const b=document.createElement("button");b.className="delete-btn";b.textContent="刪除";
   b.onclick=async()=>{if(!confirm("確定永久刪除 "+f.name+"？"))return;b.disabled=true;const result=await removeNames([f.name]);msg("刪除完成：成功 "+result.ok.length+" 個，失敗 "+result.fail.length+" 個。"+(result.fail.length?"\\n"+result.fail.join("；"):""),result.fail.length>0);await adminFiles();await loadExcelSchedule();};
   row.append(left,b);host.append(row);
  });
  bulk.onclick=async()=>{const selected=checks.filter(x=>x.checked).map(x=>x.value);if(!selected.length)return;if(!confirm("確定永久刪除選取的 Excel 檔案？\\n"+selected.join("\\n")))return;bulk.disabled=true;const result=await removeNames(selected);msg("批次刪除完成：成功 "+result.ok.length+" 個，失敗 "+result.fail.length+" 個。"+(result.fail.length?"\\n"+result.fail.join("；"):""),result.fail.length>0);await adminFiles();await loadExcelSchedule();};
  updateUploadLabels();
 }catch(e){host.textContent=e.message;}
}
async function checkAdmin(){const d=await adminRequest("/api/me");if(d.login!=="admin")throw Error("登入驗證未完成，請重新登入。");$("loginBox").hidden=true;$("adminTools").hidden=false;await adminFiles();const hd=await adminRequest("/api/holidays");holidayDates=hd.holidays||[];renderHolidayList();renderHolidayAdmin();return true;}
function switchTab(tab){const views={excel:["excelView","excelTab"],info:["infoView","infoTab"],manage:["manageView","manageTab"],search:["searchView","searchTab"]};Object.entries(views).forEach(([key,[view,button]])=>{$(view).hidden=key!==tab;$(button).classList.toggle("active",key===tab);});if(tab==="excel")loadExcelSchedule();}
$("excelTab").onclick=()=>switchTab("excel");
$("manageTab").onclick=()=>switchTab("manage");
$("infoTab").onclick=()=>switchTab("info");$("searchTab").onclick=()=>switchTab("search");
$("loginBtn").onclick=async()=>{const username=$("adminUsername").value.trim(),password=$("adminPassword").value;const b=$("loginBtn");b.disabled=true;msg("正在驗證帳號密碼…");try{await adminRequest("/auth/login",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({username,password})});$("adminPassword").value="";await checkAdmin();msg("登入成功，管理功能已開啟。");}catch(e){msg(e.message,true);}finally{b.disabled=false;}};
$("adminPassword").addEventListener("keydown",e=>{if(e.key==="Enter")$("loginBtn").click();});
$("logoutBtn").onclick=async()=>{try{await adminRequest("/auth/logout",{method:"POST"});}catch{}$("loginBox").hidden=false;$("adminTools").hidden=true;msg("已登出。");};
$("uploadBtn").onclick=async()=>{const files=[...$("scheduleFile").files];if(!files.length){msg("請選擇 Excel 檔案。",true);return;}const jobs=files.map(file=>{const ext=file.name.split(".").pop().toLowerCase(),match=file.name.match(/^PP([0-9]+)\.xlsx?$/i);return {file,pp:match?+match[1]:0,ext,name:match?"PP"+(+match[1])+"."+ext:file.name};});const btn=$("uploadBtn");btn.disabled=true;let ok=[],failed=[];try{for(let i=0;i<jobs.length;i++){const {file,pp,ext,name}=jobs[i];if(!/^xlsx?$/.test(ext)||!pp||pp>99){failed.push(file.name+"：檔名請使用 PP編號.xlsx 或 PP編號.xls");continue;}if(file.size>10*1024*1024){failed.push(name+"：超過 10 MB");continue;}msg("正在上傳 "+(i+1)+"/"+jobs.length+"："+name+"…");try{const bytes=new Uint8Array(await file.arrayBuffer());let binary="";for(let j=0;j<bytes.length;j+=0x8000)binary+=String.fromCharCode(...bytes.subarray(j,j+0x8000));await adminRequest("/api/upload",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name,content:btoa(binary)})});ok.push(name);}catch(e){failed.push(name+"："+e.message);}}$("scheduleFile").value="";await adminFiles();await loadExcelSchedule();msg("上傳完成：成功 "+ok.length+" 個，失敗 "+failed.length+" 個。"+(ok.length?"\n成功："+ok.join("、"):"")+(failed.length?"\n失敗："+failed.join("；"):""),failed.length>0);}finally{btn.disabled=false;}};

function holidayInfoForDate(date){
 if(!date)return null;
 const target=new Date(date.getFullYear(),date.getMonth(),date.getDate());
 for(const h of holidayDates){
  const p=String(h.date||"").match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);if(!p)continue;
  const first=new Date(+p[1],+p[2]-1,+p[3]);
  const ep=String(h.endDate||h.date||"").match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  const last=ep?new Date(+ep[1],+ep[2]-1,+ep[3]):first;
  if(target>=first&&target<=last)return h;
 }
 return null;
}
function normalizeGuardName(s){return String(s||"").normalize("NFKC").toLowerCase().replace(/[，、]/g,",").replace(/\s+/g," ").trim();}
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
   const range=XLSX.utils.decode_range("B1:S63"),rows=[];
   for(let rr=2;rr<=Math.min(range.e.r,62);rr++){
    const name=ws[XLSX.utils.encode_cell({r:rr,c:1})]?.v;
    if(name==null||!normalizeGuardName(name).includes(query))continue;
    const lc=ws[XLSX.utils.encode_cell({r:rr,c:3})],label=String(lc?.w??lc?.v??"").trim();
    const cells=dates.map(x=>({date:x.date,value:ws[XLSX.utils.encode_cell({r:rr,c:x.col})]?.w??ws[XLSX.utils.encode_cell({r:rr,c:x.col})]?.v??""}));
    if(cells.some(x=>String(x.value).trim()!==""))rows.push({label,cells});
   }
   if(rows.length)results.push({pp,dates,rows});
  }
  host.replaceChildren();
  if(!results.length){host.textContent="沒有找到符合姓名的班表，請確認姓名拼法，以及該 PP 是否已上傳 Excel。";return;}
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
   const todayParts=new Intl.DateTimeFormat("en-US",{timeZone:"Asia/Taipei",month:"2-digit",day:"2-digit"}).formatToParts(new Date());
   const todayMonth=Number(todayParts.find(p=>p.type==="month")?.value||0);
   const todayDay=Number(todayParts.find(p=>p.type==="day")?.value||0);
   const isTaipeiToday=d=>d instanceof Date&&!Number.isNaN(d.getTime())&&d.getMonth()+1===todayMonth&&d.getDate()===todayDay;
   group.dates.forEach((x,i)=>{const td=document.createElement("td");td.textContent=x.date?(x.date.getMonth()+1)+"/"+x.date.getDate():"";if(i===0||i===7)td.classList.add("sunday-column");const holiday=holidayInfoForDate(x.date);if(holiday){td.classList.add("holiday-column");td.title=holiday.name+" ("+holiday.type+")";}if(isTaipeiToday(x.date))td.classList.add("today-focus","today-focus-date");dateRow.append(td);});tbody.append(dateRow);
   group.rows.forEach(row=>{const tr=document.createElement("tr"),th=document.createElement("th");th.textContent="班別";tr.append(th);row.cells.forEach((x,i)=>{const td=document.createElement("td");const raw=String(x.value??"").trim();td.textContent=/^[0-9]+(?:\.[0-9]+)?$/.test(raw)?"":raw;const code=raw.toUpperCase();if(/(^|[^A-Z])(?:AL|SL)(?=$|[^A-Z])/.test(code)||/(^|[^A-Z0-9])S4(?=$|[^A-Z0-9])/.test(code))td.classList.add("leave-code");if(/^X[AH]\*?$/i.test(raw)){td.classList.add("holiday-column");td.title="XA / XH 班別";}if(i===0||i===7)td.classList.add("sunday-column");if(isTaipeiToday(x.date))td.classList.add("today-focus","today-focus-shift");tr.append(td);});tbody.append(tr);});
  });
  table.append(tbody);scroll.append(table);host.append(scroll);
 }catch(e){host.textContent="查詢失敗："+e.message;}finally{button.disabled=false;}
}
$("guardSearchBtn").onclick=searchGuardSchedules;
$("guardSearch").addEventListener("keydown",e=>{if(e.key==="Enter")searchGuardSchedules();});
$("holidayForm").onsubmit=async e=>{e.preventDefault();const date=$("holidayDate").value,endDate=$("holidayEndDate").value||date,name=$("holidayName").value.trim(),type=$("holidayType").value,original=$("holidayOriginalDate").value;if(!date||!endDate||!name){msg("請填寫開始日期、結束日期及假日名稱。",true);return;}const start=new Date(date+"T12:00:00"),end=new Date(endDate+"T12:00:00");if(end<start){msg("結束日期不可早於開始日期。",true);return;}const entries=[];for(let d=new Date(start);d<=end;d.setDate(d.getDate()+1)){const iso=d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");entries.push({date:iso,name,type});}if(original){holidayDates=holidayDates.filter(x=>x.date!==original);if(entries.some(e=>holidayDates.some(x=>x.date===e.date))){msg("日期範圍內已有其他假日資料，請先處理重複日期。",true);return;}holidayDates.push(...entries);}else{const duplicate=entries.find(e=>holidayDates.some(x=>x.date===e.date));if(duplicate){msg(duplicate.date+" 已有假日資料，請調整日期範圍或先編輯既有假日。",true);return;}holidayDates.push(...entries);}try{await saveHolidays();}catch(err){msg(err.message,true);}};$("holidayForm").addEventListener("reset",()=>{setTimeout(()=>{$("holidayOriginalDate").value="";$("holidaySaveBtn").textContent="新增假日";},0);});(async function initializeApp(){await loadHolidays();await loadExcelSchedule();checkAdmin().catch(()=>{$("loginBox").hidden=false;$("adminTools").hidden=true;});})();