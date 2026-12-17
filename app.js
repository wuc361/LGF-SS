pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

const OWNER = "wuc361";
const REPO = "lgf-schedule";
const BRANCH = "main";
const SCHEDULE_DIR = "schedules";
const ADMIN_API = "https://lgf-schedule-admin.k-k-nunu.workers.dev";
const $ = id => document.getElementById(id);
const adminPanel=$("adminPanel"), loginBtn=$("loginBtn"), logoutBtn=$("logoutBtn");
let schedules = [];

const dateText = value => {
  const [y,m,d] = value.split("-").map(Number);
  return new Intl.DateTimeFormat("zh-TW",{year:"numeric",month:"2-digit",day:"2-digit"}).format(new Date(y,m-1,d));
};
const taiwanToday = () => new Intl.DateTimeFormat("en-CA",{
  timeZone:"Asia/Taipei",year:"numeric",month:"2-digit",day:"2-digit"
}).format(new Date());

function dateRangesFromText(text) {
  const normalized = text.replace(/\s+/g," ");
  const patterns = [
    /((?:20\d{2})[年/.-]\s?\d{1,2}[月/.-]\s?\d{1,2}日?)[^0-9]{0,24}((?:20\d{2})[年/.-]\s?\d{1,2}[月/.-]\s?\d{1,2}日?)/g,
    /(20\d{2}\s*年?\s*\d{1,2}\s*月\s*\d{1,2}\s*日?)[^0-9]{0,24}(20\d{2}\s*年?\s*\d{1,2}\s*月\s*\d{1,2}\s*日?)/g
  ];
  for (const pattern of patterns) {
    const match = pattern.exec(normalized);
    if (match) {
      const dates = [match[1],match[2]].map(parseDate);
      if (dates.every(Boolean)) return dates;
    }
  }
  const matches = [...normalized.matchAll(/(20\d{2})\s*[年/.-]\s*(\d{1,2})\s*[月/.-]\s*(\d{1,2})\s*日?/g)];
  const explicit = matches.map(m=>iso(m[1],m[2],m[3])).filter(Boolean);
  if (explicit.length >= 2) return [explicit[0],explicit[1]];

  // Many LGF PDFs show MM/DD dates in the header and the year only in the print timestamp.
  const header = normalized.slice(0,1800);
  const stamp = header.match(/(?:Printed\s+on|列印時間|列印日期)[^0-9]*(\d{1,2})\/(\d{1,2})\/(20\d{2})/i)
    || header.match(/(\d{1,2})\/(\d{1,2})\/(20\d{2})/);
  if (stamp) {
    const printMonth=Number(stamp[1]), printYear=Number(stamp[3]);
    const md=[...header.matchAll(/(1[0-2]|0?[1-9])\s*\/\s*(3[01]|[12]\d|0?[1-9])/g)]
      .map(m=>[Number(m[1]),Number(m[2])]);
    let run=[];
    for (const pair of md) {
      if (!run.length) run=[pair];
      else {
        const [pm,pd]=run[run.length-1];
        const lastDay=new Date(2024,pm,0).getDate();
        const nextMonth=pd===lastDay?pm%12+1:pm;
        const nextDay=pd===lastDay?1:pd+1;
        if(pair[0]===nextMonth&&pair[1]===nextDay) run.push(pair);
        else run=[pair];
      }
      if(run.length>=14) {
        const first=run[0], last=run[13];
        const year=first[0]<printMonth?printYear+1:printYear;
        const endYear=last[0]<first[0]?year+1:year;
        const start=iso(year,first[0],first[1]), end=iso(endYear,last[0],last[1]);
        if(start&&end)return [start,end];
        break;
      }
    }
  }
  return null;
}
function parseDate(raw) {
  const m = raw.match(/(20\d{2})\s*[年/.-]\s*(\d{1,2})\s*[月/.-]\s*(\d{1,2})/);
  return m ? iso(m[1],m[2],m[3]) : null;
}
function iso(y,m,d) {
  const date = new Date(Number(y),Number(m)-1,Number(d));
  if (date.getFullYear()!==Number(y)||date.getMonth()!==Number(m)-1||date.getDate()!==Number(d)) return null;
  return [y,String(m).padStart(2,"0"),String(d).padStart(2,"0")].join("-");
}
function datesFromFilename(name) {
  const m = name.match(/(20\d{2})[-_](\d{1,2})[-_](\d{1,2}).*?(20\d{2})[-_](\d{1,2})[-_](\d{1,2})/i);
  return m ? [iso(m[1],m[2],m[3]),iso(m[4],m[5],m[6])] : null;
}
async function readPdfDates(url,name) {
  const filenameDates=datesFromFilename(name);
  if(filenameDates?.every(Boolean)) return filenameDates;
  const response=await fetch(url);
  if(!response.ok) throw new Error("PDF download failed");
  const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await response.arrayBuffer())}).promise;
  let text="";
  for(let n=1;n<=Math.min(pdf.numPages,2);n++){
    const page=await pdf.getPage(n);
    const content=await page.getTextContent();
    text+=" "+content.items.map(item=>item.str).join(" ");
  }
  await pdf.destroy();
  return dateRangesFromText(text);
}
async function loadSchedules() {
  const endpoint=`https://api.github.com/repos/${OWNER}/${REPO}/contents/${SCHEDULE_DIR}?ref=${BRANCH}`;
  try {
    const response=await fetch(endpoint,{headers:{Accept:"application/vnd.github+json"},cache:"no-store"});
    if(response.status===404){renderEmpty("尚未建立 schedules 資料夾，請管理者在 GitHub 新增資料夾及 PDF。");return;}
    if(!response.ok) throw new Error("GitHub API "+response.status);
    const files=await response.json();
    const pdfFiles=files.filter(file=>file.type==="file"&&file.name.toLowerCase().endsWith(".pdf"));
    const results=await Promise.all(pdfFiles.map(async file=>{
      try {
        const dates=await readPdfDates(file.download_url,file.name);
        if(!dates) return {...file,unreadableDate:true};
        return {...file,startDate:dates[0],endDate:dates[1]};
      } catch(error) { return {...file,unreadableDate:true}; }
    }));
    schedules=results.filter(item=>item.startDate&&item.endDate&&item.startDate<=item.endDate)
      .sort((a,b)=>b.startDate.localeCompare(a.startDate));
    renderSelect();
    const unrecognized=results.filter(item=>item.unreadableDate).length;
    if(unrecognized) showNotice(`${unrecognized} 個 PDF 無法自動辨識日期，請將日期加入檔名，例如 PP27_2027-01-10_2027-01-23.pdf。`);
  } catch(error) {
    renderEmpty("目前無法讀取 GitHub 班表清單。請稍後重新整理頁面。");
  }
}
function showNotice(message) {
  const notice=document.createElement("p");
  notice.className="notice";
  notice.textContent=message;
  $("viewer").before(notice);
}
function renderEmpty(message) {
  $("period").innerHTML='<option value="">目前沒有可用班表</option>';
  $("range").textContent="";
  $("viewer").innerHTML="";
  const empty=document.createElement("div");
  empty.className="empty";
  empty.textContent=message;
  $("viewer").append(empty);
}
function renderSelect() {
  const select=$("period");
  select.innerHTML="";
  if(!schedules.length){renderEmpty("目前沒有可辨識日期的班表 PDF。請確認 PDF 內含起訖日期，或將日期加入檔名。");return;}
  const today=taiwanToday();
  const current=schedules.find(item=>item.startDate<=today&&item.endDate>=today);
  schedules.forEach((item,index)=>{
    const option=document.createElement("option");
    option.value=String(index);
    option.textContent=`${item.name.replace(/\.pdf$/i,"")}（${dateText(item.startDate)}－${dateText(item.endDate)}）`;
    if(current?item===current:index===0) option.selected=true;
    select.append(option);
  });
  showSelected();
}
async function showSelected() {
  const item=schedules[Number($("period").value)];
  if(!item)return;
  $("range").textContent=`${dateText(item.startDate)} 至 ${dateText(item.endDate)}`;
  $("viewer").innerHTML='<div class="empty">班表載入中…</div>';
  try {
    const response=await fetch(item.download_url);
    if(!response.ok) throw new Error("PDF download failed");
    const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await response.arrayBuffer())}).promise;
    const page=await pdf.getPage(1);
    const base=page.getViewport({scale:1});
    const scale=Math.min(2,Math.max(1,Math.min(1200/base.width,1.7)));
    const viewport=page.getViewport({scale});
    const canvas=document.createElement("canvas");
    const context=canvas.getContext("2d");
    canvas.width=viewport.width;
    canvas.height=viewport.height;
    canvas.setAttribute("aria-label",item.name+" 第一頁");
    $("viewer").replaceChildren(canvas);
    await page.render({canvasContext:context,viewport}).promise;
    await pdf.destroy();
  } catch(error) {
    $("viewer").innerHTML='<div class="empty">PDF 載入失敗，請確認檔案可公開讀取後重新整理。</div>';
  }
}
$("period").addEventListener("change",showSelected);
async function adminRequest(path,options={}) {
  const response=await fetch(ADMIN_API+path,{...options,credentials:"include"});
  const data=await response.json().catch(()=>({error:"伺服器回應格式錯誤"}));
  if(!response.ok) throw new Error(data.error||"管理操作失敗（HTTP "+response.status+"）");
  return data;
}
function setAdminMessage(message,isError=false) {
  const el=$("adminMessage"); el.textContent=message; el.classList.toggle("error",isError);
}
function bytesText(bytes) {
  if(bytes<1024)return bytes+" B";
  if(bytes<1048576)return (bytes/1024).toFixed(1)+" KB";
  return (bytes/1048576).toFixed(1)+" MB";
}
async function loadAdminFiles() {
  const host=$("adminFiles"); host.textContent="正在讀取檔案…";
  try {
    const data=await adminRequest("/api/files");
    host.replaceChildren();
    if(!data.files?.length){host.textContent="目前沒有已上傳的 PDF。";return;}
    data.files.forEach(file=>{
      const row=document.createElement("div"); row.className="file-row";
      const info=document.createElement("div"); info.className="file-info";
      const name=document.createElement("strong"); name.textContent=file.name;
      const size=document.createElement("span"); size.textContent=bytesText(file.size||0);
      info.append(name,size);
      const del=document.createElement("button"); del.className="delete-btn"; del.textContent="刪除";
      del.addEventListener("click",async()=>{
        if(!confirm("確定要刪除 "+file.name+"？此操作會從班表資料庫永久刪除檔案。"))return;
        del.disabled=true;
        try { await adminRequest("/api/files?name="+encodeURIComponent(file.name),{method:"DELETE"}); setAdminMessage("已刪除："+file.name); await loadAdminFiles(); await loadSchedules(); }
        catch(e){setAdminMessage(e.message,true);del.disabled=false;}
      });
      row.append(info,del);host.append(row);
    });
  } catch(e) {host.textContent=e.message; if(e.message.includes("Unauthorized")){adminPanel.hidden=true;loginBtn.hidden=false;logoutBtn.hidden=true;$("adminStatus").hidden=true;}}
}
async function checkAdmin() {
  try {
    const data=await adminRequest("/api/me");
    if(data.login==="wuc361"){adminPanel.hidden=false;loginBtn.hidden=true;logoutBtn.hidden=false;$("adminStatus").hidden=false;await loadAdminFiles();}
  } catch(e) { /* public viewing remains available without a session */ }
}
loginBtn.addEventListener("click",()=>location.href=ADMIN_API+"/auth/login");
logoutBtn.addEventListener("click",()=>location.href=ADMIN_API+"/auth/logout");
$("uploadBtn").addEventListener("click",async()=>{
  const file=$("pdfFile").files[0];
  if(!file){setAdminMessage("請先選擇 PDF 檔案。",true);return;}
  if(!file.name.toLowerCase().endsWith(".pdf")||file.size>10*1024*1024){setAdminMessage("僅接受 10 MB 以下的 PDF 檔案。",true);return;}
  const button=$("uploadBtn");button.disabled=true;setAdminMessage("正在上傳…");
  try {
    const buffer=await file.arrayBuffer(), bytes=new Uint8Array(buffer);
    let binary=""; const chunk=0x8000;
    for(let i=0;i<bytes.length;i+=chunk)binary+=String.fromCharCode(...bytes.subarray(i,i+chunk));
    const content=btoa(binary);
    await adminRequest("/api/upload",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name:file.name,content})});
    $("pdfFile").value="";setAdminMessage("上傳成功："+file.name);
    await loadAdminFiles();await loadSchedules();
  } catch(e){setAdminMessage(e.message,true);}
  finally{button.disabled=false;}
});
loadSchedules();
checkAdmin();