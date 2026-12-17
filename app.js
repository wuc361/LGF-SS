// Set this to the deployed Cloudflare Worker URL, e.g. https://lgf-schedule-api.<account>.workers.dev
const API_BASE = "https://REPLACE-WITH-YOUR-WORKER-URL";
pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
const $ = id => document.getElementById(id);
let token = sessionStorage.getItem("lgf_admin_token") || "";
let schedules = [];
const api = (path, options={}) => fetch(API_BASE + path, {...options, headers:{...(options.headers||{}), ...(token?{Authorization:"Bearer "+token}:{})}});
const dateText = s => new Date(s+"T00:00:00").toLocaleDateString("zh-TW",{year:"numeric",month:"2-digit",day:"2-digit"});
async function loadSchedules(){
  if(API_BASE.includes("REPLACE-WITH")){$("period").innerHTML='<option>尚未設定 API</option>'; $("viewer").innerHTML='<div class="empty">網站前端已建立，尚待設定 Cloudflare Worker API。</div>'; return;}
  try{const r=await api("/api/schedules"); if(!r.ok)throw Error("讀取班表失敗"); schedules=await r.json(); renderSelect(); renderAdmin();}
  catch(e){$("viewer").innerHTML='<div class="empty">目前無法連線至班表服務，請稍後再試。</div>';}
}
function renderSelect(){
 const sel=$("period"); sel.innerHTML="";
 const today=new Date().toLocaleDateString("en-CA",{timeZone:"Asia/Taipei"});
 const current=schedules.find(x=>x.startDate<=today&&x.endDate>=today);
 [...schedules].sort((a,b)=>b.startDate.localeCompare(a.startDate)).forEach(x=>{const o=document.createElement("option");o.value=x.key;o.textContent=x.title+"（"+dateText(x.startDate)+"－"+dateText(x.endDate)+"）";if(current?.key===x.key)o.selected=true;sel.append(o)});
 if(!schedules.length){sel.innerHTML='<option value="">目前沒有班表</option>'; $("range").textContent=""; $("viewer").innerHTML='<div class="empty">目前沒有可顯示的班表。</div>';return;}
 showSelected();
}
async function showSelected(){
 const item=schedules.find(x=>x.key===$("period").value);if(!item)return;
 $("range").textContent=dateText(item.startDate)+" 至 "+dateText(item.endDate);
 $("viewer").innerHTML='<p class="muted">班表載入中…</p>';
 try{const r=await api("/api/pdf/"+encodeURIComponent(item.key));if(!r.ok)throw Error();const data=new Uint8Array(await r.arrayBuffer());const pdf=await pdfjsLib.getDocument({data}).promise;const page=await pdf.getPage(1);const viewport=page.getViewport({scale:1.5});const canvas=document.createElement("canvas");const ctx=canvas.getContext("2d");canvas.width=viewport.width;canvas.height=viewport.height;$("viewer").replaceChildren(canvas);await page.render({canvasContext:ctx,viewport}).promise;await pdf.destroy();}
 catch(e){$("viewer").innerHTML='<div class="empty">班表載入失敗，請重新整理頁面。</div>';}
}
function renderAdmin(){
 $("adminPanel").classList.toggle("hidden",!token);$("adminBtn").classList.toggle("hidden",!!token);
 if(!token)return;
 $("adminList").innerHTML="";
 schedules.forEach(x=>{const row=document.createElement("div");row.className="admin-row";const t=document.createElement("span");t.textContent=x.title+" · "+x.startDate+" 至 "+x.endDate;const b=document.createElement("button");b.className="danger";b.textContent="刪除";b.onclick=async()=>{if(!confirm("確定永久刪除此班表？"))return;const r=await api("/api/schedules/"+encodeURIComponent(x.key),{method:"DELETE"});if(r.ok)loadSchedules();else alert("刪除失敗");};row.append(t,b);$("adminList").append(row);});
}
$("period").addEventListener("change",showSelected);
$("adminBtn").onclick=()=>$("loginDialog").classList.remove("hidden");
$("closeLogin").onclick=()=>$("loginDialog").classList.add("hidden");
$("loginForm").onsubmit=async e=>{e.preventDefault();try{const r=await fetch(API_BASE+"/api/login",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({password:$("password").value})});if(!r.ok)throw Error();const d=await r.json();token=d.token;sessionStorage.setItem("lgf_admin_token",token);$("loginDialog").classList.add("hidden");$("password").value="";renderAdmin();}catch(e){$("loginError").textContent="密碼錯誤或登入服務尚未設定。";}};
$("logoutBtn").onclick=()=>{token="";sessionStorage.removeItem("lgf_admin_token");renderAdmin();};
$("pdfFile").addEventListener("change",async()=>{const f=$("pdfFile").files[0];if(!f)return;try{const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await f.arrayBuffer())}).promise;let text="";for(let n=1;n<=Math.min(pdf.numPages,2);n++){const p=await pdf.getPage(n);const c=await p.getTextContent();text+=" "+c.items.map(i=>i.str).join(" ");}const dates=[...text.matchAll(/(20\d{2})[\/年.-]\s?(\d{1,2})[\/月.-]\s?(\d{1,2})/g)].map(m=>m[1]+"-"+m[2].padStart(2,"0")+"-"+m[3].padStart(2,"0"));if(dates.length>=2){$("startDate").value=dates[0];$("endDate").value=dates[1];}await pdf.destroy();}catch(e){/* dates can be entered manually */}});
$("uploadForm").onsubmit=async e=>{e.preventDefault();const f=$("pdfFile").files[0];if(!f)return;const fd=new FormData();fd.append("file",f);fd.append("startDate",$("startDate").value);fd.append("endDate",$("endDate").value);const r=await api("/api/upload",{method:"POST",body:fd});if(r.ok){$("uploadForm").reset();await loadSchedules();alert("班表上傳成功");}else alert("上傳失敗，請確認管理者登入及日期。");};
loadSchedules();