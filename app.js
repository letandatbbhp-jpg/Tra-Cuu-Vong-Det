const DEFAULT_PASSWORD="123456";
const $=id=>document.getElementById(id);
let records=[];
const norm=s=>String(s??"").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
function setCount(){ $("count").textContent=`${records.length} dòng dữ liệu đang lưu trên thiết bị này.`;}
function showResult(msg,cls="empty"){ $("result").className="result "+cls; $("result").innerHTML=msg;}
function safe(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}

async function ensureXLSX(){
 if(window.XLSX)return true;
 const urls=[
  "./xlsx.full.min.js",
  "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js",
  "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"
 ];
 for(const url of urls){
  try{
   await new Promise((resolve,reject)=>{
    const script=document.createElement("script");
    script.src=url;
    script.onload=()=>resolve();
    script.onerror=()=>{script.remove();reject(new Error("Không tải được "+url));};
    document.head.appendChild(script);
   });
   if(window.XLSX)return true;
  }catch(e){}
 }
 return false;
}

async function loadData(){try{const saved=localStorage.getItem("vd_records");records=saved?JSON.parse(saved):await (await fetch("data.json")).json();}catch(e){records=[];}setCount();}
function search(){
 const w=Number($("width").value),g=Number($("gsm").value),t=norm($("kind").value);
 if(!w||!g||!t){showResult("Vui lòng nhập đủ khổ, định lượng và loại manh.","error");return;}
 const hits=records.filter(r=>w>=Number(r.min)&&w<=Number(r.max)&&Number(r.gsm)===g&&norm(r.type)===t);
 if(hits.length===1){
  const r=hits[0];
  showResult(`<div class="result-title">Kết quả phù hợp</div>
   <div class="result-row featured"><span>Phi / Vòng dệt</span><strong>${safe(r.ring)} mm</strong></div>
   <div class="result-row"><span>Máy dệt số</span><strong>${safe(r.machine||"Chưa có thông tin")}</strong></div>
   <div class="result-row"><span>Ghi chú thêm</span><strong>${safe(r.note||"Không có")}</strong></div>
   <div class="details">Khoảng khổ áp dụng: ${safe(r.min)}–${safe(r.max)} mm<br>Định lượng: ${safe(r.gsm)} g/m²<br>Loại manh: ${safe(r.type)}</div>`,"success");
 } else if(hits.length>1){showResult(`Tìm thấy ${hits.length} dòng dữ liệu phù hợp. Cần quản lý kiểm tra dữ liệu bị trùng hoặc chồng lấn.`,"error");}
 else{showResult("Không tìm thấy thông số phù hợp trong dữ liệu hiện có.","error");}
}
$("search").addEventListener("click",search);
$("adminOpen").onclick=()=>{$("admin").classList.remove("hidden");$("admin").scrollIntoView({behavior:"smooth"});};
$("closeAdmin").onclick=()=> $("admin").classList.add("hidden");
$("loginBtn").onclick=()=>{if($("password").value===localStorage.getItem("vd_admin_password")||(!localStorage.getItem("vd_admin_password")&&$("password").value===DEFAULT_PASSWORD)){$("login").classList.add("hidden");$("manager").classList.remove("hidden");}else alert("Mật khẩu không đúng.");};
$("logout").onclick=()=>{$("manager").classList.add("hidden");$("login").classList.remove("hidden");$("password").value="";};
function validate(list){
 if(!list.length)return "File không có dữ liệu. Kiểm tra sheet Du lieu và dòng tiêu đề.";
 for(let i=0;i<list.length;i++){
  const r=list[i];
  if(!Number.isFinite(+r.min)||!Number.isFinite(+r.max)||!Number.isFinite(+r.gsm)||!Number.isFinite(+r.ring)||+r.min>+r.max)
   return `Dòng dữ liệu ${i+2}: cột A, B, C và E phải là số hợp lệ; Khổ cận dưới không được lớn hơn Khổ cận trên.`;
  if(!["caro","jumbo"].includes(norm(r.type)))
   return `Dòng dữ liệu ${i+2}: cột D (Loại manh) chỉ được nhập Caro hoặc Jumbo.`;
 }
 for(let i=0;i<list.length;i++)for(let j=i+1;j<list.length;j++){
  const a=list[i],b=list[j];
  if(+a.gsm===+b.gsm&&norm(a.type)===norm(b.type)&&Math.max(+a.min,+b.min)<=Math.min(+a.max,+b.max))
   return `Cảnh báo: dòng ${i+2} và ${j+2} có khoảng khổ chồng lấn với cùng định lượng và loại manh. Hãy kiểm tra dữ liệu.`;
 }
 return "";
}
$("importBtn").onclick=async()=>{
 const f=$("excelFile").files[0];
 if(!f){$("importStatus").textContent="Vui lòng chọn file Excel.";return;}
 $("importStatus").className="result empty";
 $("importStatus").textContent="Đang tải bộ đọc Excel...";
 const ready=await ensureXLSX();
 if(!ready){$("importStatus").className="result error";$("importStatus").textContent="Không tải được bộ đọc Excel. Hãy kiểm tra Internet, tải lại ứng dụng rồi thử lại.";return;}
 try{
  const buf=await f.arrayBuffer(),book=XLSX.read(buf,{type:"array"});
  const sheet=book.Sheets["Du lieu"]||book.Sheets[book.SheetNames[0]];
  const raw=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null});
  const list=[];
  for(let i=1;i<raw.length;i++){
   const a=raw[i]||[];
   // Ignore instruction/notes rows when the required A:E cells are all empty.
   if(a.slice(0,5).every(v=>v===null||String(v).trim()===""))continue;
   const required=["Khổ cận dưới (A)","Khổ cận trên (B)","Định lượng (C)","Loại manh (D)","Phi/Vòng dệt (E)"];
   const missing=a.slice(0,5).map((v,k)=>(v===null||String(v).trim()==="")?required[k]:null).filter(Boolean);
   if(missing.length)throw Error(`Dòng Excel ${i+1} thiếu: ${missing.join(", ")}. Hãy kiểm tra dòng này trong sheet Du lieu.`);
   const kind=norm(a[3]);
   if(!["caro","jumbo"].includes(kind))throw Error(`Dòng ${i+1}: Loại manh phải là Caro hoặc Jumbo.`);
   list.push({min:Number(a[0]),max:Number(a[1]),gsm:Number(a[2]),type:kind==="caro"?"Caro":"Jumbo",ring:a[4],machine:a[5]??"",note:a[6]??""});
  }
  const err=validate(list);if(err)throw Error(err);
  localStorage.setItem("vd_records",JSON.stringify(list));records=list;setCount();
  $("importStatus").className="result success";
  $("importStatus").textContent=`Cập nhật thành công ${list.length} dòng. Đã nhập đủ các trường Phi/Vòng dệt, Máy dệt số và Ghi chú thêm. Dữ liệu cũ trên thiết bị này đã được thay thế.`;
  showResult("Dữ liệu đã được cập nhật. Bạn có thể tra cứu ngay.","success");
 }catch(e){$("importStatus").className="result error";$("importStatus").textContent="Không cập nhật: "+e.message;}
};
if("serviceWorker" in navigator)window.addEventListener("load",()=>navigator.serviceWorker.register("./sw.js").catch(()=>{}));
loadData();
$("net").textContent=navigator.onLine?"Có kết nối":"Ngoại tuyến";
window.addEventListener("online",()=>$("net").textContent="Có kết nối");
window.addEventListener("offline",()=>$("net").textContent="Ngoại tuyến");
