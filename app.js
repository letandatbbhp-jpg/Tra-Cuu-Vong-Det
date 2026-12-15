const DEFAULT_PASSWORD="123456";
const $=id=>document.getElementById(id);
let records=[];
const norm=s=>String(s??"").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
function setCount(){ $("count").textContent=`${records.length} dòng dữ liệu đang lưu trên thiết bị này.`;}
function showResult(msg,cls="empty"){ $("result").className="result "+cls; $("result").innerHTML=msg;}
async function loadData(){try{const saved=localStorage.getItem("vd_records");records=saved?JSON.parse(saved):await (await fetch("data.json")).json();}catch(e){records=[];}setCount();}
function search(){const w=Number($("width").value),g=Number($("gsm").value),t=norm($("kind").value);if(!w||!g||!t){showResult("Vui lòng nhập đủ khổ, định lượng và loại manh.","error");return;}
const hits=records.filter(r=>w>=Number(r.min)&&w<=Number(r.max)&&Number(r.gsm)===g&&norm(r.type)===t);
if(hits.length===1){const r=hits[0];showResult(`Vòng dệt phù hợp<span class="big">${r.ring} mm</span>Khoảng khổ áp dụng: ${r.min}–${r.max} mm<br>Định lượng: ${r.gsm} g/m²<br>Loại manh: ${r.type}`,"success");}
else if(hits.length>1){showResult(`Tìm thấy ${hits.length} dòng dữ liệu phù hợp. Cần quản lý kiểm tra dữ liệu bị trùng hoặc chồng lấn.`,"error");}
else{showResult("Không tìm thấy thông số phù hợp trong dữ liệu hiện có.","error");}}
$("search").addEventListener("click",search);
$("adminOpen").onclick=()=>{$("admin").classList.remove("hidden");$("admin").scrollIntoView({behavior:"smooth"});};
$("closeAdmin").onclick=()=> $("admin").classList.add("hidden");
$("loginBtn").onclick=()=>{if($("password").value===localStorage.getItem("vd_admin_password")||(!localStorage.getItem("vd_admin_password")&&$("password").value===DEFAULT_PASSWORD)){$("login").classList.add("hidden");$("manager").classList.remove("hidden");}else alert("Mật khẩu không đúng.");};
$("logout").onclick=()=>{$("manager").classList.add("hidden");$("login").classList.remove("hidden");$("password").value="";};
function validate(list){if(!list.length)return "File không có dữ liệu ở cột A:E.";for(let i=0;i<list.length;i++){let r=list[i];if(!Number.isFinite(+r.min)||!Number.isFinite(+r.max)||!Number.isFinite(+r.gsm)||!Number.isFinite(+r.ring)||+r.min>+r.max||!["caro","jumbo"].includes(norm(r.type)))return `Dòng dữ liệu ${i+2} không hợp lệ. Kiểm tra cột A:E và loại manh Caro/Jumbo.`;}
for(let i=0;i<list.length;i++)for(let j=i+1;j<list.length;j++){let a=list[i],b=list[j];if(+a.gsm===+b.gsm&&norm(a.type)===norm(b.type)&&Math.max(+a.min,+b.min)<=Math.min(+a.max,+b.max)&&+a.ring!==+b.ring)return `Cảnh báo: dòng ${i+2} và ${j+2} có khoảng khổ chồng lấn nhưng vòng dệt khác nhau.`;}return "";}
$("importBtn").onclick=async()=>{const f=$("excelFile").files[0];if(!f){$("importStatus").textContent="Vui lòng chọn file Excel.";return;}if(!window.XLSX){$("importStatus").textContent="Chưa tải được bộ đọc Excel. Hãy kết nối Internet một lần rồi mở lại ứng dụng.";return;}
try{const buf=await f.arrayBuffer(),book=XLSX.read(buf,{type:"array"});const sheet=book.Sheets["Du lieu"]||book.Sheets[book.SheetNames[0]];const raw=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null});let list=[];for(let i=1;i<raw.length;i++){const a=raw[i]||[];if(a.slice(0,5).every(v=>v===null||v===""))continue;if(a.slice(0,5).some(v=>v===null||v===""))throw Error(`Dòng ${i+1}: thiếu một trong 5 trường A:E.`);list.push({min:Number(a[0]),max:Number(a[1]),gsm:Number(a[2]),type:(norm(a[3])==="caro"?"Caro":"Jumbo"),ring:Number(a[4])});}
const err=validate(list);if(err)throw Error(err);localStorage.setItem("vd_records",JSON.stringify(list));records=list;setCount();$("importStatus").className="result success";$("importStatus").textContent=`Cập nhật thành công ${list.length} dòng. Dữ liệu cũ trên thiết bị này đã được thay thế.`;showResult("Dữ liệu đã được cập nhật. Bạn có thể tra cứu ngay.","success");
}catch(e){$("importStatus").className="result error";$("importStatus").textContent="Không cập nhật: "+e.message;}};
if("serviceWorker" in navigator)window.addEventListener("load",()=>navigator.serviceWorker.register("./sw.js").catch(()=>{}));
loadData();$("net").textContent=navigator.onLine?"Có kết nối":"Ngoại tuyến";window.addEventListener("online",()=>$("net").textContent="Có kết nối");window.addEventListener("offline",()=>$("net").textContent="Ngoại tuyến");
