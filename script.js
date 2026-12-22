const $ = id => document.getElementById(id);
let workbook = null, headers = [], allRows = [], filteredRows = [], currentPage = 1;
let activeFileName = "data";

const fileInput = $("fileInput"), dropZone = $("dropZone");
fileInput.addEventListener("change", e => { if(e.target.files[0]) loadFile(e.target.files[0]); });
["dragenter","dragover"].forEach(evt => dropZone.addEventListener(evt,e=>{e.preventDefault();dropZone.classList.add("dragover");}));
["dragleave","drop"].forEach(evt => dropZone.addEventListener(evt,e=>{e.preventDefault();dropZone.classList.remove("dragover");}));
dropZone.addEventListener("drop", e => { const f=e.dataTransfer.files[0]; if(f) loadFile(f); });
$("sheetSelect").addEventListener("change",()=>loadSheet($("sheetSelect").value));
$("globalSearch").addEventListener("input",applyFilters);
$("resetFilters").addEventListener("click",()=>{ $("globalSearch").value=""; document.querySelectorAll(".filter-input").forEach(x=>x.value=""); applyFilters(); });
$("pageSize").addEventListener("change",()=>{currentPage=1;renderTable();});
$("prevPage").addEventListener("click",()=>{if(currentPage>1){currentPage--;renderTable();}});
$("nextPage").addEventListener("click",()=>{const pages=Math.max(1,Math.ceil(filteredRows.length/Number($("pageSize").value)));if(currentPage<pages){currentPage++;renderTable();}});
$("summaryColumn").addEventListener("change",updateSummary);
$("summaryType").addEventListener("change",updateSummary);
$("exportBtn").addEventListener("click",exportExcel);
$("exportCsvBtn").addEventListener("click",exportCSV);
$("clearBtn").addEventListener("click",clearAll);

function setStatus(msg,isError=false){$("status").textContent=msg;$("status").style.color=isError?"#c0392b":"#315fe8";}
function loadFile(file){
  const ext=file.name.split(".").pop().toLowerCase();
  if(!["xlsx","xls","csv"].includes(ext)){setStatus("Please choose an .xlsx, .xls or .csv file.",true);return;}
  if(typeof XLSX==="undefined"){setStatus("Excel library could not load. Check your internet connection and refresh.",true);return;}
  activeFileName=file.name.replace(/\.[^.]+$/,"");
  $("fileName").textContent=file.name;
  setStatus("Reading workbook...");
  const reader=new FileReader();
  reader.onload=e=>{
    try{
      workbook=XLSX.read(e.target.result,{type:"array",cellDates:true});
      const names=workbook.SheetNames;
      $("sheetSelect").innerHTML=names.map((n,i)=>`<option value="${escapeAttr(n)}">${escapeHTML(n)}</option>`).join("");
      $("sheetSelect").disabled=names.length===0;
      $("clearBtn").disabled=false;
      if(names.length)loadSheet(names[0]);
    }catch(err){setStatus("Could not read this file: "+err.message,true);}
  };
  reader.onerror=()=>setStatus("File could not be read.",true);
  reader.readAsArrayBuffer(file);
}
function loadSheet(name){
  const ws=workbook?.Sheets[name];if(!ws)return;
  const matrix=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:false});
  if(!matrix.length){setStatus("This worksheet is empty.",true);return;}
  let headerIndex=matrix.findIndex(row=>row.some(v=>String(v).trim()!==""));
  if(headerIndex<0){setStatus("No data found in this worksheet.",true);return;}
  headers=matrix[headerIndex].map((h,i)=>String(h).trim()||`Column ${i+1}`);
  const used=new Map();headers=headers.map(h=>{let n=used.get(h)||0;used.set(h,n+1);return n?`${h} (${n+1})`:h;});
  allRows=matrix.slice(headerIndex+1).filter(row=>row.some(v=>String(v).trim()!=="")).map(row=>headers.map((_,i)=>row[i]??""));
  $("workspace").classList.remove("hidden");
  $("totalRows").textContent=allRows.length.toLocaleString();
  $("totalCols").textContent=headers.length.toLocaleString();
  buildFilters();buildSummaryColumns();applyFilters();
  setStatus(`Loaded "${name}" successfully.`);
}
function buildFilters(){
  $("filters").innerHTML=headers.map((h,i)=>`<div class="filter-field"><label for="filter-${i}">${escapeHTML(h)}</label><input class="filter-input" id="filter-${i}" data-col="${i}" placeholder="Filter ${escapeAttr(h)}"></div>`).join("");
  document.querySelectorAll(".filter-input").forEach(el=>el.addEventListener("input",applyFilters));
}
function buildSummaryColumns(){
  const numeric=headers.map((h,i)=>({h,i})).filter(({i})=>allRows.some(r=>toNumber(r[i])!==null));
  const list=numeric.length?numeric:headers.map((h,i)=>({h,i}));
  $("summaryColumn").innerHTML=list.map(x=>`<option value="${x.i}">${escapeHTML(x.h)}</option>`).join("");
  updateSummary();
}
function applyFilters(){
  if(!headers.length)return;
  const query=$("globalSearch").value.trim().toLocaleLowerCase();
  const filters=[...document.querySelectorAll(".filter-input")].map(el=>({col:Number(el.dataset.col),value:el.value.trim().toLocaleLowerCase()})).filter(x=>x.value);
  filteredRows=allRows.filter(row=>{
    const globalMatch=!query||row.some(v=>String(v).toLocaleLowerCase().includes(query));
    const columnMatch=filters.every(f=>String(row[f.col]??"").toLocaleLowerCase().includes(f.value));
    return globalMatch&&columnMatch;
  });
  currentPage=1;
  $("matchingRows").textContent=filteredRows.length.toLocaleString();
  $("filterCount").textContent=filters.length?`${filters.length} column filter(s) active`:"No column filters applied";
  updateSummary();renderTable();
}
function updateSummary(){
  if(!headers.length)return;
  const col=Number($("summaryColumn").value||0),type=$("summaryType").value;
  const nums=filteredRows.map(r=>toNumber(r[col])).filter(v=>v!==null);
  let result=0;
  if(type==="count")result=nums.length;
  if(type==="sum")result=nums.reduce((a,b)=>a+b,0);
  if(type==="average")result=nums.length?nums.reduce((a,b)=>a+b,0)/nums.length:0;
  if(type==="min")result=nums.length?Math.min(...nums):0;
  if(type==="max")result=nums.length?Math.max(...nums):0;
  $("summaryLabel").textContent=`${$("summaryType").selectedOptions[0].text} · ${headers[col]||""}`;
  $("summaryValue").textContent=Number(result).toLocaleString(undefined,{maximumFractionDigits:2});
}
function renderTable(){
  const size=Number($("pageSize").value),pages=Math.max(1,Math.ceil(filteredRows.length/size));
  if(currentPage>pages)currentPage=pages;
  const start=(currentPage-1)*size,rows=filteredRows.slice(start,start+size);
  $("dataTable").querySelector("thead").innerHTML=`<tr>${headers.map(h=>`<th>${escapeHTML(h)}</th>`).join("")}</tr>`;
  $("dataTable").querySelector("tbody").innerHTML=rows.length?rows.map(row=>`<tr>${headers.map((_,i)=>`<td title="${escapeAttr(row[i]??"")}">${escapeHTML(row[i]??"")}</td>`).join("")}</tr>`).join(""):`<tr><td colspan="${headers.length}" style="text-align:center;padding:30px;color:#718096">No matching records found.</td></tr>`;
  $("pageInfo").textContent=`Page ${currentPage} of ${pages}`;
  $("tableInfo").textContent=`Showing ${rows.length?start+1:0}–${start+rows.length} of ${filteredRows.length.toLocaleString()} matching records`;
  $("prevPage").disabled=currentPage<=1;$("nextPage").disabled=currentPage>=pages;
  $("exportBtn").disabled=filteredRows.length===0;$("exportCsvBtn").disabled=filteredRows.length===0;
}
function exportExcel(){
  if(!filteredRows.length)return;
  const data=[headers,...filteredRows];
  const ws=XLSX.utils.aoa_to_sheet(data),wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,"Filtered Data");
  XLSX.writeFile(wb,`${activeFileName}_filtered.xlsx`);
}
function exportCSV(){
  if(!filteredRows.length)return;
  const csv=XLSX.utils.sheet_to_csv(XLSX.utils.aoa_to_sheet([headers,...filteredRows]));
  const blob=new Blob(["\ufeff"+csv],{type:"text/csv;charset=utf-8;"});
  const url=URL.createObjectURL(blob),a=document.createElement("a");
  a.href=url;a.download=`${activeFileName}_filtered.csv`;a.click();URL.revokeObjectURL(url);
}
function clearAll(){
  workbook=null;headers=[];allRows=[];filteredRows=[];currentPage=1;
  $("workspace").classList.add("hidden");$("fileInput").value="";$("fileName").textContent="No file selected";
  $("sheetSelect").innerHTML="<option>Upload a workbook first</option>";$("sheetSelect").disabled=true;$("clearBtn").disabled=true;
  setStatus("Upload a file to get started.");
}
function toNumber(value){
  if(value===null||value===undefined||String(value).trim()==="")return null;
  if(typeof value==="number"&&Number.isFinite(value))return value;
  const cleaned=String(value).replace(/[₹$€£,\s]/g,"").replace(/^\((.*)\)$/,"-$1");
  if(!cleaned||!/^[-+]?\d*\.?\d+$/.test(cleaned))return null;
  const n=Number(cleaned);return Number.isFinite(n)?n:null;
}
function escapeHTML(v){return String(v).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function escapeAttr(v){return escapeHTML(v);}
