const XLSX = window.XLSX;

let masterWorkbook=null, recordsWorkbook=null, masterEmployees=new Map(), resultRows=[], resultHeaders=[], employeeAllRows=new Map(), masterHeaders=[];
let currentPage=1, pageSize=30;
const $=id=>document.getElementById(id);

const excludedDatesSelected=new Set();
function formatDateForDisplay(iso){
 const m=String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
 return m?`${m[3]}-${m[2]}-${m[1]}`:iso;
}
function renderExcludedDateList(){
 const values=[...excludedDatesSelected].sort();
 $("excludeDates").value=values.join(",");
 $("excludedDateList").innerHTML=values.length
  ? values.map(d=>`<div style="display:flex;justify-content:space-between;gap:10px;padding:4px 0;border-bottom:1px solid #eee"><span>${formatDateForDisplay(d)}</span><button type="button" class="secondary" data-remove-exclude="${d}" style="padding:3px 8px">Remove</button></div>`).join("")
  : "No dates selected";
 $("excludedDateList").querySelectorAll("[data-remove-exclude]").forEach(btn=>{
  btn.addEventListener("click",()=>{excludedDatesSelected.delete(btn.dataset.removeExclude);renderExcludedDateList();});
 });
}
$("addExcludeDateBtn").addEventListener("click",()=>{
 const date=$("excludeDatePicker").value;
 if(!date){alert("Select a date first.");return;}
 excludedDatesSelected.add(date);
 renderExcludedDateList();
});
$("clearExcludeDatesBtn").addEventListener("click",()=>{
 excludedDatesSelected.clear();
 renderExcludedDateList();
});
$("excludeDatePicker").addEventListener("change",()=>{
});
const howToGuide = `<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>How to Use - Late Attendance Finder</title><style>
*{box-sizing:border-box}body{margin:0;background:#f3f6fb;color:#172033;font:15px Arial,sans-serif;line-height:1.65}.wrap{width:100%;max-width:1000px;min-width:0;margin:12px auto;padding:clamp(16px,3vw,32px);background:#fff;border:1px solid #e3e9f2;border-radius:18px;box-shadow:0 12px 40px #172b4d12;overflow:hidden}h1,h2,h3{color:#172b4d}h1{margin-top:0;font-size:30px}h2{margin-top:30px;border-bottom:1px solid #e5eaf1;padding-bottom:8px}.intro{color:#58677e}.tag{display:inline-block;background:#edf3ff;color:#214da7;padding:3px 9px;border-radius:6px;font-weight:bold}.note{background:#fff8e9;border:1px solid #f2dfb7;padding:12px 15px;border-radius:9px}.good{background:#effaf4;border:1px solid #ccebd8;padding:12px 15px;border-radius:9px}table{width:100%;max-width:100%;min-width:0;table-layout:fixed;border-collapse:collapse;margin:12px 0}th,td{min-width:0;max-width:100%;white-space:normal;overflow-wrap:anywhere;word-break:break-word;padding:10px;border:1px solid #dfe6ef;text-align:left}th{background:#1b2d4c;color:#fff}li{margin:5px 0}.top{display:flex;justify-content:space-between;gap:15px;align-items:center;margin-bottom:18px}.top button{padding:9px 14px;border:1px solid #cbd6e5;background:#fff;border-radius:8px;cursor:pointer}@media(max-width:650px){.wrap{margin:0 auto;padding:16px}.top{align-items:flex-start;flex-direction:column}table{font-size:12px}th,td{padding:7px 6px}}
button:disabled{opacity:.45;cursor:not-allowed;transform:none;box-shadow:none}

#noPunchDateFilter{width:100%;box-sizing:border-box;margin:10px 0 6px!important;padding:9px 12px!important;border-radius:9px!important}
#noPunchDateFilter summary{font-size:12px!important;line-height:1.3;white-space:normal}
#noPunchDateFilter[open] summary{margin-bottom:10px}
#downloadBtn,#authorityBtn,#masterOrderBtn,#noPunchMasterOrderBtn{min-height:42px;padding:10px 14px;font-size:13px}
@media(max-width:760px){#noPunchDateFilter{padding:8px 10px!important}}

</style></head><body><main class="wrap"><div class="top"><div><h1>Late Attendance Finder – User Guide</h1><div class="intro">Detailed instructions for preparing files, processing attendance and downloading reports.</div></div></div>
<h2>1. Prepare the Master Sheet</h2><p>Upload the employee master workbook. The tool reads the first worksheet and matches employee IDs against the employee sections in the Records Sheet.</p><table><tr><th>Column</th><th>Requirement</th><th>Purpose</th></tr><tr><td><b>Employee ID / Employee Code / Emp ID</b></td><td><span class="tag">Required</span></td><td>Unique employee identifier used to match attendance records.</td></tr><tr><td><b>No. of Working Days</b></td><td><span class="tag">Required</span></td><td>Enter 5 or 6. 5-day employees have Saturday and Sunday as weekly offs; 6-day employees have Sunday as weekly off.</td></tr><tr><td>Employee Name</td><td>Recommended</td><td>Used to label employee reports and worksheets.</td></tr><tr><td>Work Place</td><td>Optional</td><td>Retained in the master-sheet export.</td></tr><tr><td>Reporting Authority</td><td>Recommended for authority report</td><td>Groups employees into reporting-authority worksheets.</td></tr></table><div class="note"><b>Important:</b> Keep one employee per row, use a consistent employee ID, and ensure the column headers are in the first worksheet's header row. The Employee ID and No. of Working Days columns must be present.</div>
<h2>2. Prepare the Records Sheet</h2><p>The Records Sheet is expected to contain repeated employee attendance sections. Each employee section must have an employee code near the top and a header row containing the attendance columns.</p><table><tr><th>Column / Field</th><th>Requirement</th><th>Purpose</th></tr><tr><td><b>Emp Code / Employee Code</b></td><td>Required</td><td>Identifies the employee. The code should be located in the section metadata above its InTime header. If not detected there, the tool checks Column C above the header.</td></tr><tr><td><b>Att. Date</b></td><td>Required for date-based reports</td><td>Attendance date used for date filtering, weekly-off checks and NP/NOP dates.</td></tr><tr><td><b>InTime</b></td><td>Required header</td><td>Arrival punch used for late calculation and identifying missing punches.</td></tr><tr><td><b>OutTime</b></td><td>Required header</td><td>Exit punch used with InTime to calculate punch duration and identify missing out punches.</td></tr></table><p>Keep the header labels as <b>Att. Date</b>, <b>InTime</b>, and <b>OutTime</b> (spacing variants of InTime/OutTime are recognized). Each employee section should have its own header row. Do not put a total-duration row inside the attendance detail rows; the processor stops at that total line.</p>
<h2>3. Upload and process</h2><ol><li><b>Upload Master Sheet:</b> Choose the Excel/CSV master workbook. The tool reads the first worksheet and checks the required Employee ID and No. of Working Days columns.</li><li><b>Upload Records Sheet:</b> Choose the attendance workbook and select the correct worksheet. The tool detects employee sections containing an InTime header.</li><li><b>Find Late Arrivals:</b> Click the button to match employee codes, read attendance dates and punches, apply the fixed 09:21 AM to 11:59 AM filter, and respect each employee's weekly offs.</li><li><b>Exclude dates if needed:</b> Use Exclude Dates from NP / NOP Calculation to ignore selected dates in missing-punch calculations. Use Clear Dates to remove all exclusions.</li></ol>
<h2>4. Attendance calculation rules</h2><ul><li><b>9:00 AM arrival:</b> OutTime before 12:00 PM = full-day NP; 12:00 PM through 4:59 PM = half-day NP; 5:00 PM or later = Present.</li><li><b>Actual Time:</b> fixed at 9:00 AM for every employee.</li><li><b>Late By:</b> arrival time minus 9:00 AM for records between 09:21 AM and 11:59 AM.</li><li><b>Working days:</b> 5-day employees – Monday to Friday; 6-day employees – Monday to Saturday.</li><li><b>Weekly offs:</b> are not counted for late hours or NP/NOP.</li><li><b>Total Hours Late:</b> accumulated Late By time on eligible working days.</li><li><b>Total Days Deduction:</b> Total Hours Late divided by 4, rounded down to a whole number.</li><li><b>Reporting Authority export:</b> includes an employee only when accumulated late time is at least 4 hours.</li></ul>
<h2>5. NP / NOP rules in this file</h2><table><tr><th>Attendance punches</th><th>Result</th></tr><tr><td>InTime and OutTime both missing</td><td>Full-day NP</td></tr><tr><td>InTime present; OutTime missing</td><td>NOP</td></tr><tr><td>Both punches present; duration below 6 hours</td><td>Half-day NP, displayed like <b>11(0.5)Nov</b></td></tr><tr><td>InTime missing; OutTime present</td><td>No status is assigned by the current rule</td></tr><tr><td>Both punches present; duration 6 hours or more</td><td>No NP/NOP entry</td></tr></table><p>NP/NOP is calculated only on scheduled working days and respects the selected excluded dates.</p>
<h2>6. No Punch date-range filter</h2><ul><li>Expand <b>No Punch Date Filter (optional)</b> above the No Punches download button.</li><li>Select a <b>From date</b> to include NP/NOP entries on or after that date.</li><li>Optionally select a <b>To date</b> to set the end of the range.</li><li>If both dates are blank, the complete available NP/NOP data is used.</li><li>Use <b>Clear Date Filter</b> to return to the full date range.</li></ul><div class="note">The date range applies to the No Punches section in employee-wise Excel sheets and to the separate No Punches in Master Sheet Order export. Excluded dates and weekly-off rules continue to apply.</div>
<h2>7. Download options</h2><ul><li><b>Download Employee Sheets (Excel):</b> creates employee-wise worksheets with late arrivals, total late hours, deduction, NP/NOP dates and other punches.</li><li><b>Download Late Comings by Reporting Authority:</b> creates one worksheet per reporting authority and includes only employees with at least 4 accumulated late hours.</li><li><b>Download Master Sheet + Total Deductions:</b> exports the master sheet with a Total Deductions column, preserving the master employee order.</li><li><b>Download No Punches in Master Sheet Order:</b> exports NP/NOP dates in master-sheet order, applying the date-range filter, excluded dates and weekly-off rules.</li></ul><div class="good"><b>Before processing:</b> Confirm that Employee IDs match in both workbooks, the Master Sheet has the two required columns, and every attendance section has the required date, InTime and OutTime headers.</div>
</main></body></html>`;
$("howToUseBtn").addEventListener("click",()=>{
 const parser=new DOMParser();
 const guideDoc=parser.parseFromString(howToGuide,"text/html");
 const guideMain=guideDoc.querySelector("main.wrap");
 // The internal page already renders the guide title and subtitle in its header.
 // Remove the duplicate title block from the guide body before inserting it.
 const duplicateGuideHeader=guideMain?.querySelector(":scope > .top");
 if(duplicateGuideHeader)duplicateGuideHeader.remove();
 const guideStyle=guideDoc.querySelector("style");
 if(guideStyle&&!document.getElementById("guidePageStyles")){
  const st=document.createElement("style");st.id="guidePageStyles";st.textContent=guideStyle.textContent;document.head.appendChild(st);
 }
 const guideFix=document.createElement("style");
 guideFix.textContent="#guideInternalPage{width:100vw!important;max-width:100vw!important;overflow-x:hidden!important}#guideInternalPage .wrap{width:100%!important;max-width:1000px!important;min-width:0!important;overflow:hidden!important}#guideInternalPage table{width:100%!important;max-width:100%!important;min-width:0!important;table-layout:fixed!important}#guideInternalPage th,#guideInternalPage td{min-width:0!important;max-width:100%!important;white-space:normal!important;overflow-wrap:anywhere!important;word-break:break-word!important}";
 document.head.appendChild(guideFix);
 let page=document.getElementById("guideInternalPage");
 if(!page){
  page=document.createElement("section");page.id="guideInternalPage";
  page.style.cssText="position:fixed;inset:0;z-index:10000;width:100vw;max-width:100vw;height:100vh;overflow-y:auto;overflow-x:hidden;box-sizing:border-box;background:#f3f6fb;padding:clamp(10px,3vw,24px);";
  document.body.appendChild(page);
 }
 page.innerHTML=`<main class="wrap" style="display:block;width:100%;max-width:1000px;min-width:0;box-sizing:border-box;margin:12px auto;padding:clamp(16px,3vw,32px);background:#fff;border:1px solid #e3e9f2;border-radius:18px;box-shadow:0 12px 40px #172b4d12;overflow:hidden"><div style="display:flex;justify-content:space-between;align-items:center;gap:15px;margin-bottom:18px"><div><h1>Late Attendance Finder – User Guide</h1><div class="intro">Detailed instructions for preparing files, processing attendance and downloading reports.</div></div><button type="button" class="secondary" id="backToAttendanceBtn">Back to Attendance</button></div>${guideMain.innerHTML}</main>`;
 document.getElementById("backToAttendanceBtn").addEventListener("click",()=>page.remove());
 window.scrollTo({top:0,behavior:"smooth"});
});

$("masterFile").addEventListener("change",loadMaster);
$("recordsFile").addEventListener("change",loadRecords);
$("recordSheet").addEventListener("change",populateTimeColumns);
$("searchBtn").addEventListener("click",runSearch);
$("downloadBtn").addEventListener("click",downloadResults);
$("authorityBtn").addEventListener("click",downloadAuthorityLateComings);
$("masterOrderBtn").addEventListener("click",downloadMasterOrderLateComings);
$("prevPageBtn").addEventListener("click",()=>{if(currentPage>1){currentPage--;renderResults(Number($("matchedCount").textContent)||0);}});
$("nextPageBtn").addEventListener("click",()=>{const maxPage=Math.max(1,Math.ceil(resultRows.length/pageSize));if(currentPage<maxPage){currentPage++;renderResults(Number($("matchedCount").textContent)||0);}});
$("pageSize").addEventListener("change",()=>{pageSize=Number($("pageSize").value)||30;currentPage=1;renderResults(Number($("matchedCount").textContent)||0);});
$("noPunchMasterOrderBtn").addEventListener("click",downloadNoPunchesMasterOrder);
$("clearNoPunchDateFilter").addEventListener("click",()=>{
 $("noPunchFromDate").value="";
 $("noPunchToDate").value="";
});

async function loadMaster(e){
 const file=e.target.files[0]; if(!file)return;
 try{
  masterWorkbook=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:true});
  const ws=masterWorkbook.Sheets[masterWorkbook.SheetNames[0]];
  const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:true});
  if(!rows.length)throw Error("Master Sheet is empty.");

  const hr=findHeaderRow(rows,["employee id","emp id","emp code","employee code","employee name","name","work place","workplace"]);
  const headers=(rows[hr]||[]).map(x=>String(x??"").trim());
   masterHeaders=headers.slice();
  const idCol=findHeaderIndex(headers,["employee code","employee id","emp id","emp code"]);
  const nameCol=findHeaderIndex(headers,["employee names","employee name","emp name","employee full name","name","employee"]);
  const placeCol=findHeaderIndex(headers,["work place","workplace","work location","location","site"]);
  const workingDaysCol=findHeaderIndex(headers,["no of working days","no. of working days","no of working days","number of working days","working days"]);
   const authorityCol=findHeaderIndex(headers,["reporting authority","reporting manager","reporting to","authority","manager"]);
  if(idCol<0)throw Error("Employee ID column was not found in the Master Sheet.");
  if(workingDaysCol<0)throw Error('The "No. of Working Days" column was not found in the Master Sheet.');

  masterEmployees.clear();
  for(let r=hr+1;r<rows.length;r++){
   const row=rows[r], id=normalizeId(row[idCol]);
   if(!id)continue;
   masterEmployees.set(id,{
    employeeId:String(row[idCol]??"").trim(),
    employeeName:nameCol>=0?String(row[nameCol]??"").trim():"",
    workplace:placeCol>=0?String(row[placeCol]??"").trim():"",
    workingDays:Number(String(row[workingDaysCol]??"").trim())===5 ? 5 : 6,
     reportingAuthority:authorityCol>=0?String(row[authorityCol]??"").trim():"",
     originalMasterRow:row.slice()
   });
  }
  $("masterCount").textContent=masterEmployees.size;
  setStatus(`Master loaded successfully. ${masterEmployees.size} employee IDs found.`,"success");
 }catch(err){setStatus("Master error: "+err.message,"warning")}
}

async function loadRecords(e){
 const file=e.target.files[0]; if(!file)return;
 try{
  recordsWorkbook=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:true});
  $("recordSheet").innerHTML="";
  recordsWorkbook.SheetNames.forEach(name=>{
   const o=document.createElement("option");o.value=name;o.textContent=name;$("recordSheet").appendChild(o);
  });
  populateTimeColumns();
  setStatus("Records file loaded. Column C will be used as Employee ID.","success");
 }catch(err){setStatus("Records error: "+err.message,"warning")}
}

function populateTimeColumns(){
 if(!recordsWorkbook)return;
 const ws=recordsWorkbook.Sheets[$("recordSheet").value||recordsWorkbook.SheetNames[0]];
 const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:true});
 $("timeColumn").innerHTML="";
 if(!rows.length)return;

 // This report contains repeated employee sections.
 // Each section has its own header row containing "InTime".
 const headerRows=findAllInTimeHeaderRows(rows);

 if(!headerRows.length){
  const o=document.createElement("option");
  o.textContent="No InTime header found";
  o.value="";
  $("timeColumn").appendChild(o);
  return;
 }

 // Show the actual InTime column(s) found in the report.
 const seen=new Set();
 headerRows.forEach(hr=>{
  const row=rows[hr];
  row.forEach((h,i)=>{
   if(normalizeHeader(h)==="intime" || normalizeHeader(h)==="in time"){
    const key=String(i);
    if(seen.has(key))return;
    seen.add(key);
    const o=document.createElement("option");
    o.value=key;
    o.textContent=`${columnLetter(i)} - InTime`;
    $("timeColumn").appendChild(o);
   }
  });
 });

 if(!$("timeColumn").value && $("timeColumn").options.length){
  $("timeColumn").selectedIndex=0;
 }

 showDiagnostics(
  `Detected ${headerRows.length} employee section(s) with an "InTime" header.\n` +
  `The search will process each section separately.`
 );
}
function punchDateKey(date){
 const d=toDateForSort(date);
 if(!d)return "";
 return String(d.getFullYear())+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
}
function addPunchDays(date,days){
 const d=toDateForSort(date);if(!d)return null;d.setDate(d.getDate()+days);return d;
}
function parsePunchRecordEvents(raw){
 const events=[];const text=String(raw??"");
 const re=/(\d{1,2}:\d{2})(?::\d{2})?\s*:\s*(in|out)\s*\(([^)]*)\)/gi;let match;
 while((match=re.exec(text))!==null){
  const minutes=parseExcelTime(match[1]);if(minutes===null)continue;
  const direction=String(match[2]).toUpperCase(),label=String(match[3]||"").trim();
  if(direction==="OUT" && /\bSE\b/i.test(label))continue;
  events.push({minutes,direction,label});
 }return events;
}
function classifyPunchShift(minutes){
 if(minutes>=18*60+30)return "NIGHT";
 if(minutes>=14*60)return "AFTERNOON";
 if(minutes>=9*60+20)return "PRODUCTION";
 if(minutes>=7*60)return "GENERAL";
 if(minutes>=5*60)return "MORNING";
 return "OVERNIGHT";
}
function getPunchShiftEndMinutes(shift){
 if(shift==="MORNING")return 15*60+30;
 if(shift==="AFTERNOON")return 22*60+30;
 if(shift==="NIGHT"||shift==="OVERNIGHT")return 2*60+30;
 return 18*60+30;
}
function getPunchShiftDisplayLabel(shift){
 const labels={
  MORNING:"MRNG",
  GENERAL:"GS",
  PRODUCTION:"PRODUCTION",
  AFTERNOON:"AFTERNOON",
  NIGHT:"NS",
  OVERNIGHT:"UNCONFIRMED",
  UNCONFIRMED:"UNCONFIRMED"
 };
 return labels[shift]||"";
}
function applyPunchBasedAttendance(){
 for(const [employeeId,rows] of employeeAllRows.entries()){
  const rowByDate=new Map(),events=[];
  const orderedRows=rows.slice().sort((a,b)=>{const da=toDateForSort(a._date),db=toDateForSort(b._date);return (da?da.getTime():0)-(db?db.getTime():0);});
  for(const row of orderedRows){
   const rowDate=toDateForSort(row._date);if(!rowDate)continue;
   rowByDate.set(punchDateKey(rowDate),row);
   let dayOffset=0,previousMinutes=null;
   for(const event of parsePunchRecordEvents(row._punchRecords)){
    const standardMidnightRollover=previousMinutes!==null && previousMinutes-event.minutes>=6*60;
    // A morning-shift employee can leave at 02:30 AM the following day.
    // Treat 05:00–09:00 followed by 00:00–02:30 as a next-day punch as well.
    const earlyMorningShiftRollover=previousMinutes!==null &&
     previousMinutes>=5*60 && previousMinutes<=9*60 &&
     event.minutes<=2*60+30 && previousMinutes>event.minutes;
    if(standardMidnightRollover||earlyMorningShiftRollover)dayOffset++;
    const actualDate=addPunchDays(rowDate,dayOffset);if(!actualDate)continue;
    events.push({date:actualDate,dateKey:punchDateKey(actualDate),minutes:event.minutes,direction:event.direction,label:event.label});
    previousMinutes=event.minutes;
   }
  }
  const uniqueEvents=new Map();
  for(const event of events){const key=[event.dateKey,event.minutes,event.direction,event.label.toLowerCase()].join("|");if(!uniqueEvents.has(key))uniqueEvents.set(key,event);}
  const chronological=[...uniqueEvents.values()].sort((a,b)=>{const da=toDateForSort(a.date),db=toDateForSort(b.date);return (da.getTime()+a.minutes*60000)-(db.getTime()+b.minutes*60000);});
  // Pre-identify every early-morning OUT that closes a previous date's IN.
  // This is done before per-date classification so results do not depend on row iteration order.
  const consumedOvernightOutKeys=new Set();
  for(let i=0;i<chronological.length;i++){
   const startEvent=chronological[i];
   if(startEvent.direction!=="IN")continue;
   const nextDate=addPunchDays(startEvent.date,1);
   const nextDateKey=nextDate?punchDateKey(nextDate):"";
   for(let j=i+1;j<chronological.length;j++){
    const candidate=chronological[j];
    if(candidate.dateKey===startEvent.dateKey)continue;
    if(candidate.dateKey!==nextDateKey)break;
    if(candidate.minutes>7*60)break;
    if(candidate.direction==="IN")break;
    if(candidate.direction==="OUT"){
     consumedOvernightOutKeys.add([candidate.dateKey,candidate.minutes,candidate.direction,candidate.label.toLowerCase()].join("|"));
    }
   }
  }
  for(const [dateKey,row] of rowByDate.entries()){
   const dayEvents=chronological.filter(e=>e.dateKey===dateKey);
   const inEvents=dayEvents.filter(e=>e.direction==="IN").sort((a,b)=>a.minutes-b.minutes);
   if(!inEvents.length){
    const outEvents=dayEvents.filter(e=>e.direction==="OUT");
    const allOutsClosePreviousShift=outEvents.length>0&&outEvents.every(e=>
     consumedOvernightOutKeys.has([e.dateKey,e.minutes,e.direction,e.label.toLowerCase()].join("|"))
    );
    // If this date's OUTs have already closed a previous date's shift,
    // do not create a second NOP/NP entry for the same attendance.
    row._punchStatus=allOutsClosePreviousShift?"SHIFT_OUT_ONLY":(outEvents.length?"OUT_ONLY":"NP");
    row._shiftDetected="";row._punchInTime="";
    row._punchOutTime=outEvents.length?formatTime(outEvents[outEvents.length-1].minutes):"";
    row._punchOutNextDay=false;
    continue;
   }
   const firstIn=inEvents[0],shift=classifyPunchShift(firstIn.minutes),shiftEnd=getPunchShiftEndMinutes(shift);
   const nextDate=addPunchDays(row._date,1),nextDateKey=nextDate?punchDateKey(nextDate):"";
   const firstIndex=chronological.findIndex(e=>e.dateKey===dateKey&&e.minutes===firstIn.minutes&&e.direction==="IN");
   let finalOut=null,finalOutIndex=-1,lastInAfterFirst=null,lastInIndex=-1;
   for(let i=firstIndex+1;i<chronological.length;i++){
    const event=chronological[i],sameDay=event.dateKey===dateKey,nextDay=event.dateKey===nextDateKey;
    if(!sameDay&&!nextDay)break;
    // Accept a real overnight OUT through 07:00; DSRs may contain verified 06:52 exits.
    if(nextDay&&event.minutes>7*60)break;
    if(event.direction==="IN"&&nextDay)break;
    if(event.direction==="OUT"){finalOut=event;finalOutIndex=i;}
    if(event.direction==="IN"){lastInAfterFirst=event;lastInIndex=i;}
   }
   // A later IN after the last OUT is normally unmatched.
   // Reconcile a terminal gate-direction conflict only when the DSR summary
   // InTime matches the first Column P IN and its OutTime is the same minute as,
   // or up to 2 minutes after, the last same-day Column P IN. This covers gate
   // logs where the final swipe is labelled IN but the DSR's calculated OutTime
   // is corroborated by the immediately adjacent terminal event.
   const unmatchedInAfterOut=!!lastInAfterFirst&&lastInIndex>finalOutIndex;
   const summaryIn=parseExcelTime(row._inTime),summaryOut=parseExcelTime(row._outTime);
   const terminalGap=lastInAfterFirst?summaryOut-lastInAfterFirst.minutes:null;
   const summaryConfirmsTerminalOut=unmatchedInAfterOut &&
    lastInAfterFirst.dateKey===dateKey &&
    summaryIn!==null && summaryIn===firstIn.minutes &&
    summaryOut!==null && terminalGap>=0 && terminalGap<=2;
   const reconciledOut=summaryConfirmsTerminalOut
    ? {...lastInAfterFirst,minutes:summaryOut,direction:"OUT"} : null;
   const validOut=reconciledOut||(unmatchedInAfterOut?null:finalOut);
   // Mark a real next-calendar-day OUT as consumed by the previous date's shift.
   // This prevents the same OUT-only date from receiving its own NOP later.
   if(validOut&&validOut.direction==="OUT"&&validOut.dateKey!==dateKey){
    consumedOvernightOutKeys.add([validOut.dateKey,validOut.minutes,validOut.direction,validOut.label.toLowerCase()].join("|"));
   }
   // An evening IN alone is not sufficient proof of a Night shift.
   // Confirm it only when a real OUT appears after midnight; SE placeholders are excluded.
   const detectedShift=(shift==="NIGHT" && (!validOut || validOut.dateKey===dateKey))?"UNCONFIRMED":shift;
   row._punchStatus=validOut?"PRESENT":"NOP";
   row._shiftDetected=detectedShift;
   // Reflect the Column P-derived shift in the exported Shift field.
   // The 06:01 IN moved from the prior row by the midnight rollover is a new MRNG shift.
   if(Object.prototype.hasOwnProperty.call(row,"Shift")){
    const shiftLabel=getPunchShiftDisplayLabel(detectedShift);
    if(shiftLabel)row["Shift"]=shiftLabel;
   }
   row._shiftEndMinutes=detectedShift==="UNCONFIRMED"?null:shiftEnd;
   row._punchInTime=formatTime(firstIn.minutes);row._punchOutTime=validOut?formatTime(validOut.minutes):"";
   row._punchOutNextDay=validOut?validOut.dateKey!==dateKey:false;
  }
 }
}
function getPunchMissingCode(row,workplace){
 // Primary source for NP / NOP: the DSR InTime and OutTime columns.
 const actualIn=parseExcelTime(row._inTime);
 const actualOut=parseExcelTime(row._outTime);
 const hasIn=row._inTime!==null && row._inTime!==undefined &&
  String(row._inTime).trim()!=="" && actualIn!==null;
 const hasOut=row._outTime!==null && row._outTime!==undefined &&
  String(row._outTime).trim()!=="" && actualOut!==null;

 // When both DSR times are valid, use them directly for normal same-day pairs.
 // If OUT clock-time is earlier than IN, verify the overnight pairing in Column P:
 // an early OUT may belong to the previous day's shift, while the new IN remains NOP.
 if(hasIn&&hasOut){
  if(actualOut<actualIn){
   if(row._punchStatus==="NOP")return "NOP";
   if(row._punchStatus==="NP")return "NP";
   if(row._punchStatus==="OUT_ONLY")return "NOP";
   if(row._punchStatus==="SHIFT_OUT_ONLY")return "";
  }
  let workMinutes=actualOut-actualIn;
  if(workMinutes<0)workMinutes+=24*60;
  // Round recorded duration to the nearest whole hour before applying attendance bands.
  const roundedWorkHours=Math.round(workMinutes/60);
  // Rounded below 4 hours = full-day NP; rounded 4–6 hours inclusive = HALF-NP;
  // rounded above 6 hours = Present.
  if(roundedWorkHours<4)return "NP";
  if(roundedWorkHours<=6)return "HALF-NP";
  return "";
 }

 // If the DSR pair is incomplete or invalid, use Column P to verify attendance.
 // A genuine IN + matching OUT means attended; do not add NP / NOP.
 if(row._punchStatus==="PRESENT")return "";
 // A genuine IN without a matching OUT is NOP.
 if(row._punchStatus==="NOP")return "NOP";
 // This OUT has already closed the previous calendar day's shift; no second status.
 if(row._punchStatus==="SHIFT_OUT_ONLY")return "";
 // No genuine attendance punches in Column P is NP.
 if(row._punchStatus==="NP")return "NP";
 // An OUT-only event still proves a punch occurred, but the pair is incomplete.
 if(row._punchStatus==="OUT_ONLY")return "NOP";

 // Fallback only when Column P is unavailable or could not be parsed.
 if(hasIn)return "NOP";
 if(hasOut)return "NOP";
 return "NP";
}
function runSearch(){
 currentPage=1;
 if(!masterEmployees.size)return alert("Upload a valid Master Sheet first.");
 if(!recordsWorkbook)return alert("Upload the Records Sheet first.");

 const ws=recordsWorkbook.Sheets[$("recordSheet").value||recordsWorkbook.SheetNames[0]];
 const rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:true});
 if(!rows.length)return alert("Records Sheet is empty.");

 const headerRows=findAllInTimeHeaderRows(rows);
 if(!headerRows.length){
  showDiagnostics('No "InTime" header was found in the Records Sheet.',"warning");
  return;
 }

 const selectedTimeCol=Number($("timeColumn").value);
 const startTime=9*60+21;
 const endTime=11*60+59;

 resultRows=[];
 employeeAllRows=new Map();
 const matchedIds=new Set();
 let sections=0, matchedSections=0, dataRows=0, readableTimes=0, late=0;

 for(let s=0;s<headerRows.length;s++){
  const hr=headerRows[s];
  const nextHeader=headerRows[s+1] ?? rows.length;

  // Find the employee code in the lines immediately above this InTime header.
  const empInfo=findEmployeeInfoBeforeHeader(rows,hr);
  const empId=normalizeId(empInfo.employeeId);

  if(!empId)continue;
  sections++;

  // Match this employee section against the Master Sheet.
  if(!masterEmployees.has(empId))continue;
  matchedSections++;
  matchedIds.add(empId);

  const header=rows[hr]||[];
  const headers=header.map((x,i)=>String(x??"").trim()||`Column ${columnLetter(i)}`);

  // IMPORTANT: Every employee section can have its own column positions.
  // Always detect Att. Date / InTime / OutTime from THIS section's header.
  const inTimeCol=findHeaderIndex(headers,["intime","in time","in-time"]);
  const outTimeCol=findHeaderIndex(headers,["outtime","out time","out-time"]);
  const dateCol=findHeaderIndex(headers,["att. date","att date","attendance date","date"]);
  const punchRecordsCol=findHeaderIndex(headers,["punch records","punch record","punches"]);

  if(inTimeCol<0)continue;

  const emp=masterEmployees.get(empId);

  for(let r=hr+1;r<nextHeader;r++){
   const row=rows[r]||[];
   if(row.length===0)continue;

   // Stop if this is a total line inside a section.
   const joined=row.map(v=>String(v??"").trim()).join(" ").toLowerCase();
   if(joined.includes("total duration"))break;
   if(joined.includes("emp code"))break;

   const dateValue=(dateCol>=0 ? row[dateCol] : getAttendanceDateValue(row, header));
   const inValue=row[inTimeCol];
   const outValue=(outTimeCol>=0 ? row[outTimeCol] : "");
   const mins=parseExcelTime(inValue);

   // Keep rows that contain an attendance date even when a punch is missing.
   if((dateValue===null || dateValue===undefined || String(dateValue).trim()==="") &&
      (inValue===null || inValue===undefined || String(inValue).trim()==="") &&
      (outValue===null || outValue===undefined || String(outValue).trim()==="")) {
    continue;
   }

   if(mins!==null){
    dataRows++;
    readableTimes++;
   }

   const attendance={
    "Employee ID":emp.employeeId,
    "Employee Name":emp.employeeName || empInfo.employeeName,
    "Work Place":emp.workplace,
    "Arrival Time":mins===null ? "NP" : formatTime(mins),
    "_minutes":mins,
    "_date":dateValue,
    "_inTime":inValue,
    "_outTime":outValue,
    "_punchRecords":(punchRecordsCol>=0 ? row[punchRecordsCol] : (row[15]??""))
   };
   headers.forEach((h,i)=>attendance[h]=displayCellValue(row[i]));

   if(!employeeAllRows.has(empId))employeeAllRows.set(empId,[]);
   employeeAllRows.get(empId).push(attendance);

   // Late arrivals count only on scheduled working days:
   // 5-day employees: Mon-Fri; 6-day employees: Mon-Sat.
   // Weekly-off punches remain available under All Other Punches.
   const isWeeklyOff=isEmployeeWeeklyOff(dateValue, emp.workingDays);
   if(mins===null || mins<startTime || mins>endTime || isWeeklyOff)continue;

   late++;
   resultRows.push(attendance);
  }
 }

 applyPunchBasedAttendance();

 resultHeaders=["Employee ID","Employee Name","Work Place","Arrival Time",
   ...getUniqueHeadersFromResult(resultRows)];

 renderResults(matchedIds.size);

 let msg=
  `FILTER: 09:21 to 11:59 (inclusive)\n`+
  `InTime headers/sections detected: ${headerRows.length}\n`+
  `Employee sections with a code: ${sections}\n`+
  `Sections matching Master Sheet: ${matchedSections}\n`+
  `Attendance rows with readable InTime: ${readableTimes}\n`+
  `Late records: ${late}`;

 if(matchedSections===0){
  msg+=`\n\nNo employee section code matched the Master Sheet.`;
 }
 showDiagnostics(msg,late?"success":matchedSections?"warning":"warning");
}

function findAllInTimeHeaderRows(rows){
 const result=[];
 for(let r=0;r<rows.length;r++){
  const row=rows[r]||[];
  const hasInTime=row.some(v=>{
   const h=normalizeHeader(v);
   return h==="intime" || h==="in time";
  });
  if(hasInTime)result.push(r);
 }
 return result;
}

function findEmployeeInfoBeforeHeader(rows,headerRow){
 // Look backward through the section's metadata area.
 for(let r=headerRow-1;r>=Math.max(0,headerRow-8);r--){
  const row=rows[r]||[];
  for(let c=0;c<row.length;c++){
   const label=normalizeHeader(row[c]);
   if(label==="emp code" || label==="emp code:" || label==="employee code"){
    const value=findNextNonEmpty(row,c+1);
    if(value!==null){
     const name=findLabelValue(rows[r],["employee name","name"]);
     return {employeeId:value,employeeName:name||""};
    }
   }
  }
 }

 // Fallback: look for a numeric ID in Column C immediately above the header.
 for(let r=headerRow-1;r>=Math.max(0,headerRow-5);r--){
  const v=rows[r]?.[2];
  if(v!==undefined && v!==null && String(v).trim()!==""){
   return {employeeId:v,employeeName:""};
  }
 }
 return {employeeId:"",employeeName:""};
}

function findNextNonEmpty(row,startCol){
 for(let c=startCol;c<row.length;c++){
  if(row[c]!==null && row[c]!==undefined && String(row[c]).trim()!=="")return row[c];
 }
 return null;
}

function findLabelValue(row,labels){
 const normalized=labels.map(normalizeHeader);
 for(let c=0;c<row.length;c++){
  if(normalized.includes(normalizeHeader(row[c]))){
   return findNextNonEmpty(row,c+1);
  }
 }
 return "";
}

function getUniqueHeadersFromResult(rows){
 const set=[];
 rows.forEach(row=>{
  Object.keys(row).forEach(k=>{
   if(!["Employee ID","Employee Name","Work Place","Arrival Time"].includes(k) && !set.includes(k))set.push(k);
  });
 });
 return set;
}
function renderResults(matched){
 const thead=$("resultTable").querySelector("thead"),tbody=$("resultTable").querySelector("tbody");
 thead.innerHTML="";tbody.innerHTML="";
 const htr=document.createElement("tr");
 resultHeaders.forEach(h=>{const th=document.createElement("th");th.textContent=h;htr.appendChild(th)});
 thead.appendChild(htr);

 pageSize=Number($("pageSize").value)||30;
 const totalPages=Math.max(1,Math.ceil(resultRows.length/pageSize));
 currentPage=Math.min(Math.max(1,currentPage),totalPages);
 const start=(currentPage-1)*pageSize;
 const pageRows=resultRows.slice(start,start+pageSize);
 pageRows.forEach(row=>{
  const tr=document.createElement("tr");
  resultHeaders.forEach(h=>{const td=document.createElement("td");td.textContent=row[h]??"";tr.appendChild(td)});
  tbody.appendChild(tr);
 });
 $("matchedCount").textContent=matched;
 $("lateCount").textContent=resultRows.length;
 $("results").classList.remove("hidden");
 $("pageInfo").textContent=`Page ${currentPage} of ${totalPages} · Showing ${resultRows.length?start+1:0}–${Math.min(start+pageRows.length,resultRows.length)} of ${resultRows.length} records`;
 $("prevPageBtn").disabled=currentPage<=1;
 $("nextPageBtn").disabled=currentPage>=totalPages;
 setStatus(resultRows.length?`${resultRows.length} late-arrival record(s) found.`:"No matching late arrivals found.","warning");
}
function getPunchDurationMinutes(inValue,outValue){
 const toMinutes=value=>{
  if(value===null||value===undefined||String(value).trim()==="")return null;
  if(value instanceof Date)return value.getHours()*60+value.getMinutes();
  if(typeof value==="number" && value<1)return Math.round(value*24*60);
  const s=String(value).trim();
  const m=s.match(/(\d{1,2}):(\d{2})/);
  if(!m)return null;
  return Number(m[1])*60+Number(m[2]);
 };
 const start=toMinutes(inValue),end=toMinutes(outValue);
 if(start===null||end===null)return null;
 return end>=start?end-start:(end+1440-start);
}
function isFullDayNP(row){
 // Regardless of arrival time, leaving before 12:00 PM is full-day NP.
 const outMinutes=parseExcelTime(row._outTime);
 return outMinutes!==null && outMinutes<12*60;
}
function isProCategory(workplace){
 return String(workplace||"").trim().toUpperCase().includes("PRO");
}
function shortPunchIsHalfDayNP(row, workplace){
 // Updated shared half-day rule: do not use total punch duration.
 // Regular attendance is evaluated only up to 6:30 PM; punches after that
 // may represent OT and must not turn a half-day into a full day.
 const inMinutes=parseExcelTime(row._inTime);
 const outMinutes=parseExcelTime(row._outTime);
 if(inMinutes===null || outMinutes===null) return false;

 // Half-day NP if the employee arrives at/after 12:00 PM, or leaves
 // by 1:00 PM. Any work/punch time after 6:30 PM is ignored for this rule.
 return inMinutes>=12*60 || outMinutes<=13*60;
}
function monthShort(value){
 const d=toDateForSort(value);
 return d?d.toLocaleString("en-US",{month:"short"}).toLowerCase():"";
}

function getExcludedDateKeys(){
 const raw=String($("excludeDates")?.value||"");
 const keys=new Set();
 const parts=raw.split(/[,;]+/).map(s=>s.trim()).filter(Boolean);
 for(const part of parts){
  const d=toDateForSort(part);
  if(d)keys.add(`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`);
 }
 return keys;
}
function isExcludedAttendanceDate(value, excludedKeys){
 const d=toDateForSort(value);
 if(!d)return false;
 const full=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;
 return excludedKeys.has(full)||excludedKeys.has(`DAY-${d.getDate()}`);
}
function getNoPunchDateRange(){
 const fromValue=$("noPunchFromDate")?.value||"";
 const toValue=$("noPunchToDate")?.value||"";
 const from=fromValue?new Date(`${fromValue}T00:00:00`):null;
 const to=toValue?new Date(`${toValue}T23:59:59`):null;
 return {from,to};
}
function isWithinNoPunchDateRange(value, range){
 if(!range.from&&!range.to)return true;
 const d=toDateForSort(value);
 if(!d)return false;
 const day=new Date(d.getFullYear(),d.getMonth(),d.getDate());
 if(range.from && day<range.from)return false;
 if(range.to && day>new Date(range.to.getFullYear(),range.to.getMonth(),range.to.getDate()))return false;
 return true;
}

function downloadResults(){
 // Export all Master Sheet employees even if there are no late arrivals.
 const noPunchRange=getNoPunchDateRange();
 const wb=XLSX.utils.book_new();
 const usedSheetNames=new Set();
 let sheetCount=0;

 for(const [masterId, masterEmployee] of masterEmployees.entries()){
  // IMPORTANT: Every employee in the Master Sheet gets a worksheet.
  // Late or not late does not determine whether the employee is exported.
  const allRows=employeeAllRows.get(masterId)||[];
  const isLateWorkingDay = r =>
   r._minutes!==null &&
   r._minutes>=9*60+21 &&
   r._minutes<=11*60+59 &&
   !isEmployeeWeeklyOff(r._date, masterEmployee.workingDays);
  const lateRows=allRows.filter(isLateWorkingDay);
  const otherRows=allRows.filter(r=>!isLateWorkingDay(r));
  const aoa=[];

  // PRO-related employees use File 2's compact employee worksheet format.
  // Keep only the attendance date, InTime, OutTime and total deduction summary.
  if(isProCategory(masterEmployee.workplace)){
   aoa.push([masterEmployee.employeeId || masterId, masterEmployee.employeeName || "NAME NOT FOUND IN MASTER SHEET", ""]);
   aoa.push(["Att. Date","InTime","OutTime"]);
   if(lateRows.length){
    lateRows.forEach(r=>aoa.push([formatExcelDateValue(r._date),formatExcelTimeValue(r._inTime),formatExcelTimeValue(r._outTime)]));
   }else{
    aoa.push(["No late arrival records found","",""]);
   }
   const proDeduction=calculateDeductions(lateRows,masterEmployee.workplace).totalDeduction;
   aoa.push(["Total Days Deduction",proDeduction]);
   const proWs=XLSX.utils.aoa_to_sheet(aoa);
   proWs["!cols"]=[{wch:24},{wch:18},{wch:18}];
   let proSheetName=String(masterEmployee.employeeName||"NAME MISSING").replace(/[\\/\?\*\[\]\:]/g," ").replace(/\s+/g," ").trim().substring(0,31);
   if(!proSheetName)proSheetName=`NAME MISSING ${sheetCount+1}`;
   const proOriginal=proSheetName;let proN=2;
   while(usedSheetNames.has(proSheetName)){const suffix=` (${proN++})`;proSheetName=proOriginal.substring(0,31-suffix.length)+suffix;}
   usedSheetNames.add(proSheetName);
   XLSX.utils.book_append_sheet(wb,proWs,proSheetName);
   sheetCount++;
   continue;
  }

  aoa.push([masterEmployee.employeeId || masterId, masterEmployee.employeeName || "NAME NOT FOUND IN MASTER SHEET", ""]);
  aoa.push(["Late Arrivals (09:21 to 11:59)","",""]);
  aoa.push(["Att. Date","InTime","OutTime","Actual time","Late By"]);

  if(lateRows.length){
   lateRows.forEach(r=>{
    const lateMinutes=Math.max(0,(r._minutes||0)-9*60);
    aoa.push([
     formatExcelDateValue(r._date),
     formatExcelTimeValue(r._inTime),
     formatExcelTimeValue(r._outTime),
     "9:00 AM",
     formatDuration(lateMinutes)
    ]);
   });
  }else{
   aoa.push(["No late arrival records","","","",""]);
  }

  // Total accumulated late time and deduction days.
  const deductionSummary=calculateDeductions(lateRows, masterEmployee.workplace);
  aoa.push(["","","","",""]);
  aoa.push(["Total Hours Late","","","",deductionSummary.totalLateTime]);
  aoa.push(["Total Days Deduction","","","",String(deductionSummary.totalDeduction)]);
  aoa.push(["","",""]);

  // Missing-punch summary immediately below TOTAL DEDUCTIONS.
  // Weekly offs follow the Master Sheet: 5 days = Saturday/Sunday off; 6 days = Sunday off.
  const excludedDateKeys=getExcludedDateKeys();
  const missingPunchRows=allRows
   .filter(r => !isExcludedAttendanceDate(r._date, excludedDateKeys))
   .filter(r => isWithinNoPunchDateRange(r._date, noPunchRange))
   .filter(r => !isEmployeeWeeklyOff(r._date, masterEmployee.workingDays))
   .filter(r => getPunchMissingCode(r,masterEmployee.workplace)!=="")
   .slice()
   .sort((a,b)=>{
    const da=toDateForSort(a._date), db=toDateForSort(b._date);
    return (da?da.getTime():0)-(db?db.getTime():0);
   });
  const missingEntries=missingPunchRows.map(r=>{
   const day=dayOfAttendanceDate(r._date);
   const missingCode=getPunchMissingCode(r,masterEmployee.workplace);
   if(missingCode==="NP"||missingCode==="NOP")return {day,status:missingCode,date:toDateForSort(r._date)};
   if(missingCode==="HALF-NP")return {day:`${day}(0.5)${monthShort(r._date)}`,status:"HALF-NP",date:toDateForSort(r._date)};
   return null;
  }).filter(Boolean);
  const npDates=missingEntries.filter(e=>e.status==="NP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0));
  const nopDates=missingEntries.filter(e=>e.status==="NOP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0));
  const missingPunchText=[
   ...npDates.map(e=>`${e.day}-NP`),
   ...missingEntries.filter(e=>e.status==="HALF-NP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0)).map(e=>`${e.day}-NP`),
   ...nopDates.map(e=>`${e.day} (NOP)`)
  ].join(", ");
  const missingTitleRow=aoa.length;
  aoa.push(["No Punches","",""]);
  aoa.push(["Dates",missingPunchText || "No missing punches",""]);
  aoa.push(["","",""]);

  const otherTitleRow=aoa.length;
  aoa.push(["All Other Punches (Not in 09:21–11:59)","",""]);
  aoa.push(["Att. Date","InTime","OutTime"]);

  if(otherRows.length){
   otherRows.forEach(r=>{
    aoa.push([formatExcelDateValue(r._date),formatExcelTimeValue(r._inTime),formatExcelTimeValue(r._outTime)]);
   });
  }else if(!lateRows.length){
   aoa.push(["No attendance records found","",""]);
  }

  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"]=[{wch:48},{wch:24},{wch:18}];

  ws["!merges"]=[
   // Row 2: Late Arrivals title
   {s:{r:1,c:0},e:{r:1,c:2}},
   // All Other Punches title row only
   {s:{r:otherTitleRow,c:0},e:{r:otherTitleRow,c:2}},
   // No Punches title row only
   {s:{r:missingTitleRow,c:0},e:{r:missingTitleRow,c:2}}
  ];

  let sheetName=String(masterEmployee.employeeName||"NAME MISSING")
   .replace(/[\\\/\?\*\[\]\:]/g," ")
   .replace(/\s+/g," ").trim().substring(0,31);
  if(!sheetName)sheetName=`NAME MISSING ${sheetCount+1}`;

  const original=sheetName;
  let n=2;
  while(usedSheetNames.has(sheetName)){
   const suffix=` (${n++})`;
   sheetName=original.substring(0,31-suffix.length)+suffix;
  }

  usedSheetNames.add(sheetName);
  XLSX.utils.book_append_sheet(wb,ws,sheetName);
  sheetCount++;
 }

 if(!sheetCount){
  alert("No employee was found in the Master Sheet.");
  return;
 }

 // Summary sheet: list missing punches by employee and date in chronological order.
 // A row is included if either InTime or OutTime is missing; details identify the missing punch.
 const noPunchSummary=[["Employee code","Employee names","No Punches"]];
 const excludedDateKeysForSummary=getExcludedDateKeys();
 for(const [masterId, masterEmployee] of masterEmployees.entries()){
  const allRows=employeeAllRows.get(masterId)||[];
  const missingPunchRows=allRows
   // Follow the Master Sheet "No of Working Days" rule:
   // 5 working days = Saturday and Sunday are weekly offs;
   // 6 working days = Sunday is the weekly off.
   .filter(r => !isExcludedAttendanceDate(r._date, excludedDateKeysForSummary))
   .filter(r => isWithinNoPunchDateRange(r._date, noPunchRange))
   .filter(r => !isEmployeeWeeklyOff(r._date, masterEmployee.workingDays))
   .filter(r => getPunchMissingCode(r,masterEmployee.workplace)!=="")
   .slice()
   .sort((a,b) => {
    const da=toDateForSort(a._date), db=toDateForSort(b._date);
    return (da?da.getTime():0)-(db?db.getTime():0);
   });
  if(!missingPunchRows.length) continue;
  const entries=missingPunchRows.map(r=>{
   const day=dayOfAttendanceDate(r._date);
   const status=getPunchMissingCode(r,masterEmployee.workplace);
   const displayDay=status==="HALF-NP"?`${day}(0.5)${monthShort(r._date)}`:day;
   return status?{day:displayDay,status,sortDate:toDateForSort(r._date)}:null;  }).filter(Boolean);

  // List dates in ascending order. Put full-day NP dates first, then append NOP dates at the end.
  const npEntries=entries.filter(e=>e.status==="NP").sort((a,b)=>(a.sortDate?.getTime()||0)-(b.sortDate?.getTime()||0));
  const nopEntries=entries.filter(e=>e.status==="NOP").sort((a,b)=>(a.sortDate?.getTime()||0)-(b.sortDate?.getTime()||0));
  const orderedText=[
   ...npEntries.map(e=>`${e.day}-NP`),
   ...entries.filter(e=>e.status==="HALF-NP").sort((a,b)=>(a.sortDate?.getTime()||0)-(b.sortDate?.getTime()||0)).map(e=>`${e.day}-NP`),
   ...nopEntries.map(e=>`${e.day} (NOP)`)
  ].join(", ");
  if(!orderedText) continue;
  noPunchSummary.push([masterEmployee.employeeId||masterId,masterEmployee.employeeName||"",orderedText]);
 }
 const noPunchWs=XLSX.utils.aoa_to_sheet(noPunchSummary);
 noPunchWs["!cols"]=[{wch:18},{wch:34},{wch:70}];
 XLSX.utils.book_append_sheet(wb,noPunchWs,"No Punches");

 XLSX.writeFile(wb,"Late_Arrivals_By_Employee.xlsx");
}

function downloadNoPunchesMasterOrder(){
 if(!masterEmployees.size)return alert("Upload a valid Master Sheet first.");
 if(!employeeAllRows.size)return alert("Click 'Find Late Arrivals' first to process the Records Sheet.");

 const excludedDateKeys=getExcludedDateKeys();
 const noPunchRange=getNoPunchDateRange();
 const aoa=[["Employee code","Employee names","No Punches"]];
 for(const [masterId,emp] of masterEmployees.entries()){
  const allRows=employeeAllRows.get(masterId)||[];
  const eligibleRows=allRows
   .filter(r=>!isExcludedAttendanceDate(r._date,excludedDateKeys))
   .filter(r=>isWithinNoPunchDateRange(r._date,noPunchRange))
   .filter(r=>!isEmployeeWeeklyOff(r._date,emp.workingDays))
   .slice()
   .sort((a,b)=>{
    const da=toDateForSort(a._date),db=toDateForSort(b._date);
    return (da?da.getTime():0)-(db?db.getTime():0);
   });

  const entries=eligibleRows.map(r=>{
   const day=dayOfAttendanceDate(r._date);
   const status=getPunchMissingCode(r,emp.workplace);
   if(status==="NP"||status==="NOP")return {day,status,date:toDateForSort(r._date)};
   if(status==="HALF-NP")return {day:`${day}(0.5)${monthShort(r._date)}`,status,date:toDateForSort(r._date)};
   return null;
  }).filter(Boolean);

  const npEntries=entries.filter(e=>e.status==="NP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0));
  const halfNpEntries=entries.filter(e=>e.status==="HALF-NP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0));
  const nopEntries=entries.filter(e=>e.status==="NOP").sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0));
  const text=[
   ...entries.filter(e=>e.status==="NP"||e.status==="HALF-NP"||e.status==="NOP")
    .sort((a,b)=>(a.date?.getTime()||0)-(b.date?.getTime()||0))
    .map(e=>{
     const d=e.date;
     const dayMonth=d?`${d.getDate()}${d.toLocaleString("en-US",{month:"short"}).toLowerCase()}`:e.day;
     if(e.status==="NP")return `${dayMonth}-NP`;
     if(e.status==="HALF-NP")return `${dayMonth}(0.5)-NP`;
     return `${dayMonth}-NOP`;
    })
  ].join(", ");
  // Preserve every Master Sheet employee in the same order, including employees without NP/NOP.
  aoa.push([emp.employeeId||masterId,emp.employeeName||"",text]);
 }
 const ws=XLSX.utils.aoa_to_sheet(aoa);
 ws["!cols"]=[{wch:18},{wch:36},{wch:100}];
 const wb=XLSX.utils.book_new();
 XLSX.utils.book_append_sheet(wb,ws,"No Punches Master Order");
 XLSX.writeFile(wb,"No_Punches_Master_Sheet_Order.xlsx");
}

function downloadMasterOrderLateComings(){
 if(!masterEmployees.size)return alert("Upload a valid Master Sheet first.");
 if(!employeeAllRows.size)return alert("Click 'Find Late Arrivals' first to process the Records Sheet.");

 // Keep the complete Master Sheet structure and append the Total Deductions column.
 const headers=masterHeaders.slice();
 headers.push("Total Deductions");
 const aoa=[headers];

 for(const [masterId,emp] of masterEmployees.entries()){
  const allRows=employeeAllRows.get(masterId)||[];
  const lateRows=allRows.filter(r=>
   r._minutes!==null &&
   r._minutes>=9*60+21 &&
   r._minutes<=11*60+59 &&
   !isEmployeeWeeklyOff(r._date,emp.workingDays)
  );
  const deduction=calculateDeductions(lateRows,emp.workplace).totalDeduction;
  const masterRow=(emp.originalMasterRow||[]).slice();

  // Preserve all Master Sheet columns and their order, including Work Place,
  // No. of Working Days, Employee names (with any department text), and Reporting Authority.
  while(masterRow.length<masterHeaders.length)masterRow.push("");
  masterRow.length=masterHeaders.length;
  masterRow.push(deduction===0 ? "" : String(deduction));
  aoa.push(masterRow);
 }

 const ws=XLSX.utils.aoa_to_sheet(aoa);
 ws["!cols"]=masterHeaders.map((h,i)=>({
  wch: Math.max(14,Math.min(36,String(h||"").length+8))
 }));
 ws["!cols"].push({wch:20});
 const wb=XLSX.utils.book_new();
 XLSX.utils.book_append_sheet(wb,ws,"Total Deductions");
 XLSX.writeFile(wb,"Total_Deductions_Master_Sheet_Order.xlsx");
}

function downloadAuthorityLateComings(){
 if(!masterEmployees.size)return alert("Upload a valid Master Sheet first.");
 if(!employeeAllRows.size)return alert("Click 'Find Late Arrivals' first to process the Records Sheet.");
 const byAuthority=new Map();
 for(const [masterId, emp] of masterEmployees.entries()){
  const authority=String(emp.reportingAuthority||"").trim() || "No Reporting";
  if(!byAuthority.has(authority))byAuthority.set(authority,[]);
  const allRows=employeeAllRows.get(masterId)||[];
  const lateRows=allRows.filter(r=>
   r._minutes!==null &&
   r._minutes>=9*60+21 &&
   r._minutes<=11*60+59 &&
   !isEmployeeWeeklyOff(r._date,emp.workingDays)
  ).slice().sort((a,b)=>{
   const da=toDateForSort(a._date),db=toDateForSort(b._date);
   return (da?da.getTime():0)-(db?db.getTime():0);
  });
  // Include in the Reporting Authority export only when accumulated late time
  // reaches at least 4 hours (240 minutes). Exactly 4:00 qualifies.
  const deductionSummary=calculateDeductions(lateRows,emp.workplace);
  if(lateRows.length===0 || (isProCategory(emp.workplace) ? deductionSummary.totalDeduction<=0 : deductionSummary.totalLateMinutes < 4*60)) continue;
  byAuthority.get(authority).push({masterId,emp,lateRows});
 }

 const wb=XLSX.utils.book_new();
 const usedSheetNames=new Set();
 for(const [authority,employees] of byAuthority.entries()){
  if(!employees.length) continue;
  const aoa=[];
  let currentRow=0;
  const blockWidth=5;
  for(const item of employees){
   const {masterId,emp,lateRows}=item;
   const deductionSummary=calculateDeductions(lateRows,emp.workplace);
   const block=[
    [emp.employeeId||masterId,emp.employeeName||""],
    ["Att. Date","InTime","OutTime","Actual time","Late By"]
   ];
   lateRows.forEach(r=>{
    const lateMinutes=Math.max(0,(r._minutes||0)-9*60);
    block.push([
     formatExcelDateValue(r._date),
     formatExcelTimeValue(r._inTime),
     formatExcelTimeValue(r._outTime),
     "9:00 AM",
     formatDuration(lateMinutes)
    ]);
   });
   block.push(["","","","Total Hours Late",deductionSummary.totalLateTime]);
   block.push(["","","","Total Days Deduction",String(deductionSummary.totalDeduction)]);

   block.forEach((row,r)=>{
    if(!aoa[currentRow+r])aoa[currentRow+r]=[];
    row.forEach((value,c)=>{aoa[currentRow+r][c]=value;});
   });
   currentRow+=block.length+2; // leave two blank rows between employees
  }

  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"]=[{wch:17},{wch:14},{wch:14},{wch:18},{wch:14}];

  // Format the report like the employee sample: clear grid borders around
  // each employee's detail block, with totals underneath.
  const borderStyle={style:"thin",color:{rgb:"000000"}};
  for(let r=0;r<aoa.length;r++){
   for(let c=0;c<blockWidth;c++){
    const addr=XLSX.utils.encode_cell({r,c});
    if(!ws[addr])ws[addr]={t:"s",v:""};
    ws[addr].s=ws[addr].s||{};
    ws[addr].s.border={top:{...borderStyle},bottom:{...borderStyle},left:{...borderStyle},right:{...borderStyle}};
   }
  }
  let sheetName=String(authority||"No Reporting")
   .replace(/[\\\/\?\*\[\]\:]/g," ").replace(/\s+/g," ").trim().substring(0,31);
  if(!sheetName)sheetName="Reporting Authority";
  const original=sheetName;let n=2;
  while(usedSheetNames.has(sheetName)){
   const suffix=` (${n++})`;
   sheetName=original.substring(0,31-suffix.length)+suffix;
  }
  usedSheetNames.add(sheetName);
  XLSX.utils.book_append_sheet(wb,ws,sheetName);
 }
 if(!wb.SheetNames.length)return alert("No late arrival records found for reporting authority.");
 XLSX.writeFile(wb,"Late_Comings_By_Reporting_Authority.xlsx");
}

function getAttendanceDateValue(row, headers){
 // 1. Prefer the column whose section header is Att. Date.
 const dateIndex=headers.findIndex(h=>{
  const n=normalizeHeader(h).replace(/\s+/g," ");
  return n==="att. date" || n==="att date" || n==="attendance date" || n==="date";
 });

 if(dateIndex>=0 && row[dateIndex]!==undefined &&
    row[dateIndex]!==null && String(row[dateIndex]).trim()!==""){
  return row[dateIndex];
 }

 // 2. Fallback: find a value in the row that actually looks like a date.
 // Handles Excel serial dates and common text dates.
 for(let i=0;i<Math.min(row.length,8);i++){
  const v=row[i];
  if(v===null||v===undefined||String(v).trim()==="")continue;

  if(v instanceof Date && !isNaN(v))return v;

  if(typeof v==="number" && Number.isFinite(v)){
   // Attendance dates are Excel serial dates, not time fractions.
   if(v>20000 && v<60000)return v;
  }

  const s=String(v).trim();
  if(/^\d{1,2}[-\/](?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\/]\d{4}$/i.test(s))return v;
  if(/^\d{1,2}[-\/]\d{1,2}[-\/]\d{4}$/.test(s))return v;
  if(/^\d{4}[-\/]\d{1,2}[-\/]\d{1,2}$/.test(s))return v;
 }

 // 3. Last fallback: first column.
 return row[0];
}

function calculateDeductions(lateRows, workplace){
 if(isProCategory(workplace)){
  // File 2 rule for every PRO-related category.
  const before10=lateRows.filter(r=>r._minutes>=9*60+21 && r._minutes<10*60).length;
  const atOrAfter10=lateRows.filter(r=>r._minutes>=10*60 && r._minutes<=11*60+59).length;
  const before10Deduction=Math.floor(before10/3)*0.5;
  const atOrAfter10Deduction=atOrAfter10*0.5;
  const totalDeduction=before10Deduction+atOrAfter10Deduction;
  return {lateBefore10Count:before10,lateAtOrAfter10Count:atOrAfter10,before10Deduction,atOrAfter10Deduction,totalDeduction,totalLateMinutes:0,totalLateHours:0,totalLateTime:"—"};
 }
 // File 1 rule for non-PRO categories: 1 deduction day per 4 accumulated late hours.
 const totalLateMinutes=lateRows.reduce((sum,r)=>{
  const mins=Number(r._minutes);
  return sum+(Number.isFinite(mins) ? Math.max(0,mins-9*60) : 0);
 },0);
 const totalLateHours=totalLateMinutes/60;
 const totalDeduction=Math.floor(totalLateMinutes/(4*60));
 return {totalLateMinutes,totalLateHours,totalLateTime:formatDuration(totalLateMinutes),totalDeduction};
}

function formatDuration(totalMinutes){
 const mins=Math.max(0,Math.round(Number(totalMinutes)||0));
 return `${Math.floor(mins/60)}:${String(mins%60).padStart(2,"0")}`;
}

function calculateActualWorkMinutes(inValue,outValue){
 const inM=parseExcelTime(inValue),outM=parseExcelTime(outValue);
 if(inM===null||outM===null)return null;
 let duration=outM-inM;
 if(duration<0)duration+=24*60; // handles overnight shifts
 return duration;
}

function getDateObject(value){
 if(value===null || value===undefined || value==="")return null;

 if(value instanceof Date && !isNaN(value)){
  return new Date(value.getFullYear(),value.getMonth(),value.getDate());
 }

 if(typeof value==="number" && Number.isFinite(value)){
  const parsed=XLSX.SSF.parse_date_code(value);
  if(parsed && parsed.y && parsed.m && parsed.d){
   return new Date(parsed.y,parsed.m-1,parsed.d);
  }
 }

 const s=String(value).trim();
 let m=s.match(/^(\d{1,2})[-\/](Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\/](\d{4})$/i);
 if(m){
  const months=["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"];
  return new Date(Number(m[3]),months.indexOf(m[2].toLowerCase()),Number(m[1]));
 }

 m=s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
 if(m){
  // Attendance report dates are in DD/MM/YYYY order.
  return new Date(Number(m[3]),Number(m[2])-1,Number(m[1]));
 }

 m=s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
 if(m)return new Date(Number(m[1]),Number(m[2])-1,Number(m[3]));

 return null;
}

function isEmployeeWeeklyOff(dateValue, workingDays){
 const date=getDateObject(dateValue);
 if(!date)return false;

 const day=date.getDay(); // Sunday=0, Saturday=6
 if(Number(workingDays)===5)return day===0 || day===6;
 return day===0; // 6 working days: Sunday only
}

function formatExcelDateValue(value){
 if(value===null||value===undefined||value==="")return "";

 // Excel serial date.
 if(typeof value==="number" && Number.isFinite(value)){
  const d=XLSX.SSF.parse_date_code(value);
  if(d && d.y && d.m && d.d){
   const months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
   return `${String(d.d).padStart(2,"0")}-${months[d.m-1]}-${d.y}`;
  }
 }

 // JavaScript Date.
 if(value instanceof Date && !isNaN(value)){
  const day=String(value.getDate()).padStart(2,"0");
  const month=value.toLocaleString("en",{month:"short"});
  return `${day}-${month}-${value.getFullYear()}`;
 }

 const s=String(value).trim();

 // Already in a readable date format.
 let m=s.match(/^(\d{1,2})[-\/](Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\/](\d{4})$/i);
 if(m){
  return `${String(Number(m[1])).padStart(2,"0")}-${m[2].substring(0,1).toUpperCase()+m[2].substring(1,3).toLowerCase()}-${m[3]}`;
 }

 // DD/MM/YYYY or DD-MM-YYYY.
 m=s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
 if(m){
  const months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  return `${String(Number(m[1])).padStart(2,"0")}-${months[Number(m[2])-1]}-${m[3]}`;
 }

 // YYYY-MM-DD.
 m=s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
 if(m){
  const months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  return `${String(Number(m[3])).padStart(2,"0")}-${months[Number(m[2])-1]}-${m[1]}`;
 }

 return s;
}

function formatExcelTimeValue(value){
 if(value===null||value===undefined||String(value).trim()==="")return "NP";
 const mins=parseExcelTime(value);
 return mins===null ? String(value) : formatTime(mins);
}
function toDateForSort(value){
 if(value instanceof Date && !isNaN(value))return value;
 if(typeof value==="number"){
  const d=XLSX.SSF.parse_date_code(value);
  if(d)return new Date(d.y,d.m-1,d.d);
 }
 const s=String(value??"").trim();
 let m=s.match(/^(\d{1,2})[-/]([A-Za-z]{3})[-/](\d{4})$/);
 if(m){
  const months={jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,oct:9,nov:10,dec:11};
  const month=months[m[2].toLowerCase()];
  if(month!==undefined)return new Date(Number(m[3]),month,Number(m[1]));
 }
 m=s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
 if(m)return new Date(Number(m[1]),Number(m[2])-1,Number(m[3]));
 const d=new Date(s);
 return isNaN(d)?null:d;
}
function dayOfAttendanceDate(value){
 const d=toDateForSort(value);
 if(d)return String(d.getDate()).padStart(2,"0");
 const s=String(value??"").trim();
 const m=s.match(/^(\d{1,2})/);
 return m?m[1]:s;
}

function normalizeId(value){
 if(value===null||value===undefined||value==="")return "";
 if(typeof value==="number"){
  if(!Number.isFinite(value))return "";
  return String(Math.trunc(value));
 }
 let s=String(value).trim().replace(/\s+/g,"");
 // Excel text such as 261316.0
 if(/^\d+\.0+$/.test(s))s=s.split(".")[0];
 // Treat numeric IDs consistently even if one sheet has leading zeroes.
 if(/^\d+$/.test(s))s=s.replace(/^0+(?=\d)/,"");
 return s.toUpperCase();
}

function parseExcelTime(value){
 if(value===null||value===undefined||value==="")return null;
 if(typeof value==="number"){
  let f=value-Math.floor(value);
  return Math.round(f*1440)%1440;
 }
 if(value instanceof Date&&!isNaN(value))return value.getHours()*60+value.getMinutes();
 const s=String(value).trim();
 let m=s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
 if(!m)return null;
 let h=Number(m[1]),min=Number(m[2]);const ap=m[4]?.toUpperCase();
 if(min>59)return null;
 if(ap){if(h<1||h>12)return null;if(ap==="AM"&&h===12)h=0;if(ap==="PM"&&h!==12)h+=12;}
 else if(h>23)return null;
 return h*60+min;
}

function timeToMinutes(s){const [h,m]=s.split(":").map(Number);return h*60+m}
function formatTime(m){return `${String(Math.floor(m/60)).padStart(2,"0")}:${String(m%60).padStart(2,"0")}`}
function displayCellValue(v){if(v===null||v===undefined)return "";if(v instanceof Date&&!isNaN(v))return v.toLocaleString();return String(v)}
function normalizeHeader(v){return String(v??"").trim().toLowerCase().replace(/\s+/g," ")}
function findHeaderRow(rows,names){
 const wanted=names.map(normalizeHeader),max=Math.min(rows.length,20);
 for(let r=0;r<max;r++){const vals=(rows[r]||[]).map(normalizeHeader);if(wanted.some(x=>vals.includes(x)))return r}
 return 0;
}
function findHeaderIndex(headers,names){
 const vals=headers.map(normalizeHeader);
 for(const n of names){const i=vals.indexOf(normalizeHeader(n));if(i>=0)return i}
 return -1;
}
function columnLetter(i){let s="",n=i+1;while(n){let r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26)}return s}
function setStatus(msg,type="success"){$("status").textContent=msg;$("status").className="status "+type}
function showDiagnostics(msg,type="success"){$("diagnostics").textContent=msg;$("diagnostics").className="diagnostics "+type}


