// ==== Team Setup ====
const DOC_TEAM = ["Ali","Zul","Syafiq"];
const ELV_TEAM = ["Husaidi","Navin"];
const DOC_CYCLE = ["Day","Day","Night","Night","Off","Rest"];
const DEFAULT_DAYS = 14;

let LEAVES = {}; // { date: { person: "AL"|"MC" } }
let EVENTS = {}; // { date: "Event Title" }

// ==== Helpers ====
function fmt(d){
  const dd=String(d.getDate()).padStart(2,"0");
  const MMM=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][d.getMonth()];
  const yy=String(d.getFullYear()).slice(-2);
  return `${dd} ${MMM} ${yy}`;
}
function parseInputDate(v){
  if(!v) return new Date();
  const [y,m,d]=v.split("-").map(Number);
  return new Date(y,m-1,d);
}
function parseDDMMMYY(s){
  const [dd,mon,yy]=s.split(" ");
  const m={Jan:0,Feb:1,Mar:2,Apr:3,May:4,Jun:5,Jul:6,Aug:7,Sep:8,Oct:9,Nov:10,Dec:11};
  return new Date(2000+Number(yy),m[mon],Number(dd));
}
function twoDaySlots(team,days){
  const arr=[]; let i=0;
  while(arr.length<days){
    arr.push(team[i%team.length],team[i%team.length]);
    i++;
  }
  return arr.slice(0,days);
}

// ==== Shift Builder ====
function buildShifts(start,days,startLeader){
  const offsets={};
  if(startLeader==="Ali"){offsets.Ali=0;offsets.Zul=2;offsets.Syafiq=4;}
  if(startLeader==="Zul"){offsets.Zul=0;offsets.Syafiq=2;offsets.Ali=4;}
  if(startLeader==="Syafiq"){offsets.Syafiq=0;offsets.Ali=2;offsets.Zul=4;}

  const out=[];
  for(let i=0;i<days;i++){
    const d=new Date(start); d.setDate(d.getDate()+i);
    const shifts={};
    for(const n of DOC_TEAM){
      const idx=(offsets[n]+i)%DOC_CYCLE.length;
      shifts[n]=DOC_CYCLE[idx];
    }
    out.push({date:fmt(d),shifts});
  }
  return out;
}

// ==== Render Schedule ====
function renderSchedule(start,days,startLeader){
  const docShifts=buildShifts(start,days,startLeader);
  const elvSlots=twoDaySlots(ELV_TEAM,days);

  let html=`<table><tr>
    <th>Date</th>
    <th>Event</th>
    <th>DOC Standby</th>
    <th>ELV Standby</th>
    <th>Ali</th>
    <th>Zul</th>
    <th>Syafiq</th>
  </tr>`;

  for(let i=0;i<days;i++){
    const {date,shifts}=docShifts[i];
    let doc=Object.keys(shifts).find(n=>["Off","Rest"].includes(shifts[n])) || DOC_TEAM[i%DOC_TEAM.length];
    let elv=elvSlots[i];

    const dayLeaves = LEAVES[date] || {};
    const isEvent = EVENTS[date];
    let coverMap={};
    let elvUsed=false; 
    let docUsed=false;

    // --- Coverage Rule ---
    for(const member of DOC_TEAM){
      if(dayLeaves[member]){
        const type = dayLeaves[member];

        if(isEvent && type==="AL"){ // AL not allowed
          delete dayLeaves[member];
          continue;
        }

        if(!coverMap[member]){
          if(isEvent){
            if(!docUsed){ coverMap[member]=doc; docUsed=true; }
            else { coverMap[member]=elv; }
          } else {
            if(!elvUsed){ coverMap[member]=elv; elvUsed=true; }
            else { coverMap[member]=doc; }
          }
        }
      }
    }

    function shiftCell(name){
      const val=shifts[name];
      const leaveType=dayLeaves[name];
      let text=val; let cls="";
      if(val==="Day") cls="day";
      if(val==="Night") cls="night";
      if(leaveType){
        text=coverMap[name]?`${leaveType} → ${coverMap[name]}`:leaveType;
        cls="cover";
      }
      return `<td class="${cls}">${text}</td>`;
    }

    html+=`<tr>
      <td>${date}</td>
      <td class="${isEvent?'event':''}">${isEvent||''}</td>
      <td>${doc}</td>
      <td>${elv}</td>
      ${shiftCell("Ali")}
      ${shiftCell("Zul")}
      ${shiftCell("Syafiq")}
    </tr>`;
  }

  html+="</table>";
  document.getElementById("schedule").innerHTML=html;
}

// ==== Render Leaves & Events ====
function renderLeaves(){
  let html="";
  const dates=Object.keys(LEAVES).sort((a,b)=>parseDDMMMYY(a)-parseDDMMMYY(b));
  if(dates.length===0){ html="<p>None</p>"; }
  else {
    html+="<ul>";
    for(const d of dates){
      for(const [p,t] of Object.entries(LEAVES[d])){
        html+=`<li>${d}: ${p} (${t}) 
          <span class="cancel" onclick="cancelLeave('${d}','${p}')">❌</span></li>`;
      }
    }
    html+="</ul>";
  }
  document.getElementById("leavesList").innerHTML=html;

  let ev="";
  const evDates=Object.keys(EVENTS).sort((a,b)=>parseDDMMMYY(a)-parseDDMMMYY(b));
  if(evDates.length===0){ ev="<p>None</p>"; }
  else {
    ev+="<ul>";
    for(const d of evDates){ 
      ev+=`<li>${d}: ${EVENTS[d]} 
        <span class="cancel" onclick="cancelEvent('${d}')">❌</span></li>`;
    }
    ev+="</ul>";
  }
  document.getElementById("eventList").innerHTML=ev;
}

// ==== Cancel ====
function cancelLeave(date, person){
  if(LEAVES[date]) {
    delete LEAVES[date][person];
    if(Object.keys(LEAVES[date]).length===0) delete LEAVES[date];
  }
  regenerate();
}
function cancelEvent(date){
  if(EVENTS[date]) delete EVENTS[date];
  regenerate();
}

// ==== Export to Excel ====
function exportToExcel(){
  const wb = XLSX.utils.book_new();
  const table = document.querySelector("#schedule table");
  const ws = XLSX.utils.table_to_sheet(table);
  XLSX.utils.book_append_sheet(wb, ws, "Schedule");
  XLSX.writeFile(wb, "schedule.xlsx");
}

// ==== Init ====
function populatePersons(){
  const sel=document.getElementById("leavePerson");
  sel.innerHTML="";
  [...DOC_TEAM,...ELV_TEAM].forEach(n=>{
    const o=document.createElement("option");
    o.value=n; o.textContent=n; sel.appendChild(o);
  });
}
function setDefaults(){
  const iso=new Date().toISOString().slice(0,10);
  document.getElementById("startDate").value=iso;
  document.getElementById("leaveDate").value=iso;
  document.getElementById("eventDate").value=iso;
}
function regenerate(){
  const start=parseInputDate(document.getElementById("startDate").value);
  const nd=Number(document.getElementById("numDays").value||DEFAULT_DAYS);
  const leader=document.getElementById("shiftStart").value;
  renderSchedule(start,nd,leader);
  renderLeaves();
}

window.addEventListener("DOMContentLoaded",()=>{
  populatePersons(); setDefaults(); regenerate();

  document.getElementById("regen").onclick=regenerate;
  document.getElementById("bookBtn").onclick=()=>{
    const d=parseInputDate(document.getElementById("leaveDate").value);
    const p=document.getElementById("leavePerson").value;
    const t=document.getElementById("leaveType").value;
    if(!d||!p)return;
    const dateStr=fmt(d);
    if(!LEAVES[dateStr]) LEAVES[dateStr]={};
    LEAVES[dateStr][p]=t;
    regenerate();
  };
  document.getElementById("addEventBtn").onclick=()=>{
    const d=parseInputDate(document.getElementById("eventDate").value);
    const t=document.getElementById("eventTitle").value;
    if(!d||!t)return;
    const dateStr=fmt(d);
    EVENTS[dateStr]=t;
    regenerate();
  };
  document.getElementById("clearLeaves").onclick=()=>{
    LEAVES={}; EVENTS={}; regenerate();
  };
  document.getElementById("exportBtn").onclick=exportToExcel;
});
