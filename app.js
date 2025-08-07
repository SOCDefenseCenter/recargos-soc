
const YEAR = 2025;
const WEEKLY_LIMIT = 44;

const HOLIDAYS_2025 = new Set([
  "2025-01-01","2025-01-06","2025-03-24","2025-04-17","2025-04-18","2025-04-20",
  "2025-05-01","2025-06-02","2025-06-23","2025-06-29","2025-07-20","2025-08-07","2025-08-18",
  "2025-10-13","2025-11-03","2025-11-17","2025-12-08","2025-12-25"
]);

const MONTHS = {enero:1,febrero:2,marzo:3,abril:4,mayo:5,junio:6,julio:7,agosto:8,septiembre:9,setiembre:9,octubre:10,noviembre:11,diciembre:12};
const $ = s => document.querySelector(s);

let workbook, rows;

$("#file").addEventListener("change", e => {
  const r = new FileReader();
  r.onload = (ev) => {
    const data = new Uint8Array(ev.target.result);
    workbook = XLSX.read(data, { type: 'array' });
    const sheetSel = $("#sheet");
    sheetSel.innerHTML = "";
    workbook.SheetNames.forEach(name => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = name;
      sheetSel.appendChild(opt);
    });
    sheetSel.dispatchEvent(new Event("change"));
  };
  r.readAsArrayBuffer(e.target.files[0]);
});

$("#sheet").addEventListener("change", () => {
  const sheetName = $("#sheet").value;
  const sheet = workbook.Sheets[sheetName];
  rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  const analystSel = $("#analyst");
  analystSel.innerHTML = "";
  const seen = new Set();
  for (let i=3;i<rows.length;i++){
    const nm = rows[i]?.[0];
    if (nm && !seen.has(nm)){
      seen.add(nm);
      const opt = document.createElement("option");
      opt.value = nm;
      opt.textContent = nm;
      analystSel.appendChild(opt);
    }
  }
  $("#calc").disabled = analystSel.options.length === 0;
});

// Helpers UTC para semanas Lunes→Domingo
const makeUTC = (y,m,d)=>new Date(Date.UTC(y,m,d));
const getUTCDay = (date)=>date.getUTCDay(); // 0=domingo
const toISO = (date)=>date.toISOString().slice(0,10);
function getWeekMondayUTC(dateUTC){
  const wd = getUTCDay(dateUTC);
  const delta = (wd===0?-6:1-wd);
  const monday = new Date(dateUTC);
  monday.setUTCDate(dateUTC.getUTCDate()+delta);
  return monday;
}

$("#calc").addEventListener("click", () => {
  const sheetName = $("#sheet").value;
  const month = Object.entries(MONTHS).find(([k]) => sheetName.toLowerCase().includes(k))?.[1];
  if (!month){ alert("No pude deducir el mes desde el nombre de la hoja."); return; }
  const analyst = $("#analyst").value;
  if (!analyst){ alert("Selecciona un analista"); return; }

  const dayNumbers = rows[2].slice(1,32);
  const row = rows.find(r => r[0] === analyst);
  const shifts = row.slice(1,32).map(x => (x ?? "").toString().trim());

  const isSunday = d => getUTCDay(makeUTC(YEAR, month-1, d)) === 0;
  const isHoliday = d => HOLIDAYS_2025.has(toISO(makeUTC(YEAR, month-1, d)));
  const isHolOrSun = d => isSunday(d) || isHoliday(d);

  // ===== Recargos (misma lógica validada: 2h/6h) =====
  let daysWithNight = 0, rn = 0, hf = 0, rnf = 0;
  const detail = [];
  for (let i=0;i<shifts.length;i++){
    const turno = shifts[i].toLowerCase();
    const d = Number(dayNumbers[i]);
    if (!turno || !Number.isFinite(d)) continue;
    const hol = isHolOrSun(d);
    const det = { d, turno, hol, rn:0, hf:0, rnf:0 };

    if (turno==="mañana"){
      if (hol){ hf+=8; det.hf+=8; }
    }
    if (turno==="tarde"){
      daysWithNight++;
      if (hol){ hf+=7; det.hf+=7; rnf+=1; det.rnf+=1; }
      else { rn+=1; det.rn+=1; }
    }
    if (turno==="noche"){
      daysWithNight++;
      // 22-00
      if (hol){ rnf+=2; det.rnf+=2; } else { rn+=2; det.rn+=2; }
      // 00-06 del día siguiente
      const dNext = Number(dayNumbers[i+1]);
      if (Number.isFinite(dNext)){
        const holNext = isHolOrSun(dNext);
        if (holNext){ rnf+=6; det.rnf+=6; } else { rn+=6; det.rn+=6; }
      } else { rn+=6; det.rn+=6; }
    }
    detail.push(det);
  }

  // ===== Horas para OT por INICIO DE TURNO =====
  const dayOTHours = new Map(); // d -> horas atribuidas por inicio
  const addOT = (d,h)=>{ if(Number.isFinite(d)) dayOTHours.set(d,(dayOTHours.get(d)||0)+h); };

  for (let i=0;i<shifts.length;i++){
    const turno = shifts[i].toLowerCase();
    const d = Number(dayNumbers[i]);
    if (!turno || !Number.isFinite(d)) continue;
    if (turno==="mañana" || turno==="tarde") addOT(d,8);
    else if (turno==="noche") addOT(d,8); // 8h a día de INICIO
  }

  // Agrupar OT lunes→domingo
  const weekBuckets = new Map(); // mondayISO -> {label, hours}
  for (const [d,h] of dayOTHours.entries()){
    const dateUTC = makeUTC(YEAR, month-1, d);
    const mondayUTC = getWeekMondayUTC(dateUTC);
    const mondayISO = toISO(mondayUTC);
    const sundayUTC = new Date(mondayUTC); sundayUTC.setUTCDate(mondayUTC.getUTCDate()+6);
    const label = `${mondayUTC.toLocaleDateString()} → ${sundayUTC.toLocaleDateString()}`;
    if (!weekBuckets.has(mondayISO)) weekBuckets.set(mondayISO, {label, hours:0});
    weekBuckets.get(mondayISO).hours += h;
  }

  let otSum = 0;
  const rowsOT = [];
  for (const [key,info] of Array.from(weekBuckets.entries()).sort((a,b)=>a[0].localeCompare(b[0]))){
    const base = info.hours;
    const extra = Math.max(0, base - WEEKLY_LIMIT);
    otSum += extra;
    rowsOT.push({semana:info.label, horas:base, extra});
  }

  // Render resumen
  $("#summary").style.display = "grid";
  $("#m_days").textContent = String(daysWithNight);
  $("#m_rn").textContent   = String(rn);
  $("#m_hf").textContent   = String(hf);
  $("#m_rnf").textContent  = String(rnf);
  $("#m_ot").textContent   = String(otSum);

  // Malla (opcional, igual que antes pero no necesitamos recomputar festivos aquí)
  const grid = $("#shiftGrid");
  grid.innerHTML = "";
  for (let i=0;i<shifts.length;i++){
    const d = Number(dayNumbers[i]);
    if (!Number.isFinite(d)) continue;
    const turno = shifts[i].toLowerCase();
    const hol = isHolOrSun(d);
    const cls = ["cell"];
    if (turno==="mañana") cls.push("morning");
    else if (turno==="tarde") cls.push("afternoon");
    else if (turno==="noche") cls.push("night");
    else if (turno) cls.push("off");
    if (hol) cls.push("hol");
    const label = turno ? turno[0].toUpperCase()+turno.slice(1) : "";
    grid.insertAdjacentHTML("beforeend", `<div class="${cls.join(" ")}"><div class="d">${d}</div><div>${label||"&nbsp;"}</div></div>`);
  }
  $("#grid").style.display = "block";

  // Detalle tabla
  const headers = ["Día","Turno","¿Dom/Fest?","RN","RN Festivo","Horas Festivas (diurnas)"];
  let html = "<table><thead><tr>"+headers.map(h=>`<th>${h}</th>`).join("")+"</tr></thead><tbody>";
  for (const r of detail){
    html += `<tr><td>${r.d}</td><td>${r.turno}</td><td>${r.hol?"Sí":"No"}</td><td>${r.rn}</td><td>${r.rnf}</td><td>${r.hf}</td></tr>`;
  }
  html += "</tbody></table>";
  $("#detailTable").innerHTML = html;
  $("#detail").style.display = "block";

  // Tabla OT
  let otHtml = "<table><thead><tr><th>Semana (Lun–Dom)</th><th>Horas trabajadas (inicio turno)</th><th>Horas extra</th></tr></thead><tbody>";
  for (const r of rowsOT){
    otHtml += `<tr><td>${r.semana}</td><td>${r.horas}</td><td>${r.extra}</td></tr>`;
  }
  otHtml += "</tbody></table>";
  $("#otTable").innerHTML = otHtml;
  $("#overtime").style.display = "block";
});
