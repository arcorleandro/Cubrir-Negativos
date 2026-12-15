if ("serviceWorker" in navigator) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./sw.js").catch(() => {});
  });
}

const KEEP = ["Tipo Alm.","Nro. Item","Descripción","UM","Ubicación","Lote","Estado Lote","Stock","Fecha Alta Lote"];
const norm = s => String(s ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g,"").trim().toLowerCase();
const $ = id => document.getElementById(id);

let rows = [], header = [], idx = {}, fileName = "stock";
let selTipo, selUbic, selProd, prodDesc = new Map();
let allFileLpLocs = [];
const lpCustomDest = new Map();

/* ---------- Formatos y limpieza de datos ---------- */
function toNumber(v){
  if (typeof v === "number") return v;
  const s = String(v ?? "").trim();
  if (s === "") return "";
  const n = Number(s.includes(",") ? s.replace(/\./g,"").replace(",",".") : s);
  return Number.isFinite(n) ? n : v;
}

const cleanItem = v => String(v ?? "").replace(/[+"'`´’‘“”\s\u00a0]/g, "");
const itemOut = s => /^[1-9]\d*$/.test(s) ? Number(s) : s;
const r6 = n => Math.round(n * 1e6) / 1e6;

/* ---------- Lectura de CSV y libros de Excel ---------- */
const EXCEL_EXT = /\.(xlsx|xls|xlsm|xlsb|ods)$/i;

function decode(buf){
  let t = new TextDecoder("utf-8").decode(buf);
  if (t.includes("\uFFFD")) t = new TextDecoder("windows-1252").decode(buf);
  return t.replace(/^\uFEFF/, "");
}
function detectDelimiter(text){
  const first = text.split(/\r?\n/)[0] || "";
  const c = d => first.split(d).length;
  return [";","\t",","].sort((a,b)=>c(b)-c(a))[0];
}
function normalizeData(rawMatrix){
  return rawMatrix
    .filter(r => r.some(v => String(v ?? "").trim() !== ""))
    .map(r => r.map(v => typeof v === "string" ? v.trim() : v));
}
function parseCsv(text){
  const wb = XLSX.read(text, {type:"string", raw:true, FS:detectDelimiter(text)});
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, {header:1, raw:true, defval:""});
  return normalizeData(data);
}
function parseExcel(buf){
  const wb = XLSX.read(new Uint8Array(buf), {type:"array", raw:true});
  if (!wb.SheetNames.length) throw new Error("El libro de Excel no tiene hojas.");
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, {header:1, raw:true, defval:""});
  return normalizeData(data);
}

async function loadFile(f){
  $("error").hidden = true;
  if (!f) return;
  try{
    const buf = await f.arrayBuffer();
    const isExcel = EXCEL_EXT.test(f.name) || /spreadsheetml|ms-excel|opendocument\.spreadsheet/i.test(f.type);
    const data = isExcel ? parseExcel(buf) : parseCsv(decode(buf));
    if (data.length < 2) throw new Error("El archivo no tiene datos.");
    header = data[0].map(h => String(h).trim());
    rows = data.slice(1);

    idx = {};
    const missing = [];
    KEEP.concat(["Ubicación"]).forEach(name => {
      const i = header.findIndex(h => norm(h) === norm(name));
      if (i === -1) { if (!missing.includes(name)) missing.push(name); } else idx[name] = i;
    });
    if (missing.length) throw new Error("Faltan estas columnas en el archivo: " + missing.join(", ") + ".");

    const itemCol = idx["Nro. Item"];
    const stockCol = idx["Stock"];
    rows = rows.map(r => {
      const copy = r.slice();
      copy[itemCol] = itemOut(cleanItem(copy[itemCol]));
      copy[stockCol] = toNumber(copy[stockCol]);
      return copy;
    });

    const ubicCol = idx["Ubicación"];
    allFileLpLocs = [...new Set(
      rows.map(r => String(r[ubicCol] ?? "").trim()).filter(u => u !== "" && isLP(u))
    )].sort((a,b) => a.localeCompare(b, "es", {numeric:true}));

    lpCustomDest.clear();
    fileName = f.name.replace(/\.(csv|xlsx|xls|xlsm|xlsb|ods)$/i, "");
    $("fileInfo").hidden = false;
    $("fileInfo").textContent = `${f.name}: ${rows.length.toLocaleString("es")} filas cargadas.`;
    buildFilters();
  }catch(e){
    $("filters").hidden = $("out").hidden = $("fileInfo").hidden = true;
    $("error").hidden = false;
    $("error").textContent = e.message || "No se pudo leer el archivo.";
  }
}

/* ---------- Lista desplegable con selección múltiple ---------- */
function multiSelect(root, label, values, onChange, labelOf = v => v === "" ? "(vacío)" : v, ph = "Buscar…", emptyTitle = "Seleccionar…"){
  const selected = new Set();
  root.innerHTML = `<button type="button" class="ms-trigger" aria-expanded="false"><span class="t"></span><span aria-hidden="true">▾</span></button>
    <div class="ms-panel" hidden>
      <input type="search" class="field" placeholder="${ph}" aria-label="Buscar en ${label}">
      <div class="ms-bar"><button type="button" class="btn-sm" data-a="all">Todas</button><button type="button" class="btn-sm" data-a="none">Ninguna</button></div>
      <div class="ms-list"></div>
    </div>`;
  const btn = root.querySelector("button"), panel = root.querySelector(".ms-panel"),
        search = root.querySelector("input"), list = root.querySelector(".ms-list"),
        title = root.querySelector(".t");
  const updateLabelOnly = () => {
    title.textContent = selected.size === 0 ? emptyTitle :
      selected.size === values.length ? `Todas (${values.length})` : `${selected.size} de ${values.length}`;
  };
  const refreshTitle = () => {
    updateLabelOnly();
    onChange();
  };
  const render = () => {
    const q = norm(search.value);
    list.innerHTML = "";
    values.filter(v => norm(labelOf(v)).includes(q)).forEach(v => {
      const l = document.createElement("label");
      const c = document.createElement("input");
      c.type = "checkbox"; c.checked = selected.has(v);
      c.onchange = () => { c.checked ? selected.add(v) : selected.delete(v); refreshTitle(); };
      l.append(c, document.createTextNode(labelOf(v)));
      list.append(l);
    });
    if (!list.children.length) list.innerHTML = '<p class="hint" style="margin:6px">Sin resultados.</p>';
  };
  btn.onclick = () => { panel.hidden = !panel.hidden; btn.setAttribute("aria-expanded", !panel.hidden); if(!panel.hidden) search.focus(); };
  search.oninput = render;
  panel.querySelectorAll("[data-a]").forEach(b => b.onclick = () => {
    const q = norm(search.value);
    values.filter(v => norm(labelOf(v)).includes(q)).forEach(v => b.dataset.a === "all" ? selected.add(v) : selected.delete(v));
    render(); refreshTitle();
  });
  document.addEventListener("click", e => { if (!root.contains(e.target)) { panel.hidden = true; btn.setAttribute("aria-expanded","false"); } });
  root.addEventListener("keydown", e => { if (e.key === "Escape") { panel.hidden = true; btn.focus(); } });
  selected.setValues = nv => {
    values = nv;
    [...selected].forEach(v => { if (!nv.includes(v)) selected.delete(v); });
    search.value = "";
    render();
    updateLabelOnly();
  };
  render();
  updateLabelOnly();
  return selected;
}

const unique = col => [...new Set(rows.map(r => String(r[idx[col]]).trim()))].sort((a,b)=>a.localeCompare(b,"es",{numeric:true}));

function buildFilters(){
  $("filters").hidden = $("out").hidden = false;
  $("done").hidden = true;
  $("dest").onchange = update;
  selTipo = selUbic = selProd = null;
  selTipo = multiSelect($("msTipo"), "Tipo Alm.", unique("Tipo Alm."), () => {
    if (selUbic) {
      selUbic.setValues(ubicsFor());
      if (selProd) selProd.setValues(prodsFor());
    }
    update();
  });
  selUbic = multiSelect($("msUbic"), "Ubicación", ubicsFor(), () => {
    if (selProd) selProd.setValues(prodsFor());
    update();
  });
  selProd = multiSelect($("msProd"), "Producto", prodsFor(), update, k => prodLabel(k), "Número o descripción…", "Todos los productos");
  update();
}

const ubicsFor = () => [...new Set(rows.filter(r => selTipo.has(String(r[idx["Tipo Alm."]]).trim()))
  .map(r => String(r[idx["Ubicación"]]).trim()))].sort((a,b) => a.localeCompare(b,"es",{numeric:true}));

const byTipoUbic = () => rows.filter(r => selTipo.has(String(r[idx["Tipo Alm."]]).trim()) && selUbic.has(String(r[idx["Ubicación"]]).trim()));
const prodsFor = () => {
  const m = new Map();
  byTipoUbic().forEach(r => {
    const k = String(cleanItem(r[idx["Nro. Item"]]));
    if (k !== "" && !m.get(k)) m.set(k, String(r[idx["Descripción"]]).trim());
  });
  prodDesc = m;
  return [...m.keys()].sort((a,b) => a.localeCompare(b,"es",{numeric:true}));
};
const prodLabel = k => prodDesc.get(k) ? `${k} – ${prodDesc.get(k)}` : k;

const isLP = u => /^(env|ela)/i.test(u);

function activeItemGroups(sourceRows = filtered()){
  const groups = new Map();
  sourceRows.forEach(r => {
    const st = toNumber(r[idx["Stock"]]);
    if (typeof st !== "number" || st === 0) return;
    const item = String(cleanItem(r[idx["Nro. Item"]]));
    if (!groups.has(item)) groups.set(item, []);
    groups.get(item).push({
      item,
      desc: r[idx["Descripción"]],
      um: r[idx["UM"]],
      ubic: String(r[idx["Ubicación"]]).trim(),
      lote: r[idx["Lote"]],
      st,
      fin: st
    });
  });
  return groups;
}

function itemsWithoutLP(sourceRows = filtered()){
  const missingItems = [];
  activeItemGroups(sourceRows).forEach((lines, item) => {
    if (!lines.some(l => isLP(l.ubic))) {
      const desc = String(lines[0]?.desc ?? "").trim();
      missingItems.push({ item, desc });
    }
  });
  return missingItems.sort((a,b) => a.item.localeCompare(b.item, "es", {numeric:true}));
}

function renderLpFallback(currentRows = filtered()){
  const box = $("lpFallbackBox");
  const list = $("lpFallbackList");
  const isLpSelected = $("dest").value === "__LP__";

  if (!isLpSelected || selTipo.size === 0 || selUbic.size === 0) {
    box.hidden = true;
    list.innerHTML = "";
    return true;
  }

  const missingItems = itemsWithoutLP(currentRows);
  const activeMissingSet = new Set(missingItems.map(m => m.item));
  [...lpCustomDest.keys()].forEach(k => {
    if (!activeMissingSet.has(k)) lpCustomDest.delete(k);
  });

  if (!missingItems.length) {
    box.hidden = true;
    list.innerHTML = "";
    return true;
  }

  box.hidden = false;
  list.innerHTML = "";

  if (!allFileLpLocs.length) {
    list.innerHTML = '<p class="text-xs font-medium text-red-700 dark:text-red-300">No se encontraron ubicaciones que empiecen con ELA o ENV en el archivo cargado.</p>';
    return false;
  }

  let allAssigned = true;

  missingItems.forEach(({ item, desc }) => {
    const row = document.createElement("div");
    row.className = "flex flex-col gap-1.5 rounded-lg border border-amber-200/90 bg-white/80 p-2.5 dark:border-amber-800/60 dark:bg-slate-900/70 sm:flex-row sm:items-center sm:justify-between sm:gap-3";

    const info = document.createElement("div");
    info.className = "min-w-0 flex-1";
    info.innerHTML = `<span class="text-sm font-semibold text-slate-900 dark:text-slate-100">${item}</span>` +
      (desc ? ` <span class="text-xs text-slate-600 dark:text-slate-400">– ${desc}</span>` : "");

    const sel = document.createElement("select");
    sel.className = "field sm:w-60";
    sel.setAttribute("aria-label", `Destino ELA/ENV para ${item}`);

    const phOpt = new Option("Elegir ELA o ENV…", "");
    phOpt.disabled = true;
    sel.add(phOpt);

    allFileLpLocs.forEach(loc => {
      sel.add(new Option(loc, loc));
    });

    const saved = lpCustomDest.get(item) || "";
    if (saved && allFileLpLocs.includes(saved)) {
      sel.value = saved;
    } else {
      sel.value = "";
      allAssigned = false;
    }

    sel.onchange = () => {
      if (sel.value) {
        lpCustomDest.set(item, sel.value);
      } else {
        lpCustomDest.delete(item);
      }
      update();
    };

    row.append(info, sel);
    list.append(row);
  });

  return allAssigned;
}

function refreshDest(){
  const d = $("dest"), prev = d.value;
  const locs = [...new Set(byTipoUbic().map(r => String(r[idx["Ubicación"]]).trim()))].filter(Boolean)
    .sort((a,b) => a.localeCompare(b,"es",{numeric:true}));
  d.innerHTML = '<option value="" disabled selected>Seleccionar…</option><option value="__none__">No mover los sobrantes</option>';
  if (locs.some(isLP) || allFileLpLocs.length > 0) d.add(new Option("Linea Productiva", "__LP__"));
  locs.filter(u => !isLP(u)).forEach(u => d.add(new Option(u, u)));
  if (prev && [...d.options].some(o => o.value === prev)) d.value = prev;
}

function filtered(){
  return rows.filter(r => selTipo.has(String(r[idx["Tipo Alm."]]).trim()) && selUbic.has(String(r[idx["Ubicación"]]).trim())
    && (selProd.size === 0 || selProd.has(String(cleanItem(r[idx["Nro. Item"]])))));
}
function update(){
  if (!selTipo || !selUbic || !selProd) return;
  refreshDest();
  const currentRows = filtered();
  const lpReady = renderLpFallback(currentRows);
  const ready = selTipo.size > 0 && selUbic.size > 0 && $("dest").value !== "" && lpReady;
  $("gen").disabled = !ready;
  $("count").textContent = ready ? `${currentRows.length.toLocaleString("es")} filas coinciden con tu selección.` : "";
}

/* ---------- Generar Excel ---------- */
const IT_HEAD = ["Nro. Item","Descripción","Stock","UM","Ubicación","Lote","Ubicacion Final","Lote destino"];
const NC_HEAD = IT_HEAD.slice(0, 6);

function coverNegatives(dest){
  const LP = dest === "__LP__";
  const groups = activeItemGroups();
  const out = [], left = [], fin = []; let uncovered = 0, before = 0, removed = 0, created = 0;

  groups.forEach((lines, item) => {
    let target = dest;
    if (LP) {
      const sum = {};
      lines.filter(l => l.st > 0 && isLP(l.ubic)).forEach(l => sum[l.ubic] = (sum[l.ubic] || 0) + l.st);
      const best = Object.keys(sum).sort((a,b) => sum[b] - sum[a])[0];
      target = best || (lines.find(l => isLP(l.ubic)) || {}).ubic || lpCustomDest.get(item) || "";
    }
    const pos = lines.filter(l => l.st > 0).sort((a,b) => ((a.ubic === target) - (b.ubic === target)) || b.st - a.st);
    const push = (p, qty, to, ld = p.lote) => out.push([itemOut(p.item), p.desc, qty, p.um, p.ubic, p.lote, to, ld]);
    lines.filter(l => l.st < 0).forEach(n => {
      let need = r6(-n.st);
      for (const p of pos) {
        if (need <= 0) break;
        if (p.st <= 0 || (p.ubic === n.ubic && String(p.lote).trim() === String(n.lote).trim())) continue;
        const q = Math.min(p.st, need);
        push(p, q, n.ubic, n.lote);
        p.st = r6(p.st - q); need = r6(need - q);
        p.fin = r6(p.fin - q); n.fin = r6(n.fin + q);
      }
      if (need > 0) { uncovered++; left.push([itemOut(n.item), n.desc, -need, n.um, n.ubic, n.lote]); }
    });
    if (target) pos.forEach(p => {
      if (p.st > 0 && p.ubic !== target) {
        push(p, p.st, target);
        p.fin = r6(p.fin - p.st);
        const d = lines.find(l => l.ubic === target && l.lote === p.lote);
        if (d) d.fin = r6(d.fin + p.st); else lines.push({...p, ubic: target, st: 0, fin: p.st, isNew: true});
      }
    });
    lines.forEach(l => {
      if (l.isNew) created++; else { before++; if (r6(l.fin) === 0) removed++; }
      if (r6(l.fin) !== 0) fin.push([itemOut(l.item), l.desc, l.fin, l.um, l.ubic, l.lote]);
    });
  });
  return {out, left, fin, uncovered, before, removed, created};
}

$("gen").onclick = () => {
  const wb = XLSX.utils.book_new();

  const cols = KEEP.map(k => idx[k]);
  const stockPos = KEEP.indexOf("Stock"), itemPos = KEEP.indexOf("Nro. Item");
  const body = filtered().map(r => cols.map((c,i) => i === stockPos ? toNumber(r[c]) : i === itemPos ? itemOut(cleanItem(r[c])) : r[c]));
  const wsF = XLSX.utils.aoa_to_sheet([KEEP, ...body]);
  wsF["!cols"] = KEEP.map((k,i) => ({wch: Math.min(40, Math.max(k.length, ...body.slice(0,500).map(r => String(r[i]).length)) + 2)}));
  XLSX.utils.book_append_sheet(wb, wsF, "Stock Filtros");

  let dv = $("dest").value;
  dv = dv === "__none__" ? "" : dv;
  const res = coverNegatives(dv);
  const wsI = XLSX.utils.aoa_to_sheet([IT_HEAD, ...res.out]);
  wsI["!cols"] = IT_HEAD.map((k,i) => ({wch: Math.min(40, Math.max(k.length, ...res.out.slice(0,500).map(r => String(r[i]).length)) + 2)}));
  XLSX.utils.book_append_sheet(wb, wsI, "IT Negativos");

  const wsN = XLSX.utils.aoa_to_sheet([NC_HEAD, ...res.left]);
  wsN["!cols"] = NC_HEAD.map((k,i) => ({wch: Math.min(40, Math.max(k.length, ...res.left.slice(0,500).map(r => String(r[i]).length)) + 2)}));
  XLSX.utils.book_append_sheet(wb, wsN, "Negativos sin cubrir");

  const wsS = XLSX.utils.aoa_to_sheet([NC_HEAD, ...res.fin]);
  wsS["!cols"] = NC_HEAD.map((k,i) => ({wch: Math.min(40, Math.max(k.length, ...res.fin.slice(0,500).map(r => String(r[i]).length)) + 2)}));
  XLSX.utils.book_append_sheet(wb, wsS, "Stock final");

  const d = new Date(), pad = n => String(n).padStart(2, "0");
  const outName = `Stock procesado ${pad(d.getDate())}-${pad(d.getMonth() + 1)}-${d.getFullYear()}.xlsx`;
  XLSX.writeFile(wb, outName);
  $("done").hidden = false;
  const nf = n => n.toLocaleString("es");
  $("done").textContent =
    `Se eliminaron ${nf(res.removed)} filas del stock por cubrir negativos (de ${nf(res.before)} a ${nf(res.fin.length)} filas).` +
    `\nIT Negativos tiene ${nf(res.out.length)} filas. ` +
    (res.uncovered ? `${nf(res.uncovered)} negativos no se pudieron cubrir del todo; están en la hoja Negativos sin cubrir.` : "Todos los negativos quedaron cubiertos.") +
    `\nGuardado como ${outName}.`;
};

/* ---------- Eventos de carga ---------- */
$("file").onchange = e => loadFile(e.target.files[0]);
const drop = $("drop");
["dragenter","dragover"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave","drop"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", e => loadFile(e.dataTransfer.files[0]));