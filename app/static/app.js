/* Ведомость вызывных листов — клиентская логика */
"use strict";

let STATE = { month: null, data: null };

const $ = (sel) => document.querySelector(sel);

async function api(path, opts = {}) {
  const res = await fetch(path, opts);
  const ctype = res.headers.get("Content-Type") || "";
  if (!ctype.includes("application/json")) {
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res;
  }
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
  return data;
}

function fmtHM(min) {
  if (min === null || min === undefined) return "";
  const h = Math.floor(min / 60), m = min % 60;
  return `${h}:${String(m).padStart(2, "0")}`;
}

function roundHalfUp(x, nd) {
  const f = Math.pow(10, nd);
  return Math.floor(Math.abs(x) * f + 0.5) / f * (x >= 0 ? 1 : -1);
}

/* ---------------------------------------------------------------- months */
async function loadMonths() {
  const d = await api("/api/months");
  const sel = $("#monthSelect");
  sel.innerHTML = "";
  const months = d.months.map((m) => m.month);
  let cur = STATE.month || d.current_default;
  if (!months.includes(cur) && months.length) cur = months[0];
  STATE.month = cur;
  for (const m of months) {
    const opt = document.createElement("option");
    opt.value = m.month;
    const days = d.months.find((x) => x.month === m.month);
    opt.textContent = `${monthLabel(m.month)} (${days ? days.days : 0} дн.)`;
    sel.appendChild(opt);
  }
  if (!months.length) {
    const opt = document.createElement("option");
    opt.value = d.current_default;
    opt.textContent = monthLabel(d.current_default) + " (пусто)";
    sel.appendChild(opt);
    STATE.month = d.current_default;
  }
  sel.value = STATE.month;
  await loadMonth();
}

function monthLabel(key) {
  const names = { 1: "Январь", 2: "Февраль", 3: "Март", 4: "Апрель", 5: "Май", 6: "Июнь",
    7: "Июль", 8: "Август", 9: "Сентябрь", 10: "Октябрь", 11: "Ноябрь", 12: "Декабрь" };
  const [y, m] = key.split("-");
  return `${names[parseInt(m, 10)]} ${y}`;
}

async function loadMonth() {
  if (!STATE.month) return;
  const d = await api(`/api/month?key=${encodeURIComponent(STATE.month)}`);
  STATE.data = d;
  renderDays(d);
  renderLedger(d, "pav1", $("#ledger1"), $("#pav1Title"));
  renderLedger(d, "pav2", $("#ledger2"), $("#pav2Title"));
  renderWarnings(d);
  $("#btnDownload").disabled = !d.days.some((ds) =>
    d.pav1.rows.some((r) => r.values[ds] !== undefined) ||
    d.pav2.rows.some((r) => r.values[ds] !== undefined) ||
    Object.keys(d.pav1.shift.values).length || Object.keys(d.pav2.shift.values).length);
}

/* ------------------------------------------------------------ uploaded days */
function renderDays(d) {
  const t = $("#daysTable");
  const byDate = {};
  for (const f of d.files) {
    (byDate[f.date] = byDate[f.date] || []).push(f);
  }
  const dates = Object.keys(byDate).sort();
  let html = "<tr><th>Дата</th><th>Файл</th><th>Павильон 1 (АСБ-1)</th><th>Павильон 2 (АСБ-2)</th><th></th></tr>";
  if (!dates.length) html += `<tr><td colspan="5" style="color:var(--muted)">Нет загруженных файлов за ${d.label}. Загрузите вызывные листы в разделе 1.</td></tr>`;
  for (const ds of dates) {
    for (const f of byDate[ds]) {
      const rec = (d.days_detail || []).find ? null : null;
      html += `<tr>
        <td><b>${ds.slice(8, 10)}.${ds.slice(5, 7)}</b></td>
        <td>${escapeHtml(f.source_file || "")}</td>
        <td>${pavSummary(d, ds, 1)}</td>
        <td>${pavSummary(d, ds, 2)}</td>
        <td><button class="btn btn-sm btn-danger" data-del="${ds}" data-pav="${f.pavilion}" title="Удалить данные дня">✕</button></td>
      </tr>`;
    }
  }
  t.innerHTML = html;
  t.querySelectorAll("button[data-del]").forEach((b) => {
    b.addEventListener("click", async () => {
      if (!confirm(`Удалить накопленные данные за ${b.dataset.del} (павильон ${b.dataset.pav})?`)) return;
      const qs = new URLSearchParams({ month: STATE.month, date: b.dataset.del, pavilion: b.dataset.pav });
      await api(`/api/day?${qs}`, { method: "DELETE" });
      await Promise.all([loadMonths(), loadMonth()]);
    });
  });
}

function pavSummary(d, ds, pav) {
  // сводка из строк ведомости за день
  const sheet = pav === 1 ? d.pav1 : d.pav2;
  const parts = [];
  let total = 0;
  for (const r of sheet.rows) {
    const v = r.values[ds];
    if (v) { parts.push(`${r.name}: ${v}`); total += v; }
  }
  const shift = sheet.shift.values[ds];
  if (shift) parts.push(`смена: ${fmtHM(shift)}`);
  return parts.length ? escapeHtml(parts.join(", ")) : '<span style="color:var(--muted)">—</span>';
}

/* ------------------------------------------------------------------ ledger */
function renderLedger(d, pavKey, table, titleEl) {
  const sheet = d[pavKey];
  const days = d.days;
  titleEl.textContent = sheet.sheet;

  const dayNums = days.map((ds) => ds.slice(8, 10));
  let html = "<tr><th class='rowname'>Наим / мин</th>";
  dayNums.forEach((n, i) => { html += `<th title="${days[i]}">${n}</th>`; });
  html += "<th>Всего</th><th></th></tr>";

  const sheetPrefix = sheet.sheet.split(" ")[0]; // 'АСБ-1' / 'АСБ-2'

  sheet.rows.forEach((r, ri) => {
    let rowTotal = 0;
    let cells = "";
    days.forEach((ds) => {
      const v = r.values[ds];
      const manual = r.manual[ds];
      if (v !== undefined) rowTotal += v;
      cells += v !== undefined
        ? `<td class="${manual ? "manual" : "auto"}" data-sheet="${sheetPrefix}" data-row="${escapeAttr(r.name)}" data-date="${ds}" title="${ds}${manual ? " (ручная корректировка)" : ""}">${v}</td>`
        : `<td class="empty" data-sheet="${sheetPrefix}" data-row="${escapeAttr(r.name)}" data-date="${ds}" title="${ds}">·</td>`;
    });
    const orderBtns = pavKey === "pav2"
      ? `<span class="rowbtns"><button data-up="${ri}" title="Выше">▲</button><button data-down="${ri}" title="Ниже">▼</button></span>`
      : "";
    html += `<tr><td class="rowname" title="${escapeAttr(r.name)}">${escapeHtml(r.name)}${orderBtns}</td>${cells}<td><b>${rowTotal || ""}</b></td><td></td></tr>`;
  });

  // Всего по дням
  let totalCells = "";
  let grand = 0;
  days.forEach((ds) => {
    let s = 0;
    sheet.rows.forEach((r) => { if (r.values[ds] !== undefined) s += r.values[ds]; });
    grand += s;
    totalCells += `<td>${s || ""}</td>`;
  });
  html += `<tr class="totalrow"><td class="colname">Всего</td>${totalCells}<td><b>${grand || ""}</b></td><td></td></tr>`;

  // Продолжительность смены
  let shiftCells = "", shiftTotal = 0, shiftsCount = 0;
  days.forEach((ds) => {
    const v = sheet.shift.values[ds];
    if (v !== undefined) { shiftTotal += v; shiftsCount += 1; }
    const manual = sheet.shift.manual[ds];
    shiftCells += v !== undefined
      ? `<td class="${manual ? "manual" : "auto"}" data-sheet="${sheetPrefix}" data-row="__shift__" data-date="${ds}" title="${ds} — продолжительность смены">${v}</td>`
      : `<td class="empty" data-sheet="${sheetPrefix}" data-row="__shift__" data-date="${ds}" title="${ds}">·</td>`;
  });
  html += `<tr class="shiftrow"><td class="colname">Продолжительность смены</td>${shiftCells}<td><b>${shiftTotal || ""}</b></td><td></td></tr>`;

  // Количество смен
  let countCells = "";
  let countSum = 0;
  days.forEach((ds) => {
    const v = sheet.shift.values[ds];
    if (v !== undefined) {
      const c = roundHalfUp(v / 600, 1);
      countSum += c;
      countCells += `<td>${c.toFixed(1)}</td>`;
    } else countCells += `<td class="empty">·</td>`;
  });
  html += `<tr><td class="colname">Количество смен</td>${countCells}<td><b>${countSum ? countSum.toFixed(1) : ""}</b></td><td></td></tr>`;

  table.innerHTML = html;

  // клик по ячейке — ручная корректировка
  table.querySelectorAll("td.auto, td.manual").forEach((td) => {
    td.addEventListener("click", () => startEdit(td, sheetPrefix));
  });
  // стрелки сортировки строк АСБ-2
  table.querySelectorAll("button[data-up]").forEach((b) => {
    b.addEventListener("click", () => moveRow(pavKey, parseInt(b.dataset.up, 10), -1));
  });
  table.querySelectorAll("button[data-down]").forEach((b) => {
    b.addEventListener("click", () => moveRow(pavKey, parseInt(b.dataset.down, 10), +1));
  });
}

function startEdit(td, sheetPrefix) {
  if (td.querySelector("input")) return;
  const old = td.textContent.trim();
  const isShift = td.dataset.row === "__shift__";
  const input = document.createElement("input");
  input.type = "number";
  input.min = "0";
  input.step = "5";
  input.value = old === "·" || old === "" ? "" : old;
  td.textContent = "";
  td.appendChild(input);
  input.focus();
  input.select();

  let done = false;
  async function save() {
    if (done) return; done = true;
    const raw = input.value.trim();
    let minutes = null;
    if (raw !== "") {
      minutes = parseInt(raw, 10);
      if (isNaN(minutes) || minutes < 0) { alert("Введите целое число минут или оставьте пусто для сброса"); cancel(); return; }
    }
    try {
      await api("/api/override", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          month: STATE.month, sheet: sheetPrefix, row: td.dataset.row,
          date: td.dataset.date, minutes: minutes,
          note: isShift ? "смена" : "ручная корректировка",
        }),
      });
      await loadMonth();
    } catch (e) {
      alert("Ошибка сохранения: " + e.message);
      cancel();
    }
  }
  function cancel() {
    if (done) return; done = true;
    td.textContent = old === "" ? "·" : old;
    td.className = old === "" || old === "·" ? "empty" : (td.classList.contains("manual") ? "manual" : "auto");
  }
  input.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter") { ev.preventDefault(); save(); }
    if (ev.key === "Escape") { ev.preventDefault(); cancel(); }
  });
  input.addEventListener("blur", save);
}

async function moveRow(pavKey, index, dir) {
  const sheet = STATE.data[pavKey];
  const names = sheet.rows.map((r) => r.name);
  const j = index + dir;
  if (j < 0 || j >= names.length) return;
  [names[index], names[j]] = [names[j], names[index]];
  await api("/api/row_order", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ month: STATE.month, sheet: sheet.sheet.split(" ")[0], names }),
  });
  await loadMonth();
}

/* ---------------------------------------------------------------- warnings */
function renderWarnings(d) {
  const box = $("#warnings");
  const items = (d.warnings || []).slice();
  if (!items.length) {
    box.innerHTML = `<div style="color:var(--muted)">Нет предупреждений за ${d.label}.</div>`;
    return;
  }
  box.innerHTML = items.map((w) =>
    `<div class="witem"><span class="wdate">${w.date.slice(8, 10)}.${w.date.slice(5, 7)} пав${w.pavilion}</span>` +
    `<span class="wfile">${escapeHtml(w.file || "")}</span>${escapeHtml(w.text)}</div>`).join("");
}

/* ------------------------------------------------------------------ upload */
async function uploadFiles(fileList) {
  const files = Array.from(fileList);
  if (!files.length) return;
  const status = $("#uploadStatus");
  const resultsBox = $("#uploadResults");
  status.innerHTML = `<span class="status-ok">Обработка ${files.length} файл(ов)…</span>`;
  resultsBox.innerHTML = "";
  const fd = new FormData();
  files.forEach((f) => fd.append("files", f));
  try {
    const res = await fetch("/api/upload", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
    let html = "";
    let monthsTouched = new Set();
    for (const r of data.results) {
      if (r.ok) {
        monthsTouched.add(r.month);
        const pav = r.pavilions.map((p) => {
          const rows = Object.entries(p.row_minutes).map(([k, v]) => `${k}: ${v}`).join(", ") || "нет активностей";
          return `<div class="fdetail"><span class="badge p${p.pavilion}">пав${p.pavilion}</span> ${rows} · смена ${fmtHM(p.shift_minutes)}</div>`;
        }).join("");
        const warns = (r.warnings || []).map((w) => `<div class="fwarn">⚠ ${escapeHtml(w)}</div>`).join("");
        html += `<div class="upitem ok"><span class="fname">✔ ${escapeHtml(r.file)}</span>
          <span class="badge">${r.date}</span>${pav}${warns}</div>`;
      } else {
        const warns = (r.warnings || []).map((w) => `<div class="fwarn">⚠ ${escapeHtml(w)}</div>`).join("");
        html += `<div class="upitem err"><span class="fname">✖ ${escapeHtml(r.file)}</span>
          <div class="fdetail status-err">${escapeHtml(r.error || "ошибка обработки")}</div>${warns}</div>`;
      }
    }
    resultsBox.innerHTML = html;
    status.innerHTML = `<span class="status-ok">Готово.</span>`;
    await loadMonths();
    if (STATE.month && monthsTouched.size) {
      // показать месяц с загруженными данными (первый из затронутых)
      STATE.month = Array.from(monthsTouched)[0];
      $("#monthSelect").value = STATE.month;
    }
    await loadMonth();
  } catch (e) {
    status.innerHTML = `<span class="status-err">Ошибка: ${escapeHtml(e.message)}</span>`;
  }
}

/* ------------------------------------------------------------------- misc */
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
function escapeAttr(s) { return escapeHtml(s); }

/* -------------------------------------------------------------------- init */
document.addEventListener("DOMContentLoaded", () => {
  $("#monthSelect").addEventListener("change", (e) => {
    STATE.month = e.target.value;
    loadMonth();
  });
  $("#btnRefresh").addEventListener("click", () => loadMonths());
  $("#btnDownload").addEventListener("click", () => {
    if (!STATE.month) return;
    window.location.href = `/api/download?key=${encodeURIComponent(STATE.month)}`;
  });
  $("#fileInput").addEventListener("change", (e) => {
    uploadFiles(e.target.files);
    e.target.value = "";
  });
  const dz = $("#dropZone");
  ["dragenter", "dragover"].forEach((ev) =>
    dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("dragover"); }));
  ["dragleave", "drop"].forEach((ev) =>
    dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("dragover"); }));
  dz.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files.length) uploadFiles(e.dataTransfer.files);
  });
  loadMonths().catch((e) => {
    $("#uploadStatus").innerHTML = `<span class="status-err">Ошибка загрузки: ${escapeHtml(e.message)}</span>`;
  });
});