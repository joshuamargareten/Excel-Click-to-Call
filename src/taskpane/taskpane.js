/* global Office, Excel */

const GLOBAL_INIT_FLAG = "__C2C_INITIALIZED__";

// storage keys
const MODE_KEY = "c2c_mode";      // "url" | "tel"
const TPL_KEY = "c2c_tpl";

let SHEET_INDEX = null;          // { headers: string[], rows: RowItem[] }
let LAST_INDEX_AT = 0;
let INDEXING = false;
let PENDING_QUERY = "";

let LAST_RESULTS = [];

let LAST_CALL_URL = "";
let LAST_CALL_AT = 0;

const INDEX_STALE_MS = 120000; // 2 minutes
const MAX_RESULTS = 30;

Office.onReady(() => {
  if (window[GLOBAL_INIT_FLAG]) return;
  window[GLOBAL_INIT_FLAG] = true;

  wireUI();
  loadSettings();
});

function $(id) { return document.getElementById(id); }

function bindOnce(el, eventName, key, handler) {
  if (!el) return;
  const marker = `__c2c_bound_${eventName}_${key}`;
  if (el[marker]) return;
  el[marker] = true;
  el.addEventListener(eventName, handler);
}

function showPopover() {
  const pop = $("popover");
  if (pop) pop.classList.remove("hidden");
}
function hidePopover() {
  const pop = $("popover");
  if (pop) pop.classList.add("hidden");
}
function setPopoverHint(text) {
  const el = $("popoverHint");
  if (el) el.textContent = text;
}

/* ------------------------- Mode helpers ------------------------- */

function getMode() {
  return localStorage.getItem(MODE_KEY) || "url";
}

function setMode(mode) {
  localStorage.setItem(MODE_KEY, mode);
  applyModeToUI();
}

function applyModeToUI() {
  const mode = getMode();
  const isTel = mode === "tel";

  // switch state
  if ($("modeTel")) $("modeTel").checked = isTel;

  // hide/show URL template area
  const wrap = $("tplWrap");
  if (wrap) {
    if (isTel) wrap.classList.add("hidden");
    else wrap.classList.remove("hidden");
  }
}

function wireUI() {
  // URL template changes (kept same behavior)
  bindOnce($("tpl"), "change", "tpl_change", saveSettings);

  // TEL switch
  bindOnce($("modeTel"), "change", "mode_change", () => {
    const on = $("modeTel").checked;
    setMode(on ? "tel" : "url");
  });

  // Keypad -> main input (delegated)
  const padEl = document.querySelector(".pad");
  bindOnce(padEl, "click", "pad_delegate", (ev) => {
    const btn = ev.target.closest("button[data-k]");
    if (!btn) return;
    ev.preventDefault();
    ev.stopPropagation();

    $("mainInput").value += btn.getAttribute("data-k");
    $("mainInput").focus();
    handleMainInputChange();
  });

  bindOnce($("dialBk"), "click", "dial_bk", (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    const v = $("mainInput").value;
    $("mainInput").value = v.slice(0, -1);
    $("mainInput").focus();
    handleMainInputChange();
  });

  bindOnce($("dialClear"), "click", "dial_clear", (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    $("mainInput").value = "";
    $("mainInput").focus();
    handleMainInputChange();
  });

  bindOnce($("dialCall"), "click", "dial_call", async (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    const raw = ($("mainInput").value || "").trim();
    const d = digitsOnly(raw);
    if (!d) return;
    await triggerCall(d);
  });

  bindOnce($("callSelected"), "click", "call_selected", async (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    await callSelectedCell();
  });

  // Main input: debounce -> index -> search -> popover
  let t = null;
  bindOnce($("mainInput"), "input", "main_input", () => {
    clearTimeout(t);
    t = setTimeout(handleMainInputChange, 150);
  });

  // Enter = call (if digits exist)
  bindOnce($("mainInput"), "keydown", "main_enter", async (ev) => {
    if (ev.key !== "Enter") return;
    const raw = ($("mainInput").value || "").trim();
    const d = digitsOnly(raw);
    if (d.length > 0) {
      ev.preventDefault();
      ev.stopPropagation();
      await triggerCall(d);
      hidePopover();
    }
  });

  // Popover interactions (delegated)
  bindOnce($("popoverList"), "click", "popover_click", async (ev) => {
    const btn = ev.target.closest("button[data-action]");
    if (btn) {
      ev.preventDefault();
      ev.stopPropagation();

      const action = btn.getAttribute("data-action");
      const idx = parseInt(btn.getAttribute("data-idx"), 10);
      const row = LAST_RESULTS[idx];
      if (!row) return;

      if (action === "select") {
        await selectRowFirstCell(row);
        renderRowDetail(row);
        hidePopover();
      }
      return;
    }

    const item = ev.target.closest(".popItem[data-idx]");
    if (!item) return;

    ev.preventDefault();
    ev.stopPropagation();

    const idx = parseInt(item.getAttribute("data-idx"), 10);
    const row = LAST_RESULTS[idx];
    if (!row) return;

    renderRowDetail(row);
    hidePopover();
  });

  // Clicking outside closes popover
  bindOnce(document, "mousedown", "doc_mousedown_close_pop", (ev) => {
    const wrap = document.querySelector(".inputWrap");
    if (!wrap) return;
    if (!wrap.contains(ev.target)) hidePopover();
  });

  // ESC closes popover
  bindOnce(document, "keydown", "doc_esc_close_pop", (ev) => {
    if (ev.key === "Escape") hidePopover();
  });

  // Detail click: call phone-like values inline
  bindOnce($("detail"), "click", "detail_click", async (ev) => {
    const link = ev.target.closest("a[data-num]");
    if (!link) return;
    ev.preventDefault();
    ev.stopPropagation();
    const d = link.getAttribute("data-num");
    if (!d) return;
    await triggerCall(d);
  });
}

async function handleMainInputChange() {
  const q = ($("mainInput").value || "").trim();
  if (!q) {
    renderPopoverEmpty("Start typing…");
    hidePopover();
    return;
  }

  showPopover();
  setPopoverHint("Indexing if needed…");

  await ensureIndex(q);
  runSearch(q);

  if (!LAST_RESULTS.length) {
    renderPopoverEmpty("No matches.");
    setPopoverHint("No matches");
  } else {
    setPopoverHint(`${LAST_RESULTS.length} match${LAST_RESULTS.length === 1 ? "" : "es"} shown`);
  }
}

function loadSettings() {
  const tpl = localStorage.getItem(TPL_KEY) || "https://pbx.example.com/click?to={{NUMBER}}";
  $("tpl").value = tpl;

  // default mode is URL
  const mode = localStorage.getItem(MODE_KEY) || "url";
  localStorage.setItem(MODE_KEY, mode);

  applyModeToUI();
}

function saveSettings() {
  localStorage.setItem(TPL_KEY, ($("tpl").value || "").trim());
}

/* ------------------------- Normalizers ------------------------- */

function digitsOnly(s) {
  return String(s || "").replace(/\D/g, "");
}

function noSpacesLower(s) {
  return String(s || "").toLowerCase().replace(/\s+/g, "");
}

function isDigitsOnlyIgnoringSpaces(qRaw) {
  const qNoSpaces = String(qRaw || "").replace(/\s+/g, "");
  return qNoSpaces.length > 0 && /^\d+$/.test(qNoSpaces);
}

/* ------------------------- Indexing + Search ------------------------- */

async function ensureIndex(queryForAfter) {
  const now = Date.now();
  const hasIndex = !!SHEET_INDEX;
  const stale = (now - LAST_INDEX_AT) > INDEX_STALE_MS;

  if (INDEXING) {
    PENDING_QUERY = queryForAfter || "";
    return;
  }

  if (!hasIndex || stale) {
    PENDING_QUERY = queryForAfter || "";
    await buildIndex();
  }
}

async function buildIndex() {
  INDEXING = true;
  setPopoverHint("Indexing active sheet…");

  try {
    SHEET_INDEX = await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getActiveWorksheet();
      const used = ws.getUsedRangeOrNullObject();
      used.load(["values", "rowCount", "columnCount"]);
      await context.sync();

      if (used.isNullObject || !used.values || used.rowCount < 2) {
        return { headers: [], rows: [] };
      }

      const values = used.values;

      const headers = values[0].map((h, i) => {
        const t = (h === null || h === undefined) ? "" : String(h).trim();
        return t ? t : `Column ${i + 1}`;
      });

      const MAX_ROWS = 10000;
      const MAX_COLS = 300;
      const rowCount = Math.min(used.rowCount, MAX_ROWS);
      const colCount = Math.min(used.columnCount, MAX_COLS);

      const rows = [];
      for (let r = 1; r < rowCount; r++) {
        const rowVals = [];
        for (let c = 0; c < colCount; c++) {
          const v = values[r][c];
          rowVals.push((v === null || v === undefined) ? "" : String(v));
        }

        const rowText = rowVals.join(" | ");
        const searchLower = rowText.toLowerCase();
        const searchNoSpacesLower = noSpacesLower(rowText);
        const searchDigits = digitsOnly(rowText);

        rows.push({
          rIndex: r,
          rowVals,
          searchLower,
          searchNoSpacesLower,
          searchDigits
        });
      }

      return { headers, rows };
    });

    LAST_INDEX_AT = Date.now();
  } catch {
    SHEET_INDEX = null;
  } finally {
    INDEXING = false;

    const q = (PENDING_QUERY || "").trim();
    PENDING_QUERY = "";
    if (q && SHEET_INDEX) runSearch(q);
  }
}

function runSearch(q) {
  if (!SHEET_INDEX) {
    LAST_RESULTS = [];
    renderPopoverEmpty("Indexing failed.");
    setPopoverHint("Indexing failed");
    return;
  }

  const qRaw = String(q || "").trim();
  if (!qRaw) {
    LAST_RESULTS = [];
    renderPopoverEmpty("Start typing…");
    return;
  }

  const qDigits = digitsOnly(qRaw);
  const qNoSpacesLower = noSpacesLower(qRaw);
  const numericMode = isDigitsOnlyIgnoringSpaces(qRaw);

  const matches = [];
  for (const row of SHEET_INDEX.rows) {
    let hit = false;

    if (numericMode) {
      if (qDigits.length >= 2 && row.searchDigits.includes(qDigits)) hit = true;
    } else {
      if (qNoSpacesLower.length >= 1 && row.searchNoSpacesLower.includes(qNoSpacesLower)) hit = true;
    }

    if (hit) {
      matches.push(row);
      if (matches.length >= MAX_RESULTS) break;
    }
  }

  LAST_RESULTS = matches;
  renderPopover(matches);
}

/* ------------------------- Popover Rendering ------------------------- */

function renderPopoverEmpty(text) {
  const list = $("popoverList");
  if (!list) return;
  list.innerHTML = `<div class="empty">${escapeHtml(text)}</div>`;
}

function renderPopover(rows) {
  const list = $("popoverList");
  if (!list) return;

  if (!rows.length) {
    renderPopoverEmpty("No matches.");
    return;
  }

  const html = rows.map((row, idx) => {
    const title = buildTitleFromRow(row);
    const sub = buildSubFromRow(row);

    return `
      <div class="popItem" data-idx="${idx}">
        <div class="popTop">${escapeHtml(title)}</div>
        <div class="popSub">${escapeHtml(sub)}</div>
        <div class="popActions">
          <button data-action="select" data-idx="${idx}" type="button">Select Cell</button>
        </div>
      </div>
    `;
  }).join("");

  list.innerHTML = html;
}

/* ------------------------- Detail Rendering ------------------------- */

function renderRowDetail(row) {
  const headers = SHEET_INDEX.headers;

  const fields = [];
  for (let i = 0; i < headers.length && i < row.rowVals.length; i++) {
    const raw = String(row.rowVals[i] || "").trim();
    if (!raw) continue;

    const d = digitsOnly(raw);
    const isCallable = d.length > 7;

    const valueHtml = isCallable
      ? `<a href="#" data-num="${escapeAttr(d)}">${escapeHtml(raw)}</a>`
      : `${escapeHtml(raw)}`;

    fields.push(`
      <div class="field">
        <div class="fieldH">${escapeHtml(headers[i])}</div>
        <div class="fieldV">${valueHtml}</div>
      </div>
    `);
  }

  $("detail").innerHTML = `
    <div class="fields">
      ${fields.length ? fields.join("") : `<div class="empty">No non-empty cells to display.</div>`}
    </div>
  `;
}

/* ------------------------- Excel actions ------------------------- */

async function selectRowFirstCell(row) {
  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getActiveWorksheet();
      const used = ws.getUsedRange();
      used.getCell(row.rIndex, 0).select();
      await context.sync();
    });
  } catch { }
}

async function callSelectedCell() {
  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["values"]);
      await context.sync();

      const v = range.values?.[0]?.[0];
      const raw = (v === null || v === undefined) ? "" : String(v).trim();
      const d = digitsOnly(raw);
      if (!d) return;

      await triggerCall(d);
    });
  } catch { }
}

/* ------------------------- Call trigger ------------------------- */

async function triggerCall(d) {
  const n = String(d || "").trim();
  if (!n) return;

  const mode = getMode();

  // TEL mode
  if (mode === "tel") {
    const href = `tel:${n}`;

    const now = Date.now();
    if (href === LAST_CALL_URL && (now - LAST_CALL_AT) < 1200) return;
    LAST_CALL_URL = href;
    LAST_CALL_AT = now;

    // trigger OS dialer / softphone
    const a = document.createElement("a");
    a.href = href;
    a.style.display = "none";
    document.body.appendChild(a);
    a.click();
    a.remove();
    return;
  }

  // URL mode (existing behavior)
  const tpl = ($("tpl").value || "").trim();
  if (!tpl || !tpl.includes("{{NUMBER}}")) return;

  const url = tpl.replaceAll("{{NUMBER}}", encodeURIComponent(n));

  const now = Date.now();
  if (url === LAST_CALL_URL && (now - LAST_CALL_AT) < 1200) return;
  LAST_CALL_URL = url;
  LAST_CALL_AT = now;

  try {
    await fetch(url, { method: "GET", mode: "no-cors", cache: "no-store" });
  } catch { }
}

/* ------------------------- Helpers ------------------------- */

function buildTitleFromRow(row) {
  for (const v of row.rowVals) {
    const t = String(v || "").trim();
    if (t) return t.length > 60 ? t.slice(0, 60) + "…" : t;
  }
  return "Row";
}

function buildSubFromRow(row) {
  const headers = SHEET_INDEX.headers;
  const vals = row.rowVals;

  const pairs = [];
  for (let i = 0; i < Math.min(vals.length, 12); i++) {
    const v = String(vals[i] || "").trim();
    if (!v) continue;
    pairs.push(`${headers[i]}: ${v}`);
    if (pairs.length >= 3) break;
  }
  return pairs.length ? pairs.join(" • ") : "";
}

function escapeHtml(s) {
  return String(s)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function escapeAttr(s) {
  return escapeHtml(s).replaceAll('"', "&quot;");
}
