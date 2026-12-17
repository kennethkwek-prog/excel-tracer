/* Excel Tracer v1 — trace precedents/dependents with a navigable list, arrows and highlights.
 * Arrows and highlights are drawn as shapes named "XTR_*" so they can always be found and removed.
 * Cell formatting is never changed.
 */
"use strict";

const PREFIX = "XTR_";
const SPLIT_LIMIT = 30;   // blocks with up to this many cells are listed cell by cell
const MAX_DRAWN = 150;    // cap on arrows drawn per trace
const COLOR = {
  prec: "#1F6FEB",        // precedent arrows / outlines
  dep: "#D9480F",         // dependent arrows / outlines
  origin: "#2DA44E",      // the traced cell
};

const state = {
  mode: "precedents",
  origin: null,           // { sheet, address, formula, text }
  items: [],
  sel: -1,
  history: [],            // [{ sheet, address, mode }]
  follow: false,
  draw: true,
  busy: false,
  suppressSelection: 0,   // ignore selection events we caused ourselves
  hasDependents: true,
};

const $ = (id) => document.getElementById(id);

/* ---------- startup ---------- */

Office.onReady(() => {
  state.hasDependents = Office.context.requirements.isSetSupported("ExcelApi", "1.15");
  if (!state.hasDependents) {
    $("btnDep").disabled = true;
    $("btnDep").title = "Needs a newer Excel build (ExcelApi 1.15).";
  }

  $("btnPrec").onclick = () => traceActive("precedents");
  $("btnDep").onclick = () => traceActive("dependents");
  $("btnClear").onclick = () => clearAll(true);
  $("btnBack").onclick = () => goBack();
  $("chkFollow").onchange = (e) => (state.follow = e.target.checked);
  $("chkDraw").onchange = (e) => {
    state.draw = e.target.checked;
    if (!state.draw) clearAll(false);
  };
  $("list").addEventListener("keydown", onListKey);

  // Keyboard shortcuts (shared runtime). Safe to skip if unsupported.
  try {
    Office.actions.associate("XTR_PRECEDENTS", () => fromShortcut("precedents"));
    Office.actions.associate("XTR_DEPENDENTS", () => fromShortcut("dependents"));
    Office.actions.associate("XTR_CLEAR", () => clearAll(true));
  } catch (e) {
    console.log("Shortcuts unavailable:", e);
  }

  Excel.run(async (ctx) => {
    ctx.workbook.onSelectionChanged.add(onSelectionChanged);
    await ctx.sync();
  }).catch((e) => console.log("Selection events unavailable:", e));
});

async function fromShortcut(mode) {
  try { await Office.addin.showAsTaskpane(); } catch (e) { /* older builds */ }
  await traceActive(mode);
}

let followTimer = null;
function onSelectionChanged() {
  if (state.suppressSelection > 0) { state.suppressSelection--; return; }
  if (!state.follow) return;
  clearTimeout(followTimer);
  followTimer = setTimeout(() => traceActive(state.mode, { keepHistory: true }), 250);
}

/* ---------- tracing ---------- */

async function traceActive(mode, opts = {}) {
  if (state.busy) return;
  if (mode === "dependents" && !state.hasDependents) return status("Dependents need a newer Excel build.", true);
  state.busy = true;
  setMode(mode);
  status("Tracing…");
  try {
    await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const cell = ctx.workbook.getActiveCell();
      sheet.load("name");
      cell.load("address,formulas,text,left,top,width,height");
      await ctx.sync();

      await removeShapes(ctx);

      const items = await getRelated(ctx, cell, mode);
      state.origin = {
        sheet: sheet.name,
        address: localAddr(cell.address),
        formula: String(cell.formulas[0][0]),
        text: String(cell.text[0][0]),
      };
      if (!opts.keepHistory && opts.pushFrom) state.history.push(opts.pushFrom);
      state.items = items;
      state.sel = items.length ? 0 : -1;

      if (state.draw) {
        await drawTrace(ctx, sheet, rectOf(cell), items, mode);
      }
    });
    render();
    const off = state.items.filter((i) => i.sheet !== state.origin.sheet).length;
    status(`${state.items.length} ${mode === "precedents" ? "precedent" : "dependent"}${state.items.length === 1 ? "" : "s"}` +
      (off ? ` · ${off} on other sheets` : ""));
  } catch (e) {
    console.error(e);
    status(errText(e), true);
  } finally {
    state.busy = false;
  }
}

/** Returns direct precedents/dependents as individual cells (or blocks if large). */
async function getRelated(ctx, cell, mode) {
  const wra = mode === "precedents" ? cell.getDirectPrecedents() : cell.getDirectDependents();
  wra.areas.load("items");
  try {
    await ctx.sync();
  } catch (e) {
    if (e.code === "ItemNotFound") return [];   // no precedents/dependents
    throw e;
  }

  const groups = wra.areas.items;
  for (const ra of groups) {
    ra.worksheet.load("name");
    ra.areas.load("items/address,items/cellCount,items/rowCount,items/columnCount");
  }
  await ctx.sync();

  const pending = [];
  for (const ra of groups) {
    const sheetName = ra.worksheet.name;
    for (const rng of ra.areas.items) {
      if (rng.cellCount <= SPLIT_LIMIT) {
        for (let r = 0; r < rng.rowCount; r++) {
          for (let c = 0; c < rng.columnCount; c++) {
            const one = rng.getCell(r, c);
            one.load("address,text,formulas,left,top,width,height");
            pending.push({ sheet: sheetName, range: one, block: false, count: 1 });
          }
        }
      } else {
        rng.load("address,left,top,width,height");
        pending.push({ sheet: sheetName, range: rng, block: true, count: rng.cellCount });
      }
    }
  }
  await ctx.sync();

  return pending.map((p) => ({
    sheet: p.sheet,
    address: localAddr(p.range.address),
    block: p.block,
    count: p.count,
    text: p.block ? `${p.count} cells` : String(p.range.text[0][0]),
    formula: p.block ? "" : String(p.range.formulas[0][0]),
    rect: rectOf(p.range),
  }));
}

/* ---------- drawing ---------- */

async function drawTrace(ctx, sheet, originRect, items, mode) {
  const shapes = sheet.shapes;
  const color = mode === "precedents" ? COLOR.prec : COLOR.dep;
  const created = { outlines: [], arrows: [], labels: [] };

  // Outline the traced cell
  created.outlines.push({ shape: addOutline(shapes, originRect, "O"), color: COLOR.origin });

  const local = items.filter((i) => i.sheet === sheet.name).slice(0, MAX_DRAWN);
  local.forEach((it, n) => {
    created.outlines.push({ shape: addOutline(shapes, it.rect, n), color });
    const line = arrowBetween(mode === "precedents" ? it.rect : originRect,
                              mode === "precedents" ? originRect : it.rect);
    if (line) {
      const s = shapes.addLine(line.x1, line.y1, line.x2, line.y2, Excel.ConnectorType.straight);
      s.name = `${PREFIX}A_${n}`;
      created.arrows.push(s);
    }
  });

  const off = items.filter((i) => i.sheet !== sheet.name).length;
  if (off) {
    const tb = shapes.addTextBox(`${mode === "precedents" ? "\u2190" : "\u2192"} ${off} on other sheet${off > 1 ? "s" : ""}`);
    tb.name = `${PREFIX}L_0`;
    tb.left = originRect.left + originRect.width + 4;
    tb.top = Math.max(0, originRect.top - 18);
    tb.width = 120;
    tb.height = 16;
    created.labels.push(tb);
  }
  await ctx.sync();   // create everything first (styling in the same batch can be rejected)

  try {
    for (const o of created.outlines) {
      o.shape.fill.clear();                       // no fill: clicks pass through to the cell
      o.shape.lineFormat.color = o.color;
      o.shape.lineFormat.weight = 2;
    }
    for (const a of created.arrows) {
      a.lineFormat.color = color;
      a.lineFormat.weight = 1.5;
      a.line.beginArrowheadStyle = Excel.ArrowheadStyle.oval;
      a.line.endArrowheadStyle = Excel.ArrowheadStyle.triangle;
    }
    for (const t of created.labels) {
      t.fill.clear();
      t.lineFormat.visible = false;
      t.textFrame.textRange.font.size = 9;
      t.textFrame.textRange.font.color = color;
    }
    await ctx.sync();
  } catch (e) {
    console.log("Styling partly failed:", e);
  }
}

function addOutline(shapes, rect, id) {
  const s = shapes.addGeometricShape(Excel.GeometricShapeType.rectangle);
  s.name = `${PREFIX}H_${id}`;
  s.left = rect.left;
  s.top = rect.top;
  s.width = Math.max(rect.width, 2);
  s.height = Math.max(rect.height, 2);
  return s;
}

/** Line from the centre of `from` to the border of `to`, so the arrowhead doesn't cover the value. */
function arrowBetween(from, to) {
  const x1 = from.left + from.width / 2, y1 = from.top + from.height / 2;
  const cx = to.left + to.width / 2, cy = to.top + to.height / 2;
  const dx = cx - x1, dy = cy - y1;
  if (Math.abs(dx) < 1 && Math.abs(dy) < 1) return null;
  const hw = to.width / 2, hh = to.height / 2;
  const s = Math.min(dx !== 0 ? hw / Math.abs(dx) : Infinity, dy !== 0 ? hh / Math.abs(dy) : Infinity);
  if (s >= 1) return null;   // source sits inside the target
  return { x1, y1, x2: cx - dx * s, y2: cy - dy * s };
}

async function removeShapes(ctx) {
  const sheets = ctx.workbook.worksheets;
  sheets.load("items/name");
  await ctx.sync();
  for (const ws of sheets.items) ws.shapes.load("items/name");
  await ctx.sync();
  let n = 0;
  for (const ws of sheets.items) {
    for (const s of ws.shapes.items) {
      if (s.name.startsWith(PREFIX)) { s.delete(); n++; }
    }
  }
  if (n) await ctx.sync();
  return n;
}

async function clearAll(announce) {
  try {
    let n = 0;
    await Excel.run(async (ctx) => { n = await removeShapes(ctx); });
    if (announce) status(n ? `Cleared ${n} arrow/highlight shape${n === 1 ? "" : "s"}.` : "Nothing to clear.");
  } catch (e) {
    status(errText(e), true);
  }
}

/* ---------- navigation ---------- */

async function goTo(item, retrace) {
  const from = state.origin ? { sheet: state.origin.sheet, address: state.origin.address, mode: state.mode } : null;
  try {
    state.suppressSelection = state.follow ? 1 : 0;   // our own select() must not trigger Follow
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(item.sheet);
      ws.activate();
      ws.getRange(item.address).select();
      await ctx.sync();
    });
    if (retrace) await traceActive(state.mode, { pushFrom: from });
  } catch (e) {
    status(errText(e), true);
  }
}

async function goBack() {
  const prev = state.history.pop();
  if (!prev) return;
  try {
    state.suppressSelection = state.follow ? 1 : 0;
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(prev.sheet);
      ws.activate();
      ws.getRange(prev.address).select();
      await ctx.sync();
    });
    await traceActive(prev.mode, { keepHistory: true });
  } catch (e) {
    status(errText(e), true);
  }
}

function onListKey(e) {
  if (!state.items.length && e.key !== "Backspace") return;
  if (e.key === "ArrowDown") { state.sel = Math.min(state.sel + 1, state.items.length - 1); render(); e.preventDefault(); }
  else if (e.key === "ArrowUp") { state.sel = Math.max(state.sel - 1, 0); render(); e.preventDefault(); }
  else if (e.key === "Enter" && state.sel >= 0) { goTo(state.items[state.sel], true); e.preventDefault(); }
  else if (e.key === "Backspace") { goBack(); e.preventDefault(); }
}

/* ---------- rendering ---------- */

function setMode(mode) {
  state.mode = mode;
  $("btnPrec").classList.toggle("active", mode === "precedents");
  $("btnDep").classList.toggle("active", mode === "dependents");
}

function render() {
  const o = state.origin;
  const box = $("origin");
  box.classList.toggle("empty", !o);
  if (o) {
    box.querySelector(".origin-addr").textContent = `${o.sheet}!${o.address}`;
    box.querySelector(".origin-formula").textContent = o.formula.startsWith("=") ? o.formula : "";
    box.querySelector(".origin-value").textContent = `Value: ${o.text}`;
  }
  $("btnBack").disabled = state.history.length === 0;
  $("listHeader").textContent = o ? `${state.mode === "precedents" ? "Feeds into this cell" : "Uses this cell"} (${state.items.length})` : "";

  const list = $("list");
  list.innerHTML = "";
  if (o && !state.items.length) {
    const li = document.createElement("li");
    li.className = "empty-list";
    li.textContent = state.mode === "precedents" ? "No precedents — this is an input or a constant." : "Nothing uses this cell.";
    list.appendChild(li);
    return;
  }
  state.items.forEach((it, i) => {
    const li = document.createElement("li");
    if (i === state.sel) li.className = "sel";
    const offSheet = o && it.sheet !== o.sheet;

    const top = document.createElement("div");
    top.className = "item-top";
    const addr = document.createElement("span");
    addr.className = "item-addr";
    addr.textContent = offSheet ? `${it.sheet}!${it.address}` : it.address;
    if (offSheet) addr.appendChild(tag("other sheet", "off"));
    if (it.block) addr.appendChild(tag("block", "block"));
    const val = document.createElement("span");
    val.className = "item-val";
    val.textContent = it.text;
    val.title = it.text;
    top.append(addr, val);
    li.appendChild(top);

    if (it.formula && it.formula.startsWith("=")) {
      const f = document.createElement("div");
      f.className = "item-formula";
      f.textContent = it.formula;
      li.appendChild(f);
    }

    li.onclick = () => { state.sel = i; render(); goTo(it, false); };
    li.ondblclick = () => goTo(it, true);
    list.appendChild(li);
  });
  const selEl = list.querySelector("li.sel");
  if (selEl) selEl.scrollIntoView({ block: "nearest" });
}

function tag(text, cls) {
  const t = document.createElement("span");
  t.className = `tag ${cls}`;
  t.textContent = text;
  return t;
}

/* ---------- helpers ---------- */

function localAddr(address) {
  const i = address.lastIndexOf("!");
  return i >= 0 ? address.slice(i + 1) : address;
}

function rectOf(r) {
  return { left: r.left, top: r.top, width: r.width, height: r.height };
}

function status(msg, isErr) {
  const el = $("status");
  el.textContent = msg;
  el.classList.toggle("err", !!isErr);
}

function errText(e) {
  if (e && e.debugInfo && e.debugInfo.message) return `Error: ${e.debugInfo.message} (${e.debugInfo.errorLocation || e.code})`;
  return `Error: ${e && e.message ? e.message : e}`;
}
