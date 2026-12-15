/* ppt-tools.js — three PowerPoint tools, independent of script.js / excel-engine.js:
   1) PDF to PowerPoint   2) Data to PowerPoint   3) PowerPoint to PDF
   Cards and sections are created here, so index.html only needs the <script> tags. */
(function () {
  "use strict";

  // ---------- small helpers ----------
  const $ = (id) => document.getElementById(id);
  const el = (tag, props = {}, kids = []) => {
    const n = document.createElement(tag);
    Object.entries(props).forEach(([k, v]) => {
      if (k === "style") n.style.cssText = v;
      else if (k === "text") n.textContent = v;
      else if (k === "html") n.innerHTML = v;
      else n.setAttribute(k, v);
    });
    (Array.isArray(kids) ? kids : [kids]).forEach(c => c && n.appendChild(c));
    return n;
  };
  const fmtSize = (b) => b < 1048576 ? (b / 1024).toFixed(1) + " KB" : (b / 1048576).toFixed(2) + " MB";
  const baseName = (name) => String(name || "File").replace(/\.[^.]+$/, "").replace(/[^\p{L}\p{N} _.-]+/gu, "_");
  const tick = () => new Promise(r => setTimeout(r, 0));

  function downloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const a = el("a", { href: url, download: fileName });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function pptxToBlob(pptx) {
    let b;
    try { b = await pptx.write({ outputType: "blob" }); }
    catch (e) { b = await pptx.write("blob"); }
    // give the file the real PowerPoint type, otherwise Android may save it as .zip
    return new Blob([b], { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
  }

  // Each tool gets its own run state with a Cancel button.
  function makeRunner(button, statusEl, label) {
    const cancel = el("button", { type: "button", text: "Cancel",
      style: "display:none;background:#dc2626;color:#fff;border:none;padding:12px 20px;margin:10px 0;border-radius:8px;font-weight:bold;cursor:pointer" });
    button.insertAdjacentElement("afterend", cancel);
    const r = { running: false, cancelled: false, cancel };
    cancel.addEventListener("click", () => { if (r.running) { r.cancelled = true; cancel.disabled = true; cancel.textContent = "Cancelling..."; statusEl.textContent = "Cancelling…"; } });
    r.start = (msg) => { if (r.running) return false; r.running = true; r.cancelled = false; button.disabled = true; button.textContent = msg; cancel.style.display = "inline-block"; cancel.disabled = false; cancel.textContent = "Cancel"; return true; };
    r.check = () => { if (r.cancelled) { const e = new Error("TASK_CANCELLED"); e.code = "TASK_CANCELLED"; throw e; } };
    r.finish = () => { r.running = false; r.cancelled = false; button.disabled = false; button.textContent = label; cancel.style.display = "none"; };
    return r;
  }

  function section(id, title, intro) {
    const s = el("section", { id, class: "image-tool", style: "display:none" });
    s.appendChild(el("h2", { text: title }));
    s.appendChild(el("p", { text: intro }));
    return s;
  }
  function backButton() {
    return el("button", { type: "button", class: "back-button", text: "← Back to Home", onclick: "goHome()" });
  }
  function field(labelText, control) {
    const l = el("label", { style: "display:block;margin:10px 0 2px;color:#9aabc2;font-size:13px", text: labelText });
    return el("div", {}, [l, control]);
  }
  function select(id, options, value) {
    const s = el("select", { id });
    options.forEach(([v, t]) => s.appendChild(el("option", { value: v, text: t })));
    if (value) s.value = value;
    return s;
  }
  const needLibs = (names) => names.filter(n => !window[n]);

  // =====================================================================
  // 1) PDF TO POWERPOINT
  // =====================================================================
  function buildPdfToPpt() {
    const s = section("pdfToPptTool", "PDF to PowerPoint", "Every PDF page becomes one slide.");
    const input = el("input", { type: "file", id: "pdfToPptInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "pdfToPptInfo", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    const mode = select("pdfToPptMode", [
      ["picture", "Looks exactly like the PDF (pages as pictures)"],
      ["text", "Editable text (text boxes; images are not copied)"]
    ], "picture");
    const quality = select("pdfToPptQuality", [["1.5", "Standard (smaller file)"], ["2", "High"], ["3", "Very high (large file)"]], "2");
    const btn = el("button", { id: "pdfToPptBtn", type: "button", text: "Convert to PowerPoint" });
    const result = el("div", { id: "pdfToPptResult", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    s.append(input, info, field("Conversion mode", mode), field("Picture quality (picture mode)", quality), btn, result, backButton());
    const run = makeRunner(btn, info, "Convert to PowerPoint");

    input.addEventListener("change", () => {
      result.textContent = "";
      const f = input.files && input.files[0];
      info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : "";
    });

    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PDF file first!"); return; }
      const missing = needLibs(["pdfjsLib", "PptxGenJS"]);
      if (missing.length) { alert("Library not loaded: " + missing.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start("Converting…")) return;
      result.textContent = "";
      try {
        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
        run.check();
        const first = await pdf.getPage(1);
        const v1 = first.getViewport({ scale: 1 });
        const slideW = v1.width / 72, slideH = v1.height / 72;
        const pptx = new PptxGenJS();
        pptx.defineLayout({ name: "PDFPAGE", width: slideW, height: slideH });
        pptx.layout = "PDFPAGE";
        const scale = Number(quality.value), asPicture = mode.value === "picture";
        let textBoxes = 0;

        for (let n = 1; n <= pdf.numPages; n++) {
          run.check();
          info.textContent = `Page ${n} of ${pdf.numPages}…`;
          btn.textContent = `Page ${n}/${pdf.numPages}`;
          await tick();
          const page = await pdf.getPage(n);
          const vp = page.getViewport({ scale: 1 });
          const slide = pptx.addSlide();
          slide.background = { color: "FFFFFF" };
          // pages of another size are fitted (centered) into the slide
          const fit = Math.min(slideW / (vp.width / 72), slideH / (vp.height / 72));
          const pw = vp.width / 72 * fit, ph = vp.height / 72 * fit;
          const ox = (slideW - pw) / 2, oy = (slideH - ph) / 2;

          if (asPicture) {
            const rvp = page.getViewport({ scale });
            const canvas = document.createElement("canvas");
            canvas.width = Math.ceil(rvp.width); canvas.height = Math.ceil(rvp.height);
            await page.render({ canvasContext: canvas.getContext("2d"), viewport: rvp }).promise;
            run.check();
            slide.addImage({ data: canvas.toDataURL("image/jpeg", 0.88), x: ox, y: oy, w: pw, h: ph });
            canvas.width = 1; canvas.height = 1;
          } else {
            const tc = await page.getTextContent();
            const boxes = textBoxesFromItems(tc.items, vp);
            // sample the page picture for background and text colours
            let cv = null, cx = null; const cs = 2.5;
            try {
              const svp = page.getViewport({ scale: cs });
              cv = document.createElement("canvas"); cv.width = Math.ceil(svp.width); cv.height = Math.ceil(svp.height);
              cx = cv.getContext("2d", { willReadFrequently: true });
              await page.render({ canvasContext: cx, viewport: svp }).promise;
              const px = (x, y) => cx.getImageData(Math.max(0, Math.min(cv.width - 1, x)), Math.max(0, Math.min(cv.height - 1, y)), 1, 1).data;
              const pts = [[2, 2], [cv.width - 3, 2], [2, cv.height - 3], [cv.width - 3, cv.height - 3], [cv.width >> 1, 2], [cv.width >> 1, cv.height - 3]].map(p => px(p[0], p[1]));
              const med = [0, 1, 2].map(k => pts.map(p => p[k]).sort((a, b) => a - b)[3]);
              var bgRgb = med;
              slide.background = { color: med.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase() };
            } catch (e) { cv = null; var bgRgb = [255, 255, 255]; }
            const colorFor = (b) => {
              if (!cv) return "111111";
              try {
                const x0 = Math.max(0, Math.floor(b.x * cs)), y0 = Math.max(0, Math.floor(b.y * cs)), w0 = Math.min(cv.width - x0, Math.ceil(b.w * cs)), h0 = Math.min(cv.height - y0, Math.ceil(b.h * cs));
                if (w0 < 1 || h0 < 1) return "111111";
                const lp = cx.getImageData(Math.max(0, x0 - 3), Math.min(cv.height - 1, y0 + (h0 >> 1)), 1, 1).data; const loc = [lp[0], lp[1], lp[2]];
                const d = cx.getImageData(x0, y0, w0, h0).data; let best = -1, bc = null;
                for (let i = 0; i < d.length; i += 4) { const dist = Math.abs(d[i] - loc[0]) + Math.abs(d[i + 1] - loc[1]) + Math.abs(d[i + 2] - loc[2]); if (dist > best) { best = dist; bc = [d[i], d[i + 1], d[i + 2]]; } }
                if (!bc || best < 60) { const lum = 0.299 * loc[0] + 0.587 * loc[1] + 0.114 * loc[2]; return lum < 128 ? "FFFFFF" : "111111"; }
                return bc.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
              } catch (e) { return "111111"; }
            };
            // charts / shapes: paint over the text on a copy of the page; if anything is left, keep it as a picture behind the text
            if (cv) {
              try {
                const bc = document.createElement("canvas"); bc.width = cv.width; bc.height = cv.height;
                const bx2 = bc.getContext("2d", { willReadFrequently: true }); bx2.drawImage(cv, 0, 0);
                boxes.forEach(b => {
                  const pad = b.size * 0.2, x0 = Math.max(0, Math.floor((b.x - pad) * cs)), y0 = Math.max(0, Math.floor((b.y - pad * 0.5) * cs));
                  const w0 = Math.min(bc.width - x0, Math.ceil((b.w + pad * 2) * cs)), h0 = Math.min(bc.height - y0, Math.ceil((b.h * 1.35 + pad) * cs));
                  if (w0 < 1 || h0 < 1) return;
                  const sx = Math.max(0, x0 - 3), sy = Math.min(bc.height - 1, y0 + (h0 >> 1));
                  const p = bx2.getImageData(sx, sy, 1, 1).data;
                  bx2.fillStyle = `rgb(${p[0]},${p[1]},${p[2]})`; bx2.fillRect(x0, y0, w0, h0);
                });
                const d = bx2.getImageData(0, 0, bc.width, bc.height).data; let diff = 0;
                for (let i = 0; i < d.length; i += 16) { if (Math.abs(d[i] - bgRgb[0]) + Math.abs(d[i + 1] - bgRgb[1]) + Math.abs(d[i + 2] - bgRgb[2]) > 40) diff++; }
                if (diff / (d.length / 16) > 0.004) slide.addImage({ data: bc.toDataURL("image/jpeg", 0.9), x: ox, y: oy, w: pw, h: ph });
                bc.width = 1; bc.height = 1;
              } catch (e) { console.warn("background picture skipped", e); }
            }
            let hindiPics = 0;
            boxes.forEach(b => {
              b.color = colorFor(b);
              // Hindi text from PDFs often comes out scrambled, so it is kept as a picture of the text
              if (cv && /[\u0900-\u097F]/.test(b.text)) {
                const pad = b.size * 0.25, bx = Math.max(0, b.x - pad), by = Math.max(0, b.y - pad), bw = Math.min(vp.width - bx, b.w + pad * 2), bh = Math.min(vp.height - by, b.h * 1.35 + pad);
                const c2 = document.createElement("canvas"); c2.width = Math.max(1, Math.round(bw * cs)); c2.height = Math.max(1, Math.round(bh * cs));
                c2.getContext("2d").drawImage(cv, Math.round(bx * cs), Math.round(by * cs), c2.width, c2.height, 0, 0, c2.width, c2.height);
                slide.addImage({ data: c2.toDataURL("image/png"), x: ox + bx / 72 * fit, y: oy + by / 72 * fit, w: bw / 72 * fit, h: bh / 72 * fit });
                hindiPics++; return;
              }
              slide.addText(b.text, {
                x: ox + b.x / 72 * fit, y: oy + b.y / 72 * fit,
                w: Math.max(0.2, b.w / 72 * fit + 0.08), h: b.h / 72 * fit * 1.25,
                fontSize: Math.max(4, Math.round(b.size * fit * 2) / 2), fontFace: "Arial",
                bold: b.bold, color: b.color || "111111", margin: 0, valign: "top", wrap: false, fit: "none"
              });
            });
            textBoxes += boxes.length;
            if (!boxes.length) slide.addText("(No selectable text on this page. Use the picture mode for scanned pages.)", { x: 0.5, y: 0.5, w: slideW - 1, h: 0.6, fontSize: 14, italic: true, color: "888888" });
          }
        }
        run.check();
        info.textContent = "Creating PowerPoint file…";
        await tick();
        const blob = await pptxToBlob(pptx);
        run.check();
        downloadBlob(blob, baseName(file.name) + ".pptx");
        info.textContent = "Conversion completed.";
        result.textContent = `${pdf.numPages} slide(s) created · ${fmtSize(blob.size)}` + (asPicture ? "" : ` · ${textBoxes} text boxes`);
      } catch (e) {
        if (e.message === "TASK_CANCELLED") { info.textContent = "Cancelled."; result.textContent = "No file was downloaded."; }
        else { console.error(e); info.textContent = "Failed: " + (e.message || e); }
      } finally { run.finish(); }
    });
    return s;
  }

  // Turns pdf.js text items into positioned text boxes (one per line segment).
  function textBoxesFromItems(items, viewport) {
    const T = pdfjsLib.Util.transform;
    const words = [];
    items.forEach(it => {
      if (!it.str || !it.str.trim()) return;
      const t = T(viewport.transform, it.transform);
      const size = Math.max(4, Math.hypot(t[2], t[3]));
      words.push({ text: it.str.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ""), x: t[4], base: t[5], size, w: it.width * viewport.scale, bold: /bold|black|heavy/i.test(it.fontName || "") });
    });
    words.sort((a, b) => a.base - b.base || a.x - b.x);
    const lines = [];
    words.forEach(w => {
      const line = lines.find(l => Math.abs(l.base - w.base) <= Math.max(2, Math.min(l.size, w.size) * 0.35));
      if (line) line.items.push(w); else lines.push({ base: w.base, size: w.size, items: [w] });
    });
    const boxes = [];
    lines.forEach(l => {
      l.items.sort((a, b) => a.x - b.x);
      let cur = null;
      l.items.forEach(w => {
        if (cur && w.x - (cur.x + cur.w) <= Math.max(l.size * 1.2, 6)) {
          const gap = w.x - (cur.x + cur.w);
          const dev = /[\u0900-\u097F]$/.test(cur.text) && /^[\u0900-\u097F]/.test(w.text);
          if (gap > l.size * (dev ? 0.4 : 0.15) && !/\s$/.test(cur.text) && !/^\s/.test(w.text)) cur.text += " ";
          cur.text += w.text; cur.w = w.x + w.w - cur.x; cur.size = Math.max(cur.size, w.size); cur.bold = cur.bold || w.bold;
        } else {
          if (cur) boxes.push(cur);
          cur = { text: w.text, x: w.x, w: w.w, size: w.size, base: l.base, bold: w.bold };
        }
      });
      if (cur) boxes.push(cur);
    });
    return boxes.map(b => ({ text: b.text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "").replace(/\s+/g, " ").trim(), x: b.x, y: b.base - b.size * 0.95, w: b.w, h: b.size, size: b.size * 0.98, bold: b.bold }));
  }

  // =====================================================================
  // 2) DATA TO POWERPOINT  (Excel / CSV / Word / PDF  ->  slides, tables, charts)
  // =====================================================================
  const THEMES = {
    blue:   { name: "Corporate Blue", hero: "0B2447", bg: "F3F6FB", card: "FFFFFF", title: "FFFFFF", text: "1E293B", accent: "2563EB", accent2: "F59E0B", band: "E3ECFB", colors: ["2563EB", "F59E0B", "10B981", "EF4444", "8B5CF6", "06B6D4", "EC4899", "64748B"] },
    teal:   { name: "Fresh Teal",     hero: "063B3B", bg: "F1FAF8", card: "FFFFFF", title: "FFFFFF", text: "1E293B", accent: "0D9488", accent2: "F97316", band: "D9F2EE", colors: ["0D9488", "F97316", "3B82F6", "EAB308", "A855F7", "EF4444", "22C55E", "64748B"] },
    purple: { name: "Royal Purple",   hero: "2E1065", bg: "F6F3FD", card: "FFFFFF", title: "FFFFFF", text: "1E1B3A", accent: "7C3AED", accent2: "F472B6", band: "E8E0FA", colors: ["7C3AED", "F472B6", "38BDF8", "FBBF24", "34D399", "F87171", "818CF8", "64748B"] },
    orange: { name: "Sunset Orange",  hero: "7C2D12", bg: "FFF8F1", card: "FFFFFF", title: "FFFFFF", text: "2B1B12", accent: "EA580C", accent2: "0EA5E9", band: "FDE6D2", colors: ["EA580C", "0EA5E9", "16A34A", "DB2777", "CA8A04", "7C3AED", "0D9488", "64748B"] },
    green:  { name: "Forest Green",   hero: "14532D", bg: "F2FAF4", card: "FFFFFF", title: "FFFFFF", text: "1A2E22", accent: "16A34A", accent2: "F59E0B", band: "DCF1E2", colors: ["16A34A", "F59E0B", "3B82F6", "EF4444", "A855F7", "14B8A6", "EC4899", "64748B"] },
    dark:   { name: "Dark Night",     hero: "0B1220", bg: "111C33", card: "1A2847", title: "FFFFFF", text: "E8EEF9", accent: "F5A524", accent2: "38BDF8", band: "22345C", dark: true, colors: ["F5A524", "38BDF8", "4ADE80", "F472B6", "A78BFA", "E5E7EB", "FB923C", "2DD4BF"] }
  };

  const toNum = (v) => {
    if (typeof v === "number") return isFinite(v) ? v : null;
    const t = String(v == null ? "" : v).trim().replace(/[₹$€£,\s]/g, "").replace(/%$/, "");
    if (!t || !/^[-+(]?\d*\.?\d+\)?$/.test(t)) return null;
    const n = Number(t.replace(/[()]/g, m => (m === "(" ? "-" : "")));
    return isFinite(n) ? n : null;
  };

  // Which columns are numbers, which one holds the labels, which to chart.
  function analyseTable(rows) {
    const header = rows[0].map(String);
    const body = rows.slice(1);
    const cols = header.map((name, c) => {
      const vals = body.map(r => r[c]).filter(v => String(v == null ? "" : v).trim() !== "");
      const nums = vals.filter(v => toNum(v) !== null).length;
      const numeric = vals.length > 0 && nums / vals.length >= 0.8;
      let serial = false;
      if (numeric && vals.length >= 3) serial = vals.every((v, i) => toNum(v) === i + 1) || /^(sr|s\.?\s*no|serial|sl|no|क्र)/i.test(name.trim());
      return { name, numeric, serial, filled: vals.length };
    });
    let labelCol = cols.findIndex(c => !c.numeric && c.filled > 0);
    if (labelCol < 0) labelCol = 0;
    const cand = cols.map((c, i) => i).filter(i => cols[i].numeric && !cols[i].serial && i !== labelCol);
    const noRate = cand.filter(i => !/rate|price|%|percent|दर/i.test(cols[i].name));
    const pool = noRate.length ? noRate : cand;
    const money = pool.filter(i => /amount|revenue|sales|total|income|profit|राशि|बिक्री|कुल/i.test(cols[i].name));
    const main = (money.length ? money : pool).slice(-1)[0];
    const colMax = (c) => Math.max(0, ...body.map(r => Math.abs(toNum(r[c]) ?? 0)));
    // chart every number column that is of a similar size as the main one (e.g. Revenue, Cost, Profit)
    let valueCols = main === undefined ? [] : pool.filter(c => { const m = colMax(c), mm = colMax(main); return c === main || (m > 0 && mm > 0 && m / mm < 10 && mm / m < 10); }).slice(-4);
    const labs = body.map(r => String(r[labelCol] == null ? "" : r[labelCol]).trim()).filter(Boolean);
    const timeLike = labs.length >= 3 && labs.every(l => /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|q[1-4]|(19|20)\d\d|\d{1,2}[-\/]\d{1,2}|week|wk|day|mon|tue|wed|thu|fri|sat|sun)/i.test(l));
    // number columns of very different size (Units vs Revenue) get their own chart
    const groups = [];
    [main, ...pool.filter(c => c !== main)].filter(c => c !== undefined).forEach(c => {
      const m = colMax(c); if (!m) return;
      const g = groups.find(g => { const gm = colMax(g[0]); return m / gm < 10 && gm / m < 10; });
      if (g) g.push(c); else groups.push([c]);
    });
    groups.forEach(g => g.sort((x, y) => x - y));
    return { header, body, cols, labelCol, valueCols, valueGroups: groups.slice(0, 3), timeLike };
  }

  function chartData(a, labelCol, valueCols, agg, type) {
    const order = [], map = new Map();
    a.body.forEach(r => {
      const label = String(r[labelCol] == null ? "" : r[labelCol]).trim();
      if (!label || /^(grand\s*|sub\s*)?total(s)?\b|^कुल/i.test(label)) return; // total rows are not chart categories
      const nums = valueCols.map(c => toNum(r[c]) ?? 0);
      if (agg === "none") { order.push(label); map.set(label + "\u0000" + order.length, { label, sum: nums, n: 1 }); return; }
      const key = label;
      if (!map.has(key)) { map.set(key, { label, sum: nums.map(() => 0), n: 0 }); order.push(key); }
      const e = map.get(key); e.n++; nums.forEach((v, i) => { e.sum[i] += v; });
    });
    let entries = agg === "none" ? [...map.values()] : order.map(k => map.get(k));
    if (agg === "avg") entries.forEach(e => { e.sum = e.sum.map(v => v / Math.max(1, e.n)); });
    let note = "";
    const limit = type === "pie" || type === "doughnut" ? 8 : 20;
    if (entries.length > limit) {
      if (type === "pie" || type === "doughnut") {
        entries.sort((x, y) => y.sum[0] - x.sum[0]);
        const rest = entries.slice(limit - 1);
        entries = entries.slice(0, limit - 1);
        entries.push({ label: "Others", sum: valueCols.map((_, i) => rest.reduce((t, e) => t + e.sum[i], 0)), n: rest.length });
        note = "Smallest values grouped as Others.";
      } else { note = `First ${limit} of ${entries.length} labels shown.`; entries = entries.slice(0, limit); }
    }
    return {
      labels: entries.map(e => e.label),
      series: valueCols.map((c, i) => ({ name: a.header[c] || ("Series " + (i + 1)), labels: entries.map(e => e.label), values: entries.map(e => Math.round(e.sum[i] * 100) / 100) })),
      note
    };
  }

  function buildDataToPpt() {
    const s = section("dataToPptTool", "Data to PowerPoint", "Make slides from an Excel, CSV, Word or PDF file. Excel data gets tables and a chart.");
    const input = el("input", { type: "file", id: "dataToPptInput", accept: ".xlsx,.xls,.csv,.docx,.pdf" });
    const info = el("div", { id: "dataToPptInfo", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    const opts = el("div", { id: "dataToPptOptions", style: "display:none" });
    const titleIn = el("input", { type: "text", id: "dataToPptTitle", placeholder: "Presentation title (optional)" });
    const theme = select("dataToPptTheme", Object.entries(THEMES).map(([k, v]) => [k, v.name]), "blue");
    // spreadsheet options
    const xl = el("div", { id: "dataToPptXl", style: "display:none" });
    const sheetSel = select("dataToPptSheet", []);
    const chartSel = select("dataToPptChart", [["bar", "Column chart"], ["barH", "Bar chart (horizontal)"], ["line", "Line chart"], ["pie", "Pie chart"], ["doughnut", "Doughnut chart"], ["none", "No chart"]], "bar");
    const labelSel = select("dataToPptLabel", []);
    const valuesBox = el("div", { id: "dataToPptValues", style: "color:#9aabc2;font-size:13px;margin:4px 0" });
    const aggSel = select("dataToPptAgg", [["sum", "Add up repeated labels (Sum)"], ["avg", "Average of repeated labels"], ["none", "Use every row separately"]], "sum");
    const rowsSel = select("dataToPptRows", [["8", "8"], ["10", "10"], ["12", "12"], ["15", "15"], ["18", "18"]], "12");
    const tablesChk = el("input", { type: "checkbox", id: "dataToPptTables" });
    xl.append(field("Sheet", sheetSel), field("Chart type", chartSel), field("Labels column", labelSel), field("Values columns to chart", valuesBox), field("Repeated labels", aggSel), field("Table rows per slide", rowsSel),
      el("label", { style: "display:block;margin:10px 0;color:#9aabc2;font-size:13px" }, [tablesChk, el("span", { text: " Also add the data as table slides (repeats the chart data)" })]));
    const txt = el("div", { id: "dataToPptTxt", style: "display:none" });
    const linesSel = select("dataToPptLines", [["6", "6"], ["8", "8"], ["10", "10"], ["12", "12"]], "8");
    txt.append(field("Lines (bullets) per slide", linesSel));
    opts.append(field("Presentation title", titleIn), field("Colour theme", theme), xl, txt);
    const btn = el("button", { id: "dataToPptBtn", type: "button", text: "Create PowerPoint", disabled: "disabled" });
    const result = el("div", { id: "dataToPptResult", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    s.append(input, info, opts, btn, result, backButton());
    const run = makeRunner(btn, info, "Create PowerPoint");

    let src = null; // { kind, file, sheets: {name: rows}, ... }

    const refreshValues = (a, picked) => {
      valuesBox.innerHTML = "";
      a.cols.forEach((c, i) => {
        if (!c.numeric) return;
        const cb = el("input", { type: "checkbox", value: String(i), class: "dpValueCb" });
        if (picked.includes(i)) cb.checked = true;
        valuesBox.appendChild(el("label", { style: "display:block;margin:2px 0;color:#9aabc2;font-size:13px" }, [cb, el("span", { text: " " + (c.name || ("Column " + (i + 1))) })]));
      });
      if (!valuesBox.children.length) valuesBox.textContent = "No number columns found in this sheet.";
    };
    const loadSheet = () => {
      const name = sheetSel.value;
      if (name === "__all__") { chartSel.disabled = labelSel.disabled = aggSel.disabled = true; valuesBox.textContent = "Chosen automatically for each sheet."; labelSel.innerHTML = ""; return; }
      chartSel.disabled = labelSel.disabled = aggSel.disabled = false;
      const a = analyseTable(src.sheets[name]);
      src.current = a;
      labelSel.innerHTML = "";
      a.header.forEach((h, i) => labelSel.appendChild(el("option", { value: String(i), text: h || ("Column " + (i + 1)) })));
      labelSel.value = String(a.labelCol);
      refreshValues(a, a.valueCols);
      const labels = a.body.map(r => String(r[a.labelCol]).trim()).filter(Boolean);
      aggSel.value = new Set(labels).size < labels.length ? "sum" : "none";
      if (a.timeLike && /^(bar|barH)$/.test(chartSel.value)) chartSel.value = "line";
      else if (!a.timeLike && chartSel.value === "line") chartSel.value = "bar";
    };
    sheetSel.addEventListener("change", loadSheet);
    labelSel.addEventListener("change", () => {
      if (!src || !src.current) return;
      const a = src.current; a.labelCol = Number(labelSel.value);
      const picked = [...valuesBox.querySelectorAll(".dpValueCb:checked")].map(c => Number(c.value)).filter(i => i !== a.labelCol);
      refreshValues(a, picked);
    });

    input.addEventListener("change", async () => {
      result.textContent = ""; src = null; opts.style.display = "none"; btn.disabled = true;
      const f = input.files && input.files[0];
      if (!f) { info.textContent = ""; return; }
      const ext = (f.name.split(".").pop() || "").toLowerCase();
      info.textContent = `Reading ${f.name} (${fmtSize(f.size)})…`;
      try {
        if (["xlsx", "xls", "csv"].includes(ext)) {
          if (!window.XLSX) throw new Error("Excel library not loaded. Check internet and refresh.");
          const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
          const sheets = {};
          wb.SheetNames.forEach(n => {
            const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: "", blankrows: false })
              .map(r => r.map(v => v instanceof Date ? v.toLocaleDateString("en-GB") : v))
              .filter(r => r.some(v => String(v == null ? "" : v).trim() !== ""));
            if (rows.length >= 2) {
              const w = Math.max(...rows.map(r => r.length));
              sheets[n] = rows.map(r => { const c = r.slice(0, 60); while (c.length < Math.min(w, 60)) c.push(""); return c; });
            }
          });
          if (!Object.keys(sheets).length) throw new Error("No table data found (a header row and at least one data row are needed).");
          src = { kind: "xl", file: f, sheets };
          sheetSel.innerHTML = "";
          Object.keys(sheets).forEach(n => sheetSel.appendChild(el("option", { value: n, text: n })));
          if (Object.keys(sheets).length > 1) sheetSel.appendChild(el("option", { value: "__all__", text: "All sheets (automatic)" }));
          sheetSel.value = Object.keys(sheets).length > 1 ? "__all__" : Object.keys(sheets)[0];
          xl.style.display = "block"; txt.style.display = "none";
          loadSheet();
          info.textContent = `Ready: ${Object.keys(sheets).length} sheet(s)` + (Object.keys(sheets).length > 1 ? " · all sheets selected." : ".");
        } else if (ext === "docx") {
          src = { kind: "docx", file: f }; xl.style.display = "none"; txt.style.display = "block";
          info.textContent = `Ready: Word file ${f.name}. Headings become slide titles.`;
        } else if (ext === "pdf") {
          src = { kind: "pdf", file: f }; xl.style.display = "none"; txt.style.display = "block";
          info.textContent = `Ready: PDF ${f.name}. Each page's text becomes slide(s).`;
        } else throw new Error("Please choose an .xlsx, .xls, .csv, .docx or .pdf file.");
        titleIn.value = baseName(f.name).replace(/_/g, " ");
        opts.style.display = "block"; btn.disabled = false;
      } catch (e) { console.error(e); info.textContent = "Cannot read this file: " + (e.message || e); }
    });

    btn.addEventListener("click", async () => {
      if (!src) { alert("Please choose a file first!"); return; }
      const missing = needLibs(["PptxGenJS"]);
      if (src.kind === "docx") missing.push(...needLibs(["mammoth"]));
      if (src.kind === "pdf") missing.push(...needLibs(["pdfjsLib"]));
      if (missing.length) { alert("Library not loaded: " + missing.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start("Creating…")) return;
      result.textContent = "";
      try {
        const T = THEMES[theme.value];
        const pptx = new PptxGenJS();
        pptx.layout = "LAYOUT_WIDE"; // 13.33 x 7.5 in
        const deckTitle = titleIn.value.trim() || baseName(src.file.name);
        let counts = { slides: 0, charts: 0, tables: 0 };
        const ctx = { pptx, T, counts, run, info, deckTitle };
        const titleSlide = (sub) => {
          const sl = pptx.addSlide(); sl.background = { color: T.hero }; counts.slides++;
          sl.addShape("ellipse", { x: 8.6, y: -2.2, w: 7.5, h: 7.5, fill: { color: T.accent, transparency: 55 }, line: { color: T.accent, transparency: 100 } });
          sl.addShape("ellipse", { x: 10.4, y: 3.9, w: 5.4, h: 5.4, fill: { color: T.accent2, transparency: 60 }, line: { color: T.accent2, transparency: 100 } });
          sl.addShape("ellipse", { x: 7.2, y: 5.4, w: 2.4, h: 2.4, fill: { color: "FFFFFF", transparency: 90 }, line: { color: "FFFFFF", transparency: 100 } });
          sl.addShape("rect", { x: 0, y: 0, w: 0.35, h: 7.5, fill: { color: T.accent2 } });
          sl.addShape("rect", { x: 0.9, y: 2.2, w: 1.4, h: 0.09, fill: { color: T.accent2 } });
          sl.addText(deckTitle, { x: 0.9, y: 2.4, w: 9.2, h: 1.9, fontSize: 44, bold: true, color: "FFFFFF", fontFace: "Calibri", valign: "middle", fit: "shrink" });
          sl.addText(sub, { x: 0.9, y: 4.35, w: 9.2, h: 0.6, fontSize: 18, color: "D7E3F8", fontFace: "Calibri", valign: "top" });
          sl.addText(new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" }), { x: 0.9, y: 6.6, w: 6, h: 0.4, fontSize: 13, color: "AFC3E6", fontFace: "Calibri" });
        };
        if (src.kind === "xl") {
          const names = sheetSel.value === "__all__" ? Object.keys(src.sheets) : [sheetSel.value];
          titleSlide(`From ${src.file.name} · ${names.length} sheet(s)`);
          const rowsPer = Number(rowsSel.value), withTables = tablesChk.checked;
          for (const name of names) {
            run.check(); info.textContent = `Sheet: ${name}…`; await tick();
            const a = names.length === 1 && src.current ? src.current : analyseTable(src.sheets[name]);
            let labelCol = a.labelCol, valueCols = a.valueCols, type = chartSel.value, agg = aggSel.value;
            if (names.length === 1) {
              labelCol = Number(labelSel.value);
              valueCols = [...valuesBox.querySelectorAll(".dpValueCb:checked")].map(c => Number(c.value)).filter(i => i !== labelCol).slice(0, 4);
            } else { type = a.timeLike ? "line" : "bar"; agg = new Set(a.body.map(r => String(r[labelCol]))).size < a.body.length ? "sum" : "none"; }
            let charted = false;
            if (type !== "none" && valueCols.length) {
              const groups = names.length > 1 && a.valueGroups && a.valueGroups.length ? a.valueGroups.map(g => g.slice(0, 4)) : [valueCols];
              groups.forEach(g => { if (addChartSlide(ctx, name, a, labelCol, g, agg, type, names.length > 1)) charted = true; });
            }
            if (withTables || !charted) addTableSlides(ctx, name, a.header, a.body, rowsPer);
          }
        } else if (src.kind === "docx") {
          titleSlide(`From ${src.file.name}`);
          await addWordSlides(ctx, src.file, Number(linesSel.value));
        } else {
          titleSlide(`From ${src.file.name}`);
          await addPdfTextSlides(ctx, src.file, Number(linesSel.value));
        }
        run.check();
        info.textContent = "Creating PowerPoint file…"; await tick();
        const blob = await pptxToBlob(pptx);
        run.check();
        downloadBlob(blob, baseName(src.file.name) + ".pptx");
        info.textContent = "Done.";
        result.textContent = `${counts.slides} slide(s) · ${counts.charts} chart(s) · ${counts.tables} table slide(s) · ${fmtSize(blob.size)}`;
      } catch (e) {
        if (e.message === "TASK_CANCELLED") { info.textContent = "Cancelled."; result.textContent = "No file was downloaded."; }
        else { console.error(e); info.textContent = "Failed: " + (e.message || e); }
      } finally { run.finish(); }
    });
    return s;
  }

  function slideBase(ctx, title) {
    const { pptx, T, counts } = ctx;
    const sl = pptx.addSlide(); sl.background = { color: T.bg }; counts.slides++;
    sl.addShape("ellipse", { x: 10.2, y: 5.0, w: 4.6, h: 4.6, fill: { color: T.accent, transparency: 90 }, line: { color: T.accent, transparency: 100 } });
    sl.addShape("ellipse", { x: -1.2, y: 5.6, w: 3.2, h: 3.2, fill: { color: T.accent2, transparency: 90 }, line: { color: T.accent2, transparency: 100 } });
    sl.addShape("rect", { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: T.hero } });
    sl.addShape("ellipse", { x: 10.6, y: -1.3, w: 3.4, h: 3.4, fill: { color: T.accent, transparency: 65 }, line: { color: T.accent, transparency: 100 } });
    sl.addShape("ellipse", { x: 12.1, y: 0.35, w: 1.6, h: 1.6, fill: { color: T.accent2, transparency: 55 }, line: { color: T.accent2, transparency: 100 } });
    sl.addShape("rect", { x: 0, y: 1.0, w: 13.33, h: 0.07, fill: { color: T.accent } });
    sl.addShape("rect", { x: 0, y: 0, w: 0.28, h: 1.0, fill: { color: T.accent2 } });
    if (title) sl.addText(title, { x: 0.6, y: 0.1, w: 12.2, h: 0.8, fontSize: 26, bold: true, color: "FFFFFF", fontFace: "Calibri", valign: "middle", fit: "shrink" });
    sl.addShape("line", { x: 0.5, y: 7.0, w: 12.33, h: 0, line: { color: T.dark ? "3A4A6B" : "D5DCE8", width: 0.75 } });
    sl.addText(ctx.deckTitle || "", { x: 0.5, y: 7.04, w: 9, h: 0.35, fontSize: 10, color: T.dark ? "9FB0CF" : "7A8699", fontFace: "Calibri" });
    sl.addText(String(counts.slides), { x: 11.8, y: 7.04, w: 1.03, h: 0.35, fontSize: 10, color: T.dark ? "9FB0CF" : "7A8699", align: "right", fontFace: "Calibri" });
    return sl;
  }

  function addChartSlide(ctx, sheetName, a, labelCol, valueCols, agg, type, auto) {
    const { pptx, T, counts } = ctx;
    const d = chartData(a, labelCol, valueCols, agg, type);
    if (!d.labels.length || (auto && d.labels.length < 2)) return false;
    const sl = slideBase(ctx, `${sheetName}: ${d.series.map(x => x.name).join(", ")} by ${a.header[labelCol] || "label"}`);
    const C = pptx.charts;
    sl.addShape("roundRect", { x: 0.45, y: 1.3, w: 12.43, h: 5.2, rectRadius: 0.08, fill: { color: T.card }, line: { color: T.dark ? "2F4268" : "DCE3EF", width: 0.75 } });
    const common = { x: 0.7, y: 1.4, w: 11.9, h: 5.0, chartColors: (type === "pie" || type === "doughnut") ? T.colors : T.colors.slice(0, Math.max(1, d.series.length)), showTitle: false, legendFontSize: 13, legendColor: T.text, catAxisLabelColor: T.text, valAxisLabelColor: T.text, catAxisLabelFontSize: 12, valAxisLabelFontSize: 12, dataLabelColor: T.text, dataLabelFontSize: 11, valGridLine: { color: T.dark ? "3A4A6B" : "DDDDDD", size: 0.5 } };
    const labelsShown = d.labels.length <= 12;
    if (type === "pie" || type === "doughnut") {
      sl.addChart(type === "pie" ? C.PIE : C.DOUGHNUT, [d.series[0]], Object.assign({}, common, { showLegend: true, legendPos: "r", showPercent: true, showValue: false, dataLabelColor: "FFFFFF", dataLabelFontSize: 14 }));
    } else if (type === "line") {
      sl.addChart(C.LINE, d.series, Object.assign({}, common, { showLegend: d.series.length > 1, legendPos: "b", lineSize: 3, lineDataSymbolSize: 8, showValue: labelsShown, valLabelFormatCode: "#,##0" }));
    } else {
      sl.addChart(C.BAR, d.series, Object.assign({}, common, { barDir: type === "barH" ? "bar" : "col", showLegend: d.series.length > 1, legendPos: "b", showValue: labelsShown, valLabelFormatCode: "#,##0", barGapWidthPct: 60 }));
    }
    if (d.note) sl.addText(d.note, { x: 0.6, y: 6.55, w: 12.1, h: 0.4, fontSize: 11, italic: true, color: T.text });
    counts.charts++;
    return true;
  }

  function addTableSlides(ctx, title, header, body, rowsPer, maxSlides = 60) {
    const { pptx, T, counts } = ctx;
    const cols = header.length;
    const fontSize0 = cols <= 4 ? 16 : cols <= 6 ? 14 : cols <= 9 ? 12 : 10;
    const weights = header.map((h, c) => Math.min(40, Math.max(6, ...body.slice(0, 200).map(r => String(r[c] == null ? "" : r[c]).length), String(h).length)));
    const total = weights.reduce((x, y) => x + y, 0), W = 12.3;
    const colW = weights.map(w => W * w / total);
    const pages = Math.ceil(body.length / rowsPer);
    const shown = Math.min(pages, maxSlides);
    for (let p = 0; p < shown; p++) {
      const chunk = body.slice(p * rowsPer, (p + 1) * rowsPer);
      const fontSize = chunk.length <= 8 && cols <= 6 ? fontSize0 + 6 : chunk.length <= 14 && cols <= 6 ? fontSize0 + 2 : fontSize0;
      const sl = slideBase(ctx, pages > 1 ? `${title} (${p + 1}/${pages})` : title);
      const cell = (v, o) => ({ text: String(v == null ? "" : (typeof v === "number" ? (Number.isInteger(v) ? v : Math.round(v * 100) / 100) : v)), options: Object.assign({ fontSize, color: T.text, fontFace: "Calibri", valign: "middle" }, o) });
      const rows = [header.map(h => cell(h, { bold: true, color: "FFFFFF", fill: { color: T.accent }, align: "left" }))];
      chunk.forEach((r, i) => rows.push(header.map((_, c) => {
        const v = r[c]; const isNum = toNum(v) !== null && String(v).length < 16;
        return cell(v, { align: isNum ? "right" : "left", fill: { color: i % 2 ? T.card : T.band } });
      })));
      sl.addTable(rows, { x: 0.5, y: 1.3, w: W, colW, border: { type: "solid", pt: 0.5, color: "B8BEC8" }, rowH: Math.min(0.85, 5.3 / (chunk.length + 1)), autoPage: false });
      counts.tables++;
    }
    if (pages > shown) { const sl = slideBase(ctx, title); sl.addText(`Only the first ${shown * rowsPer} of ${body.length} rows are shown as table slides.`, { x: 0.6, y: 2, w: 12, h: 1, fontSize: 18, color: T.text }); }
  }

  // bullets on slides, split into pieces of at most `per` items / ~900 characters
  function addBulletSlides(ctx, title, items, per) {
    const { T } = ctx;
    let part = [], len = 0, idx = 0;
    const parts = [];
    items.forEach(t => {
      const tl = typeof t === "string" ? t.length : 40;
      if (part.length && (part.length >= per || len + tl > 900)) { parts.push(part); part = []; len = 0; }
      part.push(t); len += tl;
    });
    if (part.length) parts.push(part);
    parts.forEach((pt, i) => {
      const sl = slideBase(ctx, parts.length > 1 ? `${title} (${i + 1}/${parts.length})` : title);
      const hasImg = pt.some(t => typeof t !== "string");
      const total = pt.map(t => typeof t === "string" ? t : "x".repeat(30)).join("").length;
      if (hasImg || (pt.length <= 6 && total <= 520)) {
        // each point as a coloured row card with a number badge
        const gap = 0.18, rowH = Math.min(pt.length <= 3 ? 1.5 : 1.2, (5.4 - gap * (pt.length - 1)) / pt.length);
        const size = total > 380 ? 20 : total > 220 ? 22 : total > 140 ? 26 : 30;
        pt.forEach((t, k) => {
          const y = 1.4 + k * (rowH + gap), col = T.colors[k % T.colors.length];
          sl.addShape("roundRect", { x: 0.6, y, w: 12.1, h: rowH, rectRadius: 0.1, fill: { color: T.card }, line: { color: T.dark ? "2F4268" : "DCE3EF", width: 0.75 } });
          sl.addShape("rect", { x: 0.6, y: y + 0.08, w: 0.1, h: rowH - 0.16, fill: { color: col } });
          sl.addShape("ellipse", { x: 0.95, y: y + (rowH - 0.65) / 2, w: 0.65, h: 0.65, fill: { color: col }, line: { color: col } });
          sl.addText(String(k + 1), { x: 0.95, y: y + (rowH - 0.65) / 2, w: 0.65, h: 0.65, fontSize: 20, bold: true, color: "FFFFFF", align: "center", valign: "middle", fontFace: "Calibri", margin: 0 });
          if (typeof t === "string") sl.addText(t, { x: 1.9, y, w: 10.6, h: rowH, fontSize: size, color: T.text, fontFace: "Calibri", valign: "middle", fit: "shrink" });
          else {
            const hex = t.bg.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
            const lum = 0.299 * t.bg[0] + 0.587 * t.bg[1] + 0.114 * t.bg[2];
            if (lum < 235) sl.addShape("roundRect", { x: 1.8, y: y + 0.12, w: 10.8, h: rowH - 0.24, rectRadius: 0.08, fill: { color: hex }, line: { color: hex } });
            const ih = Math.min(rowH * 0.6, 0.9), iw = Math.min(10.4, ih * t.ar);
            sl.addImage({ data: t.img, x: 1.95, y: y + (rowH - ih) / 2, w: iw, h: ih });
          }
        });
      } else {
        sl.addShape("roundRect", { x: 0.45, y: 1.3, w: 12.43, h: 5.5, rectRadius: 0.08, fill: { color: T.card }, line: { color: T.dark ? "2F4268" : "DCE3EF", width: 0.75 } });
        sl.addShape("rect", { x: 0.45, y: 1.45, w: 0.1, h: 5.2, fill: { color: T.accent } });
        const size = total > 650 ? 16 : total > 400 ? 18 : 22;
        sl.addText(pt.map(t => ({ text: t, options: { bullet: { indent: 18 }, breakLine: true, paraSpaceAfter: 8 } })), { x: 0.85, y: 1.5, w: 11.6, h: 5.1, fontSize: size, color: T.text, fontFace: "Calibri", valign: "top", fit: "shrink" });
      }
    });
  }

  async function addWordSlides(ctx, file, per) {
    const { pptx, T, counts, run, info } = ctx;
    const res = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
    run.check();
    const doc = new DOMParser().parseFromString("<body>" + res.value + "</body>", "text/html");
    let title = "Introduction", items = [];
    const flush = () => { if (items.length) addBulletSlides(ctx, title, items, per); items = []; };
    const kids = [...doc.body.children];
    for (let i = 0; i < kids.length; i++) {
      const n = kids[i]; const tag = n.tagName.toLowerCase();
      if (i % 40 === 0) { run.check(); await tick(); }
      if (/^h[1-6]$/.test(tag)) { flush(); title = n.textContent.trim() || title; }
      else if (tag === "p") {
        const img = n.querySelector("img");
        const t = n.textContent.trim();
        if (t) items.push(t);
        if (img && img.src.startsWith("data:")) { flush(); const sl = slideBase(ctx, title); sl.addImage({ data: img.src, x: 1.5, y: 1.3, w: 10.3, h: 5.6, sizing: { type: "contain", w: 10.3, h: 5.6 } }); }
      } else if (tag === "ul" || tag === "ol") { n.querySelectorAll("li").forEach(li => { const t = li.textContent.trim(); if (t) items.push(t); }); }
      else if (tag === "table") {
        flush();
        const rows = [...n.querySelectorAll("tr")].map(tr => [...tr.children].map(c => c.textContent.trim()));
        if (rows.length >= 1) { const w = Math.max(...rows.map(r => r.length)); const norm = rows.map(r => { const c = r.slice(); while (c.length < w) c.push(""); return c; }); addTableSlides(ctx, title, norm[0], norm.slice(1), 10); }
      }
    }
    flush();
    if (counts.slides <= 1) { const sl = slideBase(ctx, "No content"); sl.addText("No readable text was found in this Word file.", { x: 0.7, y: 2, w: 11, h: 1, fontSize: 20, color: T.text }); }
  }

  async function addPdfTextSlides(ctx, file, per) {
    const { pptx, T, counts, run, info } = ctx;
    const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    const DEV = /[ऀ-ॿ]/;
    const CS = 2.5;
    for (let n = 1; n <= pdf.numPages; n++) {
      run.check(); info.textContent = `PDF page ${n} of ${pdf.numPages}…`; await tick();
      const page = await pdf.getPage(n);
      const vp = page.getViewport({ scale: 1 });
      const boxes = textBoxesFromItems((await page.getTextContent()).items, vp);
      // lines
      const lines = [];
      boxes.sort((a, b) => a.y - b.y || a.x - b.x).forEach(b => {
        const l = lines.find(L => Math.abs(L.y - b.y) <= Math.max(3, b.size * 0.5));
        if (l) l.parts.push(b); else lines.push({ y: b.y, size: b.size, parts: [b] });
      });
      lines.forEach(l => { l.parts.sort((a, b) => a.x - b.x); l.size = Math.max(...l.parts.map(p => p.size)); });
      if (!lines.length) { const sl = slideBase(ctx, `Page ${n}`); sl.addText("(No selectable text on this page. Use PDF to PowerPoint for scanned pages.)", { x: 0.7, y: 2, w: 11.5, h: 1, fontSize: 18, italic: true, color: T.text }); continue; }

      // page picture (only when needed: Hindi lines, or pictures of charts)
      let canvas = null;
      const getCanvas = async () => {
        if (canvas) return canvas;
        const rv = page.getViewport({ scale: CS });
        canvas = document.createElement("canvas"); canvas.width = Math.ceil(rv.width); canvas.height = Math.ceil(rv.height);
        await page.render({ canvasContext: canvas.getContext("2d", { willReadFrequently: true }), viewport: rv }).promise;
        return canvas;
      };

      // tables: runs of >= 3 consecutive lines with the same number (>= 2) of aligned columns
      const isTableLine = (l) => l.parts.length >= 2 && !l.parts.some(p => DEV.test(p.text));
      const alignOk = (l1, l2) => l1.parts.length === l2.parts.length && l1.parts.every((p, k) => { const q = l2.parts[k]; const tol = Math.max(14, p.size * 1.3); return Math.abs(p.x - q.x) <= tol || Math.abs(p.x + p.w - q.x - q.w) <= tol || Math.abs(p.x + p.w / 2 - q.x - q.w / 2) <= tol; });
      const tables = []; const used = new Set();
      for (let i = 0; i < lines.length;) {
        if (!isTableLine(lines[i])) { i++; continue; }
        let j = i + 1;
        while (j < lines.length && isTableLine(lines[j]) && alignOk(lines[i], lines[j]) && lines[j].y - lines[j - 1].y < Math.max(40, lines[j].size * 3.2)) j++;
        if (j - i >= 3) { tables.push(lines.slice(i, j)); for (let k = i; k < j; k++) used.add(k); i = j; } else i++;
      }

      // title = a clearly larger first line
      const sizes = lines.slice(1).map(l => l.size).sort((a, b) => a - b), med = sizes.length ? sizes[sizes.length >> 1] : lines[0].size;
      let titleText = `Page ${n}`, titleLine = -1;
      if (lines.length > 1 && lines[0].size >= med * 1.25 && !used.has(0) && lines[0].parts.length === 1 && !DEV.test(lines[0].parts[0].text)) { titleText = lines[0].parts[0].text; titleLine = 0; }
      else if (lines.length === 1 && !DEV.test(lines[0].parts[0].text) && lines[0].parts.length === 1) { titleText = lines[0].parts[0].text; titleLine = 0; }

      const findDrawing = async () => {
        if (tables.length || pdf.numPages > 40) return null;
        try {
          const cv = await getCanvas(); const cx = cv.getContext("2d", { willReadFrequently: true });
          const bc = document.createElement("canvas"); bc.width = cv.width; bc.height = cv.height;
          const bx2 = bc.getContext("2d", { willReadFrequently: true }); bx2.drawImage(cv, 0, 0);
          const px = (x, y) => bx2.getImageData(Math.max(0, Math.min(bc.width - 1, x)), Math.max(0, Math.min(bc.height - 1, y)), 1, 1).data;
          const corners = [[2, 2], [bc.width - 3, 2], [2, bc.height - 3], [bc.width - 3, bc.height - 3], [bc.width >> 1, 2], [bc.width >> 1, bc.height - 3]].map(p => px(p[0], p[1]));
          const bg = [0, 1, 2].map(k => corners.map(p => p[k]).sort((a, b) => a - b)[3]);
          boxes.forEach(b => {
            const pad = b.size * 0.25, x0 = Math.max(0, Math.floor((b.x - pad) * CS)), y0 = Math.max(0, Math.floor((b.y - pad * 0.5) * CS));
            const w0 = Math.min(bc.width - x0, Math.ceil((b.w + pad * 2) * CS)), h0 = Math.min(bc.height - y0, Math.ceil((b.h * 1.35 + pad) * CS));
            if (w0 < 1 || h0 < 1) return;
            const p = px(Math.max(0, x0 - 3), y0 + (h0 >> 1));
            bx2.fillStyle = `rgb(${p[0]},${p[1]},${p[2]})`; bx2.fillRect(x0, y0, w0, h0);
          });
          const d = bx2.getImageData(0, 0, bc.width, bc.height).data;
          let minX = 1e9, minY = 1e9, maxX = -1, maxY = -1, cnt = 0;
          for (let y = 0; y < bc.height; y += 2) for (let x = 0; x < bc.width; x += 2) {
            const i = (y * bc.width + x) * 4;
            if (Math.abs(d[i] - bg[0]) + Math.abs(d[i + 1] - bg[1]) + Math.abs(d[i + 2] - bg[2]) > 45) { cnt++; if (x < minX) minX = x; if (x > maxX) maxX = x; if (y < minY) minY = y; if (y > maxY) maxY = y; }
          }
          if (maxX >= 0) { const m = 70; boxes.forEach(b => { const bx0 = b.x * CS, by0 = b.y * CS, bx1 = (b.x + b.w) * CS, by1 = (b.y + b.h) * CS; if (bx1 >= minX - m && bx0 <= maxX + m && by1 >= minY - m && by0 <= maxY + m) { minX = Math.min(minX, bx0); minY = Math.min(minY, by0); maxX = Math.max(maxX, bx1); maxY = Math.max(maxY, by1); } }); minX = Math.max(0, minX); minY = Math.max(0, minY); maxX = Math.min(bc.width - 1, maxX); maxY = Math.min(bc.height - 1, maxY); }
          const frac = cnt / ((bc.width / 2) * (bc.height / 2));
          const bboxFrac = maxX < 0 ? 0 : ((maxX - minX) * (maxY - minY)) / (bc.width * bc.height);
          // a real drawing: enough non-background pixels, and not a full-page colour design
          if (frac > 0.004 && frac < 0.6 && bboxFrac > 0.03) {
            const pad = 16, x0 = Math.max(0, minX - pad), y0 = Math.max(0, minY - pad), w1 = Math.min(bc.width - x0, maxX - minX + pad * 2), h1 = Math.min(bc.height - y0, maxY - minY + pad * 2);
            const c3 = document.createElement("canvas"); c3.width = w1; c3.height = h1;
            const g3 = c3.getContext("2d"); g3.fillStyle = `rgb(${bg[0]},${bg[1]},${bg[2]})`; g3.fillRect(0, 0, w1, h1); g3.drawImage(bc, x0, y0, w1, h1, 0, 0, w1, h1);
            // labels are drawn back on top of the picture so axis names stay visible
            g3.drawImage(cv, x0, y0, w1, h1, 0, 0, w1, h1);
            const url = c3.toDataURL("image/png");
            bc.width = 1; bc.height = 1;
            return { url, ar: w1 / h1 };
          }
          bc.width = 1; bc.height = 1;
        } catch (e) { console.warn("drawing check skipped", e); }
        return null;
      };
      const drawing = await findDrawing();
      // bullet items (Hindi lines stay as pictures so they look right)
      const items = [];
      for (let i = 0; i < lines.length; i++) {
        if (used.has(i) || i === titleLine) continue;
        const l = lines[i];
        const text = l.parts.map(p => p.text).join("   ").trim();
        if (!text) continue;
        if (DEV.test(text)) {
          try {
            const cv = await getCanvas();
            const x0 = Math.min(...l.parts.map(p => p.x)), x1 = Math.max(...l.parts.map(p => p.x + p.w)), pad = l.size * 0.3;
            const bx = Math.max(0, x0 - pad), by = Math.max(0, l.y - pad * 0.6), bw = Math.min(vp.width - bx, x1 - x0 + pad * 2), bh = Math.min(vp.height - by, l.size * 1.5 + pad);
            const c2 = document.createElement("canvas"); c2.width = Math.max(1, Math.round(bw * CS)); c2.height = Math.max(1, Math.round(bh * CS));
            const g2 = c2.getContext("2d"); g2.drawImage(cv, Math.round(bx * CS), Math.round(by * CS), c2.width, c2.height, 0, 0, c2.width, c2.height);
            const bgp = cv.getContext("2d").getImageData(Math.max(0, Math.round(bx * CS) - 2), Math.round((by + bh / 2) * CS), 1, 1).data;
            items.push({ img: c2.toDataURL("image/png"), ar: c2.width / c2.height, size: l.size, bg: [bgp[0], bgp[1], bgp[2]] });
            continue;
          } catch (e) { /* fall back to text */ }
        }
        items.push(text);
      }

      const keepItems = !drawing || items.length > 3;
      if (keepItems && items.length) addBulletSlides(ctx, titleText, items, Math.min(per, 6));
      else if (!drawing && !tables.length && titleLine >= 0) addBulletSlides(ctx, titleText, [titleText], 1);
      if (drawing) {
        const sl = slideBase(ctx, titleText);
        sl.addShape("roundRect", { x: 0.45, y: 1.3, w: 12.43, h: 5.5, rectRadius: 0.08, fill: { color: T.card }, line: { color: T.dark ? "2F4268" : "DCE3EF", width: 0.75 } });
        const boxW = 12.0, boxH = 5.2; let iw = boxW, ih = iw / drawing.ar; if (ih > boxH) { ih = boxH; iw = ih * drawing.ar; }
        sl.addImage({ data: drawing.url, x: 0.45 + (12.43 - iw) / 2, y: 1.3 + (5.5 - ih) / 2, w: iw, h: ih });
      }

      // tables (+ charts when the numbers make sense)
      for (const tb of tables) {
        const rows = tb.map(l => l.parts.map(p => p.text));
        const w = Math.max(...rows.map(r => r.length));
        rows.forEach(r => { while (r.length < w) r.push(""); });
        const a = analyseTable(rows);
        const tTitle = titleLine >= 0 ? titleText : `Page ${n}`;
        addTableSlides(ctx, tTitle, a.header, a.body, 12);
        if (a.valueGroups && a.valueGroups.length && a.body.length >= 2) {
          const grp = a.valueGroups[0].slice(0, 4);
          addChartSlide(ctx, tTitle, a, a.labelCol, grp, "none", a.timeLike ? "line" : "bar", true);
        }
      }

      canvas = null;
    }
  }

  // =====================================================================
  // 3) POWERPOINT TO PDF
  //    .pptx is unzipped (JSZip), every slide is redrawn as HTML (text, pictures,
  //    shapes, tables, simple charts) and printed with the browser's "Save as PDF".
  // =====================================================================
  const EMU_PX = 9525;                       // 1 px at 96 dpi
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const parseXml = (t) => new DOMParser().parseFromString(t, "application/xml");
  const kids = (n, name) => n ? [...n.children].filter(c => c.localName === name) : [];
  const kid = (n, name) => n ? [...n.children].find(c => c.localName === name) || null : null;
  const path = (n, ...names) => { let c = n; for (const nm of names) { c = kid(c, nm); if (!c) return null; } return c; };
  const descs = (n, name) => n ? [...n.getElementsByTagNameNS("*", name)] : [];
  const attr = (n, a, d = null) => (n && n.hasAttribute(a)) ? n.getAttribute(a) : d;
  const attrNum = (n, a, d = 0) => { const v = attr(n, a); return v === null || v === "" ? d : Number(v); };
  const esc = (t) => String(t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const resolvePath = (base, target) => {
    if (/^\//.test(target)) return target.slice(1);
    const parts = base.split("/"); parts.pop();
    target.split("/").forEach(p => { if (p === "..") parts.pop(); else if (p !== ".") parts.push(p); });
    return parts.join("/");
  };

  // ---- colours ----
  const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
  function hexToRgb(h) { h = h.replace("#", ""); if (h.length === 3) h = h.replace(/./g, "$&$&"); return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; }
  function rgbToHex(c) { return c.map(v => clamp(Math.round(v), 0, 255).toString(16).padStart(2, "0")).join(""); }
  const toLin = (v) => { v /= 255; return v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); };
  const toSrgb = (l) => 255 * (l <= 0.0031308 ? l * 12.92 : 1.055 * Math.pow(l, 1 / 2.4) - 0.055);
  const tintRgb = (rgb, a) => rgb.map(v => toSrgb(1 - (1 - toLin(v)) * a));
  const shadeRgb = (rgb, a) => rgb.map(v => toSrgb(toLin(v) * a));
  function rgbToHsl([r, g, b]) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return [h, s, l]; }
  function hslToRgb([h, s, l]) { if (s === 0) return [l * 255, l * 255, l * 255]; const q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; const f = (t) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < .5 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; }; return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255]; }

  // Colour element (srgbClr / schemeClr / sysClr / prstClr) -> {css, hex}
  function colorOf(holder, deck, phClr) {
    if (!holder) return null;
    const c = [...holder.children].find(n => ["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"].includes(n.localName));
    if (!c) return null;
    let hex = null;
    if (c.localName === "srgbClr") hex = attr(c, "val", "000000");
    else if (c.localName === "sysClr") hex = attr(c, "lastClr", attr(c, "val") === "window" ? "FFFFFF" : "000000");
    else if (c.localName === "prstClr") hex = ({ black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", gray: "808080" })[attr(c, "val")] || "000000";
    else if (c.localName === "schemeClr") {
      let v = attr(c, "val", "tx1");
      if (v === "phClr") hex = phClr || "000000";
      else { v = deck.clrMap[v] || v; hex = deck.theme[v] || "000000"; }
    } else hex = "000000";
    let rgb = hexToRgb(hex), alpha = 1;
    [...c.children].forEach(m => {
      const val = attrNum(m, "val") / 100000;
      if (m.localName === "lumMod") { const h = rgbToHsl(rgb); h[2] = clamp(h[2] * val, 0, 1); rgb = hslToRgb(h); }
      else if (m.localName === "lumOff") { const h = rgbToHsl(rgb); h[2] = clamp(h[2] + val, 0, 1); rgb = hslToRgb(h); }
      else if (m.localName === "tint") rgb = tintRgb(rgb, val);
      else if (m.localName === "shade") rgb = shadeRgb(rgb, val);
      else if (m.localName === "alpha") alpha = val;
      else if (m.localName === "satMod") { const h = rgbToHsl(rgb); h[1] = clamp(h[1] * val, 0, 1); rgb = hslToRgb(h); }
    });
    const h6 = rgbToHex(rgb);
    return { hex: h6, css: alpha < 1 ? `rgba(${rgb.map(Math.round).join(",")},${alpha})` : "#" + h6 };
  }

  // ---- loading the package ----
  async function loadPptx(file, onStep) {
    if (!window.JSZip) throw new Error("JSZip library not loaded. Check internet and refresh.");
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const text = async (p) => { const f = zip.file(p); return f ? await f.async("string") : null; };
    const xml = async (p) => { const t = await text(p); return t ? parseXml(t) : null; };
    const relsOf = async (p) => {
      const parts = p.split("/"); const name = parts.pop();
      const doc = await xml(parts.join("/") + "/_rels/" + name + ".rels");
      const map = {};
      if (doc) descs(doc, "Relationship").forEach(r => { map[r.getAttribute("Id")] = { type: r.getAttribute("Type"), target: r.getAttribute("TargetMode") === "External" ? null : resolvePath(p, r.getAttribute("Target")) }; });
      return map;
    };
    const pres = await xml("ppt/presentation.xml");
    if (!pres) throw new Error("This does not look like a .pptx file (old .ppt files are not supported).");
    const sz = descs(pres, "sldSz")[0];
    const deck = { cx: attrNum(sz, "cx", 9144000), cy: attrNum(sz, "cy", 6858000), theme: {}, clrMap: {}, zip, text, xml, relsOf, media: {}, defaultText: path(pres.documentElement, "defaultTextStyle") };
    const presRels = await relsOf("ppt/presentation.xml");
    const slidePaths = descs(descs(pres, "sldIdLst")[0], "sldId").map(n => presRels[n.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")]).filter(Boolean).map(r => r.target);
    deck.slidePaths = slidePaths;
    // theme + master of the first slide's chain (colour map is read per master)
    const themeCache = {}, masterCache = {};
    deck.loadTheme = async (themePath) => {
      if (themeCache[themePath]) return themeCache[themePath];
      const d = await xml(themePath), t = {};
      if (d) { const cs = descs(d, "clrScheme")[0]; if (cs) [...cs.children].forEach(c => { const x = c.firstElementChild; t[c.localName] = x ? (x.localName === "sysClr" ? attr(x, "lastClr", "000000") : attr(x, "val", "000000")) : "000000"; });
        const fs = descs(d, "fontScheme")[0]; t.__major = attr(descs(fs, "latin")[0], "typeface", "Calibri"); t.__minor = attr(descs(descs(fs, "minorFont")[0], "latin")[0], "typeface", "Calibri"); }
      return (themeCache[themePath] = t);
    };
    deck.loadMaster = async (masterPath) => {
      if (masterCache[masterPath]) return masterCache[masterPath];
      const doc = await xml(masterPath); const rels = await relsOf(masterPath);
      const themeRel = Object.values(rels).find(r => /theme$/.test(r.type));
      const m = { doc, rels, path: masterPath, theme: themeRel ? await deck.loadTheme(themeRel.target) : {}, clrMap: {} };
      const cm = descs(doc, "clrMap")[0]; if (cm) [...cm.attributes].forEach(a => { m.clrMap[a.name] = a.value; });
      return (masterCache[masterPath] = m);
    };
    return deck;
  }

  // media -> data URL
  async function mediaUrl(deck, p) {
    if (deck.media[p] !== undefined) return deck.media[p];
    const f = deck.zip.file(p); let url = null;
    if (f) {
      const ext = (p.split(".").pop() || "").toLowerCase();
      const mime = ({ png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml", bmp: "image/bmp", webp: "image/webp" })[ext];
      if (mime) url = "data:" + mime + ";base64," + await f.async("base64");
    }
    return (deck.media[p] = url);
  }

  // ---- placeholder / style lookup ----
  const phInfo = (sp) => { const ph = path(sp, "nvSpPr", "nvPr", "ph") || path(sp, "nvPicPr", "nvPr", "ph") || path(sp, "nvGraphicFramePr", "nvPr", "ph"); return ph ? { type: attr(ph, "type", "obj"), idx: attr(ph, "idx") } : null; };
  const baseType = (t) => ({ ctrTitle: "title", title: "title", subTitle: "body", body: "body", obj: "body" })[t] || t;
  function findPh(tree, ph) {
    if (!tree || !ph) return null;
    const list = descs(tree, "sp").concat(descs(tree, "pic"), descs(tree, "graphicFrame")).filter(s => phInfo(s));
    let hit = ph.idx !== null && ph.idx !== "0" ? list.find(s => phInfo(s).idx === ph.idx) : null;
    if (!hit) hit = list.find(s => phInfo(s).type === ph.type && (ph.idx === null || phInfo(s).idx === ph.idx || true));
    if (!hit) hit = list.find(s => baseType(phInfo(s).type) === baseType(ph.type));
    return hit || null;
  }
  const xfrmOf = (sp) => {
    const x = path(sp, "spPr", "xfrm") || path(sp, "grpSpPr", "xfrm") || kid(sp, "xfrm");
    if (!x) return null;
    const off = kid(x, "off"), ext = kid(x, "ext");
    return off && ext ? { x: attrNum(off, "x"), y: attrNum(off, "y"), w: attrNum(ext, "cx"), h: attrNum(ext, "cy"), rot: attrNum(x, "rot") / 60000, flipH: attr(x, "flipH") === "1", flipV: attr(x, "flipV") === "1", chOff: kid(x, "chOff") ? { x: attrNum(kid(x, "chOff"), "x"), y: attrNum(kid(x, "chOff"), "y") } : null, chExt: kid(x, "chExt") ? { w: attrNum(kid(x, "chExt"), "cx"), h: attrNum(kid(x, "chExt"), "cy") } : null } : null;
  };

  // ---- text style chain ----
  function lvlProps(chain, lvl) {
    const nm = "lvl" + (lvl + 1) + "pPr";
    return chain.map(c => c ? kid(c, nm) : null).filter(Boolean);
  }
  function firstAttr(nodes, a) { for (const n of nodes) { const v = attr(n, a); if (v !== null) return v; } return null; }
  function firstDef(nodes, a) { for (const n of nodes) { const d = kid(n, "defRPr"); const v = d ? attr(d, a) : null; if (v !== null) return v; } return null; }
  function firstChild(nodes, name) { for (const n of nodes) { const c = kid(n, name); if (c) return c; } return null; }
  function firstDefChild(nodes, name) { for (const n of nodes) { const d = kid(n, "defRPr"); const c = d ? kid(d, name) : null; if (c) return c; } return null; }

  function fontCss(typeface, deck) {
    let f = typeface;
    if (f === "+mj-lt") f = deck.theme.__major; else if (f === "+mn-lt" || !f) f = deck.theme.__minor;
    if (/^\+/.test(f || "")) f = "Calibri";
    return `'${String(f || "Calibri").replace(/['"<>&]/g, "")}','Carlito','Noto Sans','Noto Sans Devanagari','Nirmala UI',Arial,sans-serif`;
  }

  // text body -> html
  function textBodyHtml(tb, deck, chain, opts) {
    if (!tb) return "";
    const bodyPr = kid(tb, "bodyPr");
    const fontScale = bodyPr && kid(bodyPr, "normAutofit") ? attrNum(kid(bodyPr, "normAutofit"), "fontScale", 100000) / 100000 : 1;
    const lIns = attrNum(bodyPr, "lIns", 91440), tIns = attrNum(bodyPr, "tIns", 45720), rIns = attrNum(bodyPr, "rIns", 91440), bIns = attrNum(bodyPr, "bIns", 45720);
    const anchor = attr(bodyPr, "anchor", opts.anchor || "t");
    const wrap = attr(bodyPr, "wrap", "square") !== "none";
    const own = kid(tb, "lstStyle");
    const fullChain = [own, ...chain];
    const defFallback = deck.defaultText;
    let html = "", counters = {};
    kids(tb, "p").forEach(p => {
      const pPr = kid(p, "pPr");
      const lvl = attrNum(pPr, "lvl", 0);
      const lv = [pPr, ...lvlProps(fullChain, lvl), ...(defFallback && !opts.skipDefault ? lvlProps([defFallback], lvl) : [])].filter(Boolean);
      const algn = firstAttr(lv, "algn") || "l";
      const marL = Number(firstAttr(lv, "marL") ?? 0), indent = Number(firstAttr(lv, "indent") ?? 0);
      const buNone = firstChild(lv, "buNone"), buChar = firstChild(lv, "buChar"), buNum = firstChild(lv, "buAutoNum");
      let bullet = "";
      if (!buNone) {
        if (buChar) bullet = attr(buChar, "char", "•");
        else if (buNum) { const key = lvl; counters[key] = (counters[key] || attrNum(buNum, "startAt", 1) - 1) + 1; bullet = counters[key] + "."; }
      }
      if (!bullet) counters = {};
      const spc = (name) => { const n = firstChild(lv, name); if (!n) return 0; const pts = kid(n, "spcPts"), pct = kid(n, "spcPct"); return pts ? attrNum(pts, "val") / 100 * 96 / 72 : pct ? -attrNum(pct, "val") / 100000 : 0; };
      const lnSpcNode = firstChild(lv, "lnSpc"); const lnPct = lnSpcNode && kid(lnSpcNode, "spcPct") ? attrNum(kid(lnSpcNode, "spcPct"), "val") / 100000 : 1;
      const endSz = pPr ? null : null;
      let runs = "", maxPt = 0, firstColor = null;
      const addRun = (txt, rPr) => {
        const rv = rPr ? [rPr] : [];
        const sz = rPr && attr(rPr, "sz") ? attrNum(rPr, "sz") / 100 : (firstDef(lv, "sz") ? Number(firstDef(lv, "sz")) / 100 : (opts.defSz || 18));
        const size = sz * fontScale; maxPt = Math.max(maxPt, size);
        const b = rPr && attr(rPr, "b") !== null ? attr(rPr, "b") === "1" : firstDef(lv, "b") === "1";
        const i = rPr && attr(rPr, "i") !== null ? attr(rPr, "i") === "1" : firstDef(lv, "i") === "1";
        const u = rPr && attr(rPr, "u") && attr(rPr, "u") !== "none";
        const fillNode = (rPr && kid(rPr, "solidFill")) || firstDefChild(lv, "solidFill");
        const col = fillNode ? colorOf(fillNode, deck, opts.phClr) : null;
        const useCol = (rPr && kid(rPr, "solidFill") && col) ? col : (opts.forceColor ? { css: opts.forceColor } : col);
        const latin = (rPr && kid(rPr, "latin")) || firstDefChild(lv, "latin");
        const cap = rPr && attr(rPr, "cap") === "all";
        const base = rPr ? attrNum(rPr, "baseline", 0) : 0;
        const style = `font-size:${(size * 96 / 72).toFixed(2)}px;${b ? "font-weight:700;" : ""}${i ? "font-style:italic;" : ""}${u ? "text-decoration:underline;" : ""}color:${useCol ? useCol.css : (opts.textColor || "#000")};font-family:${fontCss(latin ? attr(latin, "typeface") : null, deck)};${cap ? "text-transform:uppercase;" : ""}${base ? `vertical-align:${base > 0 ? "super" : "sub"};font-size:${(size * 0.65 * 96 / 72).toFixed(2)}px;` : ""}`;
        if (!firstColor) firstColor = useCol ? useCol.css : (opts.textColor || "#000");
        runs += `<span style="${style}">${esc(txt)}</span>`;
      };
      [...p.children].forEach(n => {
        if (n.localName === "r") addRun(kid(n, "t") ? kid(n, "t").textContent : "", kid(n, "rPr"));
        else if (n.localName === "fld") addRun(kid(n, "t") ? kid(n, "t").textContent : "", kid(n, "rPr"));
        else if (n.localName === "br") runs += "<br>";
      });
      const sizePt = maxPt || ((firstDef(lv, "sz") ? Number(firstDef(lv, "sz")) / 100 : (opts.defSz || 18)) * fontScale);
      const lh = (lnPct * 1.2).toFixed(3);
      const bef = spc("spcBef"), aft = spc("spcAft");
      const px = (v) => v < 0 ? (-v * sizePt * 96 / 72).toFixed(1) : v.toFixed(1);
      const bulletCol = (() => { const c = firstChild(lv, "buClr"); const cc = c ? colorOf(c, deck, opts.phClr) : null; return cc ? cc.css : (firstColor || opts.forceColor || opts.textColor || "#000"); })();
      const bulletHtml = bullet ? `<span style="display:inline-block;width:${Math.max(0, -indent / EMU_PX).toFixed(1)}px;margin-left:${Math.min(0, indent / EMU_PX).toFixed(1)}px;color:${bulletCol};font-size:${(sizePt * 96 / 72).toFixed(1)}px">${esc(bullet)}</span>` : "";
      const left = (marL + (bullet ? 0 : Math.max(0, indent))) / EMU_PX;
      const empty = !runs;
      html += `<div style="text-align:${algn === "ctr" ? "center" : algn === "r" ? "right" : algn === "just" ? "justify" : "left"};margin:${px(bef)}px 0 ${px(aft)}px 0;padding-left:${Math.max(0, left).toFixed(1)}px;line-height:${lh};min-height:${(sizePt * 96 / 72 * lnPct * 1.2).toFixed(1)}px;${wrap ? "overflow-wrap:break-word;" : "white-space:nowrap;"}">${bulletHtml}${empty ? "&nbsp;" : runs}</div>`;
    });
    const just = anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start";
    return `<div style="position:absolute;inset:0;display:flex;flex-direction:column;justify-content:${just};padding:${(tIns / EMU_PX).toFixed(1)}px ${(rIns / EMU_PX).toFixed(1)}px ${(bIns / EMU_PX).toFixed(1)}px ${(lIns / EMU_PX).toFixed(1)}px;box-sizing:border-box;overflow:visible">${html}</div>`;
  }

  // ---- geometry helpers ----
  function boxStyle(g, T) {
    const x = (T.tx + g.x * T.sx) / EMU_PX, y = (T.ty + g.y * T.sy) / EMU_PX, w = g.w * T.sx / EMU_PX, h = g.h * T.sy / EMU_PX;
    return { x, y, w, h, css: `left:${x.toFixed(2)}px;top:${y.toFixed(2)}px;width:${w.toFixed(2)}px;height:${h.toFixed(2)}px;${g.rot ? `transform:rotate(${g.rot}deg);` : ""}` };
  }
  function gradientCss(gf, deck, phClr) {
    const stops = descs(kid(gf, "gsLst"), "gs").map(gs => { const c = colorOf(gs, deck, phClr); return c ? `${c.css} ${attrNum(gs, "pos") / 1000}%` : null; }).filter(Boolean);
    if (!stops.length) return null;
    const lin = kid(gf, "lin"); const ang = lin ? attrNum(lin, "ang") / 60000 + 90 : 180;
    return stops.length === 1 ? stops[0].split(" ")[0] : `linear-gradient(${ang}deg,${stops.join(",")})`;
  }
  function fillOf(spPr, deck, phClr, styleNode) {
    if (spPr) {
      if (kid(spPr, "noFill")) return "none";
      const sf = kid(spPr, "solidFill"); if (sf) { const c = colorOf(sf, deck, phClr); return c ? c.css : null; }
      const gf = kid(spPr, "gradFill"); if (gf) return gradientCss(gf, deck, phClr);
    }
    const ref = styleNode ? kid(styleNode, "fillRef") : null;
    if (ref && attrNum(ref, "idx") > 0) { const c = colorOf(ref, deck, phClr); return c ? c.css : null; }
    return null;
  }
  function lineOf(spPr, deck, phClr, styleNode) {
    const ln = spPr ? kid(spPr, "ln") : null;
    if (ln) {
      if (kid(ln, "noFill")) return null;
      const sf = kid(ln, "solidFill"); const w = Math.max(1, attrNum(ln, "w", 12700) / EMU_PX);
      if (sf) { const c = colorOf(sf, deck, phClr); if (c) return { w, color: c.css, dash: kid(ln, "prstDash") ? attr(kid(ln, "prstDash"), "val") : "solid" }; }
    }
    const ref = styleNode ? kid(styleNode, "lnRef") : null;
    if (ref && attrNum(ref, "idx") > 0 && !(ln && kid(ln, "noFill"))) { const c = colorOf(ref, deck, phClr); const w = ln ? Math.max(1, attrNum(ln, "w", 12700) / EMU_PX) : 1.33; if (c) return { w, color: c.css, dash: "solid" }; }
    return null;
  }
  const dashCss = (d) => (/^(dash|lgDash|sysDash)/.test(d || "") ? "dashed" : /^(dot|sysDot)/.test(d || "") ? "dotted" : "solid");

  // ---- charts ----
  const niceMax = (v) => { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); const f = v / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p; };
  function parseChart(doc, deck) {
    const plot = descs(doc, "plotArea")[0]; if (!plot) return null;
    const kinds = ["barChart", "bar3DChart", "lineChart", "line3DChart", "pieChart", "pie3DChart", "doughnutChart", "areaChart", "area3DChart"];
    const node = [...plot.children].find(n => kinds.includes(n.localName)); if (!node) return { unsupported: [...plot.children].map(n => n.localName).find(n => /Chart$/.test(n)) || "chart" };
    const type = node.localName.replace("3D", "").replace("Chart", "");
    const series = kids(node, "ser").map((ser, si) => {
      const ptsOf = (holder) => { const out = []; const cache = holder ? descs(holder, "pt") : []; const cnt = holder ? attrNum(descs(holder, "ptCount")[0], "val", 0) : 0; cache.forEach(p => { out[attrNum(p, "idx")] = (kid(p, "v") || {}).textContent; }); for (let i = 0; i < Math.max(cnt, out.length); i++) if (out[i] === undefined) out[i] = ""; return out; };
      const name = ptsOf(kid(ser, "tx"))[0] || ("Series " + (si + 1));
      const sf = path(ser, "spPr", "solidFill"); const col = sf ? colorOf(sf, deck) : null;
      const dpt = {}; kids(ser, "dPt").forEach(d => { const c = colorOf(path(d, "spPr", "solidFill"), deck); if (c) dpt[attrNum(kid(d, "idx"), "val")] = c.css; });
      return { name, cats: ptsOf(kid(ser, "cat")), vals: ptsOf(kid(ser, "val")).map(v => Number(v) || 0), color: col ? col.css : null, dpt, showVal: !!(path(ser, "dLbls", "showVal") && attr(path(ser, "dLbls", "showVal"), "val") === "1"), showPct: !!(path(ser, "dLbls", "showPercent") && attr(path(ser, "dLbls", "showPercent"), "val") === "1") };
    });
    const cd = kid(node, "dLbls");
    if (cd) series.forEach(s => { if (kid(cd, "showVal") && attr(kid(cd, "showVal"), "val") === "1") s.showVal = true; if (kid(cd, "showPercent") && attr(kid(cd, "showPercent"), "val") === "1") s.showPct = true; });
    return { type, barDir: attr(kid(node, "barDir"), "val", "col"), grouping: attr(kid(node, "grouping"), "val", "clustered"), series, legend: !!descs(doc, "legend")[0], legendPos: attr(descs(descs(doc, "legend")[0], "legendPos")[0], "val", "r"), autoDel: attr(descs(doc, "autoTitleDeleted")[0], "val") === "1", hole: attrNum(kid(node, "holeSize"), "val", 50), title: (() => { const t = descs(doc, "title")[0]; return t ? descs(t, "t").map(x => x.textContent).join("") : ""; })() };
  }
  function chartSvg(ch, W, H, deck) {
    const acc = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map(k => "#" + (deck.theme[k] || "4472C4"));
    const txt = "#" + (deck.theme[deck.clrMap.tx1 || "dk1"] || "333333");
    const grid = "#d9d9d9", fs = Math.max(10, Math.min(16, H / 28));
    const S = ch.series; if (!S.length) return "";
    if (!ch.title && S.length === 1 && !ch.autoDel) ch.title = S[0].name;
    const cats = S[0].cats.length ? S[0].cats : S[0].vals.map((_, i) => String(i + 1));
    const n = cats.length, col = (s, i, pt) => (pt !== undefined && S[s].dpt[pt]) || S[s].color || acc[(ch.type === "pie" || ch.type === "doughnut" ? pt : s) % acc.length] || "#4472c4";
    const fmt = (v) => Math.abs(v) >= 1000 ? Math.round(v).toLocaleString("en-US") : String(Math.round(v * 100) / 100);
    const legendItems = ch.type === "pie" || ch.type === "doughnut" ? cats.map((c, i) => ({ t: c, c: col(0, 0, i) })) : S.map((s, i) => ({ t: s.name, c: col(i, 0) }));
    const showLegend = ch.legend && legendItems.length > (ch.type === "pie" || ch.type === "doughnut" ? 0 : 1);
    let out = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" style="position:absolute;left:0;top:0" font-family="Calibri,Carlito,Arial,sans-serif" font-size="${fs}">`;
    const isPie = ch.type === "pie" || ch.type === "doughnut";
    const legendRight = isPie || ch.legendPos === "r" || ch.legendPos === "l";
    const legW = showLegend && legendRight ? Math.min(W * 0.3, 220) : 0, legH = showLegend && !legendRight ? fs * 2 : 0;
    const titleH = ch.title ? fs * 2 : 0;
    if (ch.title) out += `<text x="${W / 2}" y="${fs * 1.4}" text-anchor="middle" font-size="${fs * 1.3}" font-weight="700" fill="${txt}">${esc(ch.title)}</text>`;
    if (isPie) {
      const cx = (W - legW) / 2, cy = (H + titleH) / 2, r = Math.min(W - legW, H - titleH) / 2 - fs * 2;
      const tot = S[0].vals.reduce((a, b) => a + Math.max(0, b), 0) || 1; let ang = -Math.PI / 2;
      S[0].vals.forEach((v, i) => {
        const a2 = ang + Math.max(0, v) / tot * Math.PI * 2, large = a2 - ang > Math.PI ? 1 : 0;
        const p = (rr, a) => `${(cx + rr * Math.cos(a)).toFixed(1)},${(cy + rr * Math.sin(a)).toFixed(1)}`;
        const ri = ch.type === "doughnut" ? r * ch.hole / 100 : 0;
        const d = ri ? `M${p(r, ang)} A${r},${r} 0 ${large} 1 ${p(r, a2)} L${p(ri, a2)} A${ri},${ri} 0 ${large} 0 ${p(ri, ang)} Z` : `M${cx},${cy} L${p(r, ang)} A${r},${r} 0 ${large} 1 ${p(r, a2)} Z`;
        out += `<path d="${d}" fill="${col(0, 0, i)}" stroke="#fff" stroke-width="1.5"/>`;
        if (S[0].showPct || S[0].showVal) { const m = (ang + a2) / 2, lr = ri ? (r + ri) / 2 : r * 0.65; out += `<text x="${(cx + lr * Math.cos(m)).toFixed(1)}" y="${(cy + lr * Math.sin(m) + fs / 3).toFixed(1)}" text-anchor="middle" fill="#fff" font-weight="700">${S[0].showPct ? Math.round(v / tot * 100) + "%" : fmt(v)}</text>`; }
        ang = a2;
      });
    } else {
      const L = fs * 4.2, R = fs, B = fs * 2.2, Tp = titleH + fs;
      const x0 = L, x1 = W - R - legW, y0 = Tp, y1 = H - B - legH;
      const stacked = /stacked/i.test(ch.grouping), horiz = ch.type === "bar" && ch.barDir === "bar";
      let mx = 0, mn = 0;
      for (let i = 0; i < n; i++) { if (stacked) { mx = Math.max(mx, S.reduce((a, s) => a + Math.max(0, s.vals[i] || 0), 0)); } else S.forEach(s => { mx = Math.max(mx, s.vals[i] || 0); mn = Math.min(mn, s.vals[i] || 0); }); }
      const top = niceMax(mx), bot = mn < 0 ? -niceMax(-mn) : 0, span = top - bot || 1;
      const ticks = 5;
      const sx = (i) => x0 + (x1 - x0) * (i + 0.5) / n;
      const vy = (v) => y1 - (v - bot) / span * (y1 - y0);
      const vx = (v) => x0 + (v - bot) / span * (x1 - x0);
      for (let t = 0; t <= ticks; t++) {
        const v = bot + span * t / ticks;
        if (horiz) { const x = vx(v); out += `<line x1="${x}" y1="${y0}" x2="${x}" y2="${y1}" stroke="${grid}"/><text x="${x}" y="${y1 + fs * 1.3}" text-anchor="middle" fill="${txt}">${fmt(v)}</text>`; }
        else { const y = vy(v); out += `<line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" stroke="${grid}"/><text x="${x0 - 6}" y="${y + fs / 3}" text-anchor="end" fill="${txt}">${fmt(v)}</text>`; }
      }
      const catStep = Math.ceil(n / Math.max(1, Math.floor((x1 - x0) / (fs * 5))));
      if (ch.type === "bar") {
        const groupW = ((horiz ? (y1 - y0) : (x1 - x0)) / n) * 0.7, bw = stacked ? groupW : groupW / S.length;
        for (let i = 0; i < n; i++) {
          const center = horiz ? y0 + (y1 - y0) * (i + 0.5) / n : sx(i); let acc0 = 0;
          S.forEach((s, si) => {
            const v = s.vals[i] || 0, off = stacked ? 0 : (si - (S.length - 1) / 2) * bw;
            if (horiz) { const xa = vx(stacked ? acc0 : 0), xb = vx((stacked ? acc0 : 0) + v); out += `<rect x="${Math.min(xa, xb)}" y="${center + off - bw / 2}" width="${Math.abs(xb - xa)}" height="${bw}" fill="${col(si, i)}"/>`; if (s.showVal) out += `<text x="${Math.max(xa, xb) + 4}" y="${center + off + fs / 3}" fill="${txt}">${fmt(v)}</text>`; }
            else { const ya = vy(stacked ? acc0 : 0), yb = vy((stacked ? acc0 : 0) + v); out += `<rect x="${center + off - bw / 2}" y="${Math.min(ya, yb)}" width="${bw}" height="${Math.abs(yb - ya)}" fill="${col(si, i)}"/>`; if (s.showVal) out += `<text x="${center + off}" y="${Math.min(ya, yb) - 4}" text-anchor="middle" fill="${txt}" font-size="${fs * 0.9}">${fmt(v)}</text>`; }
            acc0 += Math.max(0, v);
          });
        }
      } else {
        S.forEach((s, si) => {
          const pts = s.vals.map((v, i) => [sx(i), vy(v)]);
          if (ch.type === "area") out += `<polygon points="${[[pts[0][0], vy(0)], ...pts, [pts[pts.length - 1][0], vy(0)]].map(p => p.join(",")).join(" ")}" fill="${col(si, 0)}" fill-opacity="0.55"/>`;
          out += `<polyline points="${pts.map(p => p.join(",")).join(" ")}" fill="none" stroke="${col(si, 0)}" stroke-width="3"/>`;
          if (ch.type === "line") pts.forEach((p, i) => { out += `<circle cx="${p[0]}" cy="${p[1]}" r="4.5" fill="${col(si, 0)}"/>`; if (s.showVal) out += `<text x="${p[0]}" y="${p[1] - 9}" text-anchor="middle" fill="${txt}" font-size="${fs * 0.9}">${fmt(s.vals[i])}</text>`; });
        });
      }
      for (let i = 0; i < n; i += catStep) {
        const label = esc(String(cats[i]).slice(0, 24));
        if (horiz) out += `<text x="${x0 - 6}" y="${y0 + (y1 - y0) * (i + 0.5) / n + fs / 3}" text-anchor="end" fill="${txt}">${label}</text>`;
        else out += `<text x="${sx(i)}" y="${y1 + fs * 1.4}" text-anchor="middle" fill="${txt}">${label}</text>`;
      }
      out += `<line x1="${x0}" y1="${horiz ? y0 : vy(0)}" x2="${horiz ? x0 : x1}" y2="${horiz ? y1 : vy(0)}" stroke="#888"/>`;
    }
    if (showLegend) {
      if (legendRight) legendItems.forEach((it, i) => { out += `<rect x="${W - legW + 6}" y="${(H - legendItems.length * fs * 1.6) / 2 + i * fs * 1.6}" width="${fs}" height="${fs}" fill="${it.c}"/><text x="${W - legW + 10 + fs}" y="${(H - legendItems.length * fs * 1.6) / 2 + i * fs * 1.6 + fs * 0.85}" fill="${txt}">${esc(String(it.t).slice(0, 22))}</text>`; });
      else { const wEach = (W - 20) / legendItems.length; legendItems.forEach((it, i) => { out += `<rect x="${10 + i * wEach}" y="${H - fs * 1.5}" width="${fs}" height="${fs}" fill="${it.c}"/><text x="${14 + fs + i * wEach}" y="${H - fs * 0.6}" fill="${txt}">${esc(String(it.t).slice(0, 26))}</text>`; }); }
    }
    return out + "</svg>";
  }

  // ---- table ----
  async function tableHtml(tbl, deck, boxW, boxH) {
    const grid = descs(kid(tbl, "tblGrid"), "gridCol").map(g => attrNum(g, "w"));
    const tblPr = kid(tbl, "tblPr"); const hasStyle = !!(tblPr && kid(tblPr, "tableStyleId"));
    const firstRow = tblPr && attr(tblPr, "firstRow") === "1", band = tblPr && attr(tblPr, "bandRow") === "1";
    const accent = "#" + (deck.theme.accent1 || "4472C4");
    const tint = (a) => "#" + rgbToHex(tintRgb(hexToRgb(accent.slice(1)), a));
    const totalW = grid.reduce((a, b) => a + b, 0) || 1;
    let html = `<table style="width:${(boxW).toFixed(1)}px;border-collapse:collapse;table-layout:fixed"><colgroup>${grid.map(w => `<col style="width:${(w / totalW * boxW).toFixed(1)}px">`).join("")}</colgroup>`;
    const rows = kids(tbl, "tr");
    for (let r = 0; r < rows.length; r++) {
      const hPx = attrNum(rows[r], "h") / EMU_PX;
      html += `<tr style="height:${hPx.toFixed(1)}px">`;
      for (const tc of kids(rows[r], "tc")) {
        if (attr(tc, "hMerge") === "1" || attr(tc, "vMerge") === "1") continue;
        const tcPr = kid(tc, "tcPr");
        let bg = tcPr ? fillOf(tcPr, deck) : null, color = "#000", bold = false;
        if ((!bg || bg === "none") && hasStyle) {
          if (firstRow && r === 0) { bg = accent; color = "#fff"; bold = true; }
          else if (band) bg = ((r - (firstRow ? 1 : 0)) % 2 === 0) ? tint(0.4) : tint(0.2);
        }
        const sideB = (name) => { const ln = tcPr ? kid(tcPr, name) : null; if (!ln || kid(ln, "noFill")) return hasStyle && !ln ? "1px solid #fff" : "none"; const sf = kid(ln, "solidFill"); const c = sf ? colorOf(sf, deck) : null; return c ? `${Math.max(1, attrNum(ln, "w", 12700) / EMU_PX).toFixed(1)}px solid ${c.css}` : "none"; };
        const anchor = attr(tcPr, "anchor", "t");
        const marL = attrNum(tcPr, "marL", 91440) / EMU_PX, marT = attrNum(tcPr, "marT", 45720) / EMU_PX, marR = attrNum(tcPr, "marR", 91440) / EMU_PX, marB = attrNum(tcPr, "marB", 45720) / EMU_PX;
        const tb = kid(tc, "txBody");
        let inner = "";
        if (tb) {
          const fake = tb.cloneNode(true);
          const bp = kid(fake, "bodyPr"); if (bp) { ["lIns", "tIns", "rIns", "bIns"].forEach(a => bp.setAttribute(a, "0")); }
          inner = textBodyHtml(fake, deck, [], { defSz: 18, textColor: color, forceColor: color, skipDefault: true, anchor: "t" }).replace("position:absolute;inset:0;", "position:static;").replace(/justify-content:[^;]+;/, "");
          if (bold) inner = inner.replace(/font-size:/g, "font-weight:700;font-size:");
        }
        html += `<td ${attr(tc, "gridSpan") ? `colspan="${attr(tc, "gridSpan")}"` : ""} ${attr(tc, "rowSpan") ? `rowspan="${attr(tc, "rowSpan")}"` : ""} style="background:${bg && bg !== "none" ? bg : "transparent"};border-top:${sideB("lnT")};border-bottom:${sideB("lnB")};border-left:${sideB("lnL")};border-right:${sideB("lnR")};padding:${marT}px ${marR}px ${marB}px ${marL}px;vertical-align:${anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top"};overflow:hidden">${inner}</td>`;
      }
      html += "</tr>";
    }
    return html + "</table>";
  }

  // ---- shape tree ----
  async function renderTree(tree, sc, T, filter) {
    let html = "";
    for (const n of [...tree.children]) {
      const ln = n.localName;
      if (ln === "sp" || ln === "cxnSp") { if (!filter || filter(n)) html += await renderSp(n, sc, T); }
      else if (ln === "pic") { if (!filter || filter(n)) html += await renderPic(n, sc, T); }
      else if (ln === "graphicFrame") { if (!filter || filter(n)) html += await renderFrame(n, sc, T); }
      else if (ln === "grpSp") {
        const g = xfrmOf(n);
        let nt = T;
        if (g && g.chExt && g.chExt.w && g.chExt.h) { const kx = g.w / g.chExt.w, ky = g.h / g.chExt.h; nt = { sx: T.sx * kx, sy: T.sy * ky, tx: T.tx + T.sx * (g.x - g.chOff.x * kx), ty: T.ty + T.sy * (g.y - g.chOff.y * ky) }; }
        html += await renderTree(n, sc, nt, filter);
      }
    }
    return html;
  }
  function geomFor(n, sc) {
    let g = xfrmOf(n);
    if (!g) { const ph = phInfo(n); if (ph) { const lay = findPh(sc.layoutDoc, ph); g = lay ? xfrmOf(lay) : null; if (!g && lay) { const mph = phInfo(lay); const m = findPh(sc.masterDoc, mph || ph); g = m ? xfrmOf(m) : null; } if (!g) { const m = findPh(sc.masterDoc, ph); g = m ? xfrmOf(m) : null; } } }
    return g;
  }
  function styleChainFor(n, sc) {
    const ph = phInfo(n); const chain = [];
    if (ph) {
      const lay = findPh(sc.layoutDoc, ph); if (lay) chain.push(path(lay, "txBody", "lstStyle"));
      const mph = findPh(sc.masterDoc, lay ? phInfo(lay) : ph); if (mph) chain.push(path(mph, "txBody", "lstStyle"));
      const tx = descs(sc.masterDoc, "txStyles")[0];
      const bt = baseType(ph.type); chain.push(tx ? kid(tx, bt === "title" ? "titleStyle" : (bt === "body" ? "bodyStyle" : "otherStyle")) : null);
    }
    return chain.filter(Boolean);
  }
  async function renderSp(n, sc, T) {
    const g = geomFor(n, sc); if (!g) return "";
    const spPr = kid(n, "spPr"), style = kid(n, "style"), ph = phInfo(n);
    const geomN = spPr ? kid(spPr, "prstGeom") : null; const prst = geomN ? attr(geomN, "prst", "rect") : "rect";
    const b = boxStyle(g, T);
    const phClr = null;
    // line connector
    if (n.localName === "cxnSp" || /^(line|straightConnector1)$/.test(prst)) {
      const l = lineOf(spPr, sc.deck, phClr, style) || { w: 1.33, color: "#000", dash: "solid" };
      const x1 = g.flipH ? b.w : 0, x2 = g.flipH ? 0 : b.w, y1 = g.flipV ? b.h : 0, y2 = g.flipV ? 0 : b.h;
      return `<svg style="position:absolute;left:${b.x}px;top:${b.y}px;width:${Math.max(1, b.w)}px;height:${Math.max(1, b.h)}px;overflow:visible"><line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${l.color}" stroke-width="${l.w}" stroke-dasharray="${dashCss(l.dash) === "dashed" ? "8 5" : dashCss(l.dash) === "dotted" ? "2 4" : "none"}"/></svg>`;
    }
    let bg = fillOf(spPr, sc.deck, phClr, style); if (ph && !spPr) bg = null;
    const ln = lineOf(spPr, sc.deck, phClr, style);
    let radius = "", clip = "";
    if (prst === "ellipse") radius = "border-radius:50%;";
    else if (prst === "roundRect") radius = `border-radius:${Math.min(b.w, b.h) * 0.16}px;`;
    else if (prst === "triangle") clip = "clip-path:polygon(50% 0,100% 100%,0 100%);";
    else if (prst === "diamond") clip = "clip-path:polygon(50% 0,100% 50%,50% 100%,0 50%);";
    else if (prst === "rtTriangle") clip = "clip-path:polygon(0 0,100% 100%,0 100%);";
    const fontRef = style ? kid(style, "fontRef") : null; const fr = fontRef ? colorOf(fontRef, sc.deck) : null;
    const chain = styleChainFor(n, sc);
    const tb = kid(n, "txBody");
    const bt = ph ? baseType(ph.type) : null;
    const text = tb ? textBodyHtml(tb, sc.deck, chain, { defSz: bt === "title" ? 44 : (bt === "body" ? 28 : 18), textColor: fr ? fr.css : "#000", forceColor: fr ? fr.css : null, anchor: bt === "title" ? "ctr" : "t" }) : "";
    if (!bg && !ln && !text) return "";
    return `<div style="position:absolute;${b.css}${bg && bg !== "none" ? `background:${bg};` : ""}${ln ? `border:${ln.w}px ${dashCss(ln.dash)} ${ln.color};` : ""}${radius}${clip}box-sizing:border-box">${text}</div>`;
  }
  async function renderPic(n, sc, T) {
    const g = geomFor(n, sc); if (!g) return "";
    const blip = descs(n, "blip")[0]; const rid = blip ? blip.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed") : null;
    const rel = rid ? sc.rels[rid] : null; const url = rel && rel.target ? await mediaUrl(sc.deck, rel.target) : null;
    const b = boxStyle(g, T);
    if (!url) return `<div style="position:absolute;${b.css}border:1px dashed #bbb;box-sizing:border-box"></div>`;
    const src = descs(n, "srcRect")[0]; const l = attrNum(src, "l") / 100000, t = attrNum(src, "t") / 100000, r = attrNum(src, "r") / 100000, bt = attrNum(src, "b") / 100000;
    const w = 1 - l - r || 1, h = 1 - t - bt || 1;
    return `<div style="position:absolute;${b.css}overflow:hidden"><img src="${url}" style="position:absolute;width:${(100 / w).toFixed(2)}%;height:${(100 / h).toFixed(2)}%;left:${(-l / w * 100).toFixed(2)}%;top:${(-t / h * 100).toFixed(2)}%;${g.flipH ? "transform:scaleX(-1);" : ""}"></div>`;
  }
  async function renderFrame(n, sc, T) {
    const g = geomFor(n, sc); if (!g) return "";
    const b = boxStyle(g, T);
    const gd = descs(n, "graphicData")[0]; const uri = gd ? attr(gd, "uri", "") : "";
    if (/table/.test(uri)) { const tbl = descs(gd, "tbl")[0]; return `<div style="position:absolute;${b.css}">${await tableHtml(tbl, sc.deck, b.w, b.h)}</div>`; }
    if (/chart/.test(uri)) {
      const c = descs(gd, "chart")[0]; const rid = c ? c.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") : null; const rel = rid ? sc.rels[rid] : null;
      const doc = rel && rel.target ? await sc.deck.xml(rel.target) : null; const ch = doc ? parseChart(doc, sc.deck) : null;
      if (ch && ch.series) return `<div style="position:absolute;${b.css}">${chartSvg(ch, Math.round(b.w), Math.round(b.h), sc.deck)}</div>`;
      return `<div style="position:absolute;${b.css}border:1px dashed #999;display:flex;align-items:center;justify-content:center;font:14px Arial;color:#777">Chart (${esc(ch && ch.unsupported || "unsupported")}) cannot be drawn</div>`;
    }
    return `<div style="position:absolute;${b.css}border:1px dashed #bbb;display:flex;align-items:center;justify-content:center;font:13px Arial;color:#888">Content not supported (SmartArt / object)</div>`;
  }

  // ---- one slide ----
  async function renderSlide(deck, slidePath) {
    const doc = await deck.xml(slidePath); const rels = await deck.relsOf(slidePath);
    const layRel = Object.values(rels).find(r => /slideLayout$/.test(r.type));
    const layoutPath = layRel ? layRel.target : null;
    const layoutDoc = layoutPath ? await deck.xml(layoutPath) : null; const layoutRels = layoutPath ? await deck.relsOf(layoutPath) : {};
    const masRel = Object.values(layoutRels).find(r => /slideMaster$/.test(r.type));
    const master = masRel ? await deck.loadMaster(masRel.target) : { doc: null, rels: {}, theme: {}, clrMap: {} };
    deck.theme = master.theme; deck.clrMap = master.clrMap;
    // background: slide -> layout -> master
    const bgOf = async (d, rl) => {
      const bg = d ? descs(d, "bg")[0] : null; if (!bg) return null;
      const pr = kid(bg, "bgPr");
      if (pr) {
        const f = fillOf(pr, deck); if (f && f !== "none") return `background:${f};`;
        const bf = kid(pr, "blipFill"); const bl = bf ? descs(bf, "blip")[0] : null;
        if (bl) { const rel = rl[bl.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed")]; const url = rel && rel.target ? await mediaUrl(deck, rel.target) : null; if (url) return `background:url(${url}) center/cover no-repeat;`; }
      }
      const ref = kid(bg, "bgRef"); if (ref) { const c = colorOf(ref, deck); if (c) return `background:${c.css};`; }
      return null;
    };
    const bgCss = (await bgOf(doc, rels)) || (await bgOf(layoutDoc, layoutRels)) || (await bgOf(master.doc, master.rels)) || "background:#fff;";
    const W = deck.cx / EMU_PX, H = deck.cy / EMU_PX;
    const root = { sx: 1, sy: 1, tx: 0, ty: 0 };
    let inner = "";
    const showMaster = attr(doc.documentElement, "showMasterSp") !== "0";
    const notPh = (n) => !phInfo(n);
    if (showMaster && master.doc && !(layoutDoc && attr(layoutDoc.documentElement, "showMasterSp") === "0")) { const t = descs(master.doc, "spTree")[0]; if (t) inner += await renderTree(t, { deck, rels: master.rels, layoutDoc: null, masterDoc: master.doc }, root, notPh); }
    if (showMaster && layoutDoc) { const t = descs(layoutDoc, "spTree")[0]; if (t) inner += await renderTree(t, { deck, rels: layoutRels, layoutDoc: null, masterDoc: master.doc }, root, notPh); }
    const tree = descs(doc, "spTree")[0];
    if (tree) inner += await renderTree(tree, { deck, rels, layoutDoc, masterDoc: master.doc }, root, null);
    const el0 = document.createElement("div");
    el0.className = "pptSlide";
    el0.setAttribute("style", `position:relative;width:${W}px;height:${H}px;overflow:hidden;${bgCss}font-family:Calibri,Carlito,Arial,sans-serif`);
    el0.innerHTML = inner;
    return el0;
  }

  // ---- tool UI ----
  function buildPptToPdf() {
    const s = section("pptToPdfTool", "PowerPoint to PDF", "Choose a .pptx file. Slides are shown below, then saved as PDF with your browser's print window.");
    const input = el("input", { type: "file", id: "pptToPdfInput", accept: ".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation" });
    const info = el("div", { id: "pptToPdfInfo", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    const btn = el("button", { id: "pptToPdfBtn", type: "button", text: "Show slides" });
    const sizeSel = el("select", { id: "pptToPdfSize", style: "display:none;margin:10px 0" });
    [["a4", "Page size: A4 (standard)"], ["letter", "Page size: Letter"], ["slide", "Page size: same as slide"]].forEach(([v, t]) => sizeSel.appendChild(el("option", { value: v, text: t })));
    const pdfBtn = el("button", { id: "pptToPdfDirect", type: "button", text: "Download PDF", style: "display:none" });
    const saveBtn = el("button", { id: "pptToPdfSave", type: "button", text: "Print / Save as PDF (selectable text)", style: "display:none" });
    const result = el("div", { id: "pptToPdfResult", style: "color:#79a9ff;font-size:13px;overflow-wrap:anywhere" });
    const preview = el("div", { id: "pptToPdfPreview", style: "margin:14px 0;display:flex;flex-direction:column;gap:12px" });
    s.append(input, info, btn, sizeSel, pdfBtn, saveBtn, result, preview, backButton());
    const run = makeRunner(btn, info, "Show slides");
    let slides = [], deckSize = null;
    input.addEventListener("change", () => { const f = input.files && input.files[0]; info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : ""; result.textContent = ""; preview.innerHTML = ""; saveBtn.style.display = "none"; pdfBtn.style.display = "none"; sizeSel.style.display = "none"; slides = []; });
    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PowerPoint (.pptx) file first!"); return; }
      if (!/\.pptx$/i.test(file.name)) { alert("Please choose a .pptx file. Old .ppt files are not supported: open them in PowerPoint and save as .pptx."); return; }
      if (!run.start("Reading slides…")) return;
      preview.innerHTML = ""; result.textContent = ""; saveBtn.style.display = "none"; pdfBtn.style.display = "none"; sizeSel.style.display = "none"; slides = [];
      try {
        const deck = await loadPptx(file);
        run.check();
        deckSize = { cx: deck.cx, cy: deck.cy };
        const total = deck.slidePaths.length;
        if (!total) throw new Error("No slides found in this file.");
        const W = deck.cx / EMU_PX, previewW = Math.min(preview.clientWidth || 600, 900), k = previewW / W;
        for (let i = 0; i < total; i++) {
          run.check(); info.textContent = `Slide ${i + 1} of ${total}…`; btn.textContent = `Slide ${i + 1}/${total}`; await tick();
          const slide = await renderSlide(deck, deck.slidePaths[i]);
          slides.push(slide);
          if (i < 60) {
            const wrap = el("div", { style: `width:${(W * k).toFixed(1)}px;height:${(deck.cy / EMU_PX * k).toFixed(1)}px;border:1px solid #41617f;overflow:hidden;background:#fff;flex:0 0 auto` });
            const c = slide.cloneNode(true); c.style.transformOrigin = "0 0"; c.style.transform = `scale(${k})`;
            wrap.appendChild(c); preview.appendChild(wrap);
          }
        }
        info.textContent = `${total} slide(s) ready.` + (total > 60 ? " (Preview shows the first 60; the PDF has all of them.)" : "");
        result.textContent = "Check the slides below, then tap Save as PDF.";
        saveBtn.style.display = "inline-block"; pdfBtn.style.display = "inline-block"; sizeSel.style.display = "block";
        result.textContent = "Check the slides below, then tap Download PDF.";
      } catch (e) {
        if (e.message === "TASK_CANCELLED") { info.textContent = "Cancelled."; result.textContent = ""; }
        else { console.error(e); info.textContent = "Failed: " + (e.message || e); }
      } finally { run.finish(); }
    });
    pdfBtn.addEventListener("click", async () => {
      if (!slides.length || !deckSize) return;
      if (!(window.jspdf && window.jspdf.jsPDF)) { alert("PDF library did not load. Check the internet and reload."); return; }
      pdfBtn.disabled = true; const old = pdfBtn.textContent;
      try {
        const SW = deckSize.cx / 914400 * 96, SH = deckSize.cy / 914400 * 96, ser = new XMLSerializer();
        const scale = Math.min(2, 2400 / SW);
        let pdf = null;
        for (let i = 0; i < slides.length; i++) {
          pdfBtn.textContent = `Page ${i + 1}/${slides.length}…`; result.textContent = `Making page ${i + 1} of ${slides.length}…`; await tick();
          const c = slides[i].cloneNode(true); c.setAttribute("xmlns", "http://www.w3.org/1999/xhtml");
          const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${SW}" height="${SH}" viewBox="0 0 ${SW} ${SH}"><foreignObject x="0" y="0" width="${SW}" height="${SH}">${ser.serializeToString(c)}</foreignObject></svg>`;
          const img = new Image();
          await new Promise((res, rej) => { img.onload = res; img.onerror = () => rej(new Error("Could not draw slide " + (i + 1))); img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg); });
          const cv = document.createElement("canvas"); cv.width = Math.round(SW * scale); cv.height = Math.round(SH * scale);
          const g = cv.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(img, 0, 0, cv.width, cv.height);
          const url = cv.toDataURL("image/jpeg", 0.92);
          const sw = deckSize.cx / 12700, sh = deckSize.cy / 12700, land = sw >= sh;
          const std = sizeSel.value === "a4" ? [595.28, 841.89] : sizeSel.value === "letter" ? [612, 792] : null;
          const pw = std ? (land ? std[1] : std[0]) : sw, ph = std ? (land ? std[0] : std[1]) : sh;
          const k = Math.min(pw / sw, ph / sh), dw = sw * k, dh = sh * k;
          if (!pdf) pdf = new window.jspdf.jsPDF({ orientation: land ? "l" : "p", unit: "pt", format: [pw, ph], compress: true });
          else pdf.addPage([pw, ph], land ? "l" : "p");
          pdf.addImage(url, "JPEG", (pw - dw) / 2, (ph - dh) / 2, dw, dh);
        }
        const f = input.files[0];
        downloadBlob(pdf.output("blob"), baseName(f.name) + ".pdf");
        result.textContent = "PDF downloaded.";
      } catch (e) { console.error(e); result.textContent = "Failed: " + (e.message || e); }
      finally { pdfBtn.disabled = false; pdfBtn.textContent = old; }
    });
    saveBtn.addEventListener("click", () => {
      if (!slides.length || !deckSize) return;
      ["pptToPdfPrintHost", "pptToPdfPrintStyle", "excelToPdfExportRoot", "excelToPdfPrintStyle", "my-pdf-tools-word-print-style"].forEach(id => { const o = document.getElementById(id); if (o) o.remove(); });
      const host = el("div", { id: "pptToPdfPrintHost", style: "display:none" });
      const SW = deckSize.cx / 914400 * 96, SH = deckSize.cy / 914400 * 96;
      const canDiv = !!(window.CSS && CSS.supports && CSS.supports("width", "calc(100vw / 1px)"));
      const pageW = canDiv ? "100vw" : "780px";
      slides.forEach(sl => {
        const wrap = document.createElement("div"); wrap.className = "pptPage";
        wrap.style.cssText = `position:relative;width:${pageW};height:calc(${pageW} * ${(SH / SW).toFixed(5)});overflow:hidden;break-inside:avoid;` + (host.children.length ? "break-before:page;page-break-before:always;" : "");
        const c = sl.cloneNode(true);
        c.style.transformOrigin = "0 0"; c.style.position = "absolute"; c.style.left = "0"; c.style.top = "0";
        c.style.transform = canDiv ? `scale(calc(100vw / ${SW.toFixed(2)}px))` : `scale(${(780 / SW).toFixed(5)})`;
        wrap.appendChild(c); host.appendChild(wrap);
      });
      host.lastElementChild.style.pageBreakAfter = "auto"; host.lastElementChild.style.breakAfter = "auto";
      document.body.appendChild(host);
      const wIn = deckSize.cx / 914400, hIn = deckSize.cy / 914400;
      const st = el("style", { id: "pptToPdfPrintStyle" });
      st.textContent = `@page{size:${wIn.toFixed(3)}in ${hIn.toFixed(3)}in;margin:0}
@media print{:root{color-scheme:light!important}html,body{background:#fff!important;background-image:none!important;margin:0!important;padding:0!important;min-height:0!important;height:auto!important;overflow:visible!important}
body>*:not(#pptToPdfPrintHost){display:none!important}
#pptToPdfPrintHost{display:block!important}
#pptToPdfPrintHost .pptSlide{-webkit-print-color-adjust:exact;print-color-adjust:exact;margin:0!important}}`;
      document.head.appendChild(st);
      result.textContent = "Print window is opening: choose “Save as PDF”, then tap the download button. If it does not open, use Chrome.";
      setTimeout(() => { try { window.print(); } catch (e) { result.textContent = "Printing is not supported here. Open this app in Chrome. " + (e.message || ""); } }, 400);
    });
    return s;
  }

  // =====================================================================
  // wiring: cards, sections and tool switching
  // =====================================================================
  const TOOLS = {};
  function register(name, desc, buildFn) {
    const sec = buildFn();
    TOOLS[name] = sec;
    document.querySelector(".app-shell").insertBefore(sec, document.querySelector(".app-shell script") || null);
    const grid = document.querySelector(".tools-container");
    if (grid) grid.appendChild(el("div", { class: "tool-card", onclick: `openTool('${name}')` }, [el("h3", { text: name }), el("p", { text: desc })]));
  }

  function init() {
    register("PDF to PowerPoint", "Convert PDF pages into slides", buildPdfToPpt);
    register("Data to PowerPoint", "Excel, Word or PDF into slides and charts", buildDataToPpt);
    register("PowerPoint to PDF", "Convert PowerPoint slides into PDF", buildPptToPdf);
    if (window.PPT_EXTRA_TOOLS) window.PPT_EXTRA_TOOLS(register, { $, el, section, backButton, field, select, makeRunner, downloadBlob, pptxToBlob, fmtSize, baseName, tick, needLibs });
    const tag = document.querySelector("#homePage .step-tag");
    if (tag) tag.textContent = (9 + Object.keys(TOOLS).length) + " TOOLS";

    const origOpen = window.openTool, origHome = window.goHome;
    const hideMine = () => Object.values(TOOLS).forEach(s => { s.style.display = "none"; });
    window.openTool = function (name) {
      hideMine();
      if (TOOLS[name]) {
        $("homePage").style.display = "none";
        document.querySelectorAll(".image-tool").forEach(s => { if (!Object.values(TOOLS).includes(s)) s.style.display = "none"; });
        TOOLS[name].style.display = "block";
        return;
      }
      return origOpen.apply(this, arguments);
    };
    window.goHome = function () { hideMine(); return origHome.apply(this, arguments); };
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
