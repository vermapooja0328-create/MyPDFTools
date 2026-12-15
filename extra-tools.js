/* extra-tools.js — extra PDF tools, independent of script.js / excel-engine.js / ppt-tools.js
   1) Organize Pages (rotate / delete / reorder)   2) Protect / Unlock PDF
   3) Watermark & Page Numbers   4) PDF to Text   5) Sign PDF   6) Scan to Searchable PDF
   Cards and sections are created here, so index.html only needs the <script> tag. */
(function () {
  "use strict";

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
  const MUTED = "color:#9aabc2;font-size:13px";
  const INFO = "color:#79a9ff;font-size:13px;overflow-wrap:anywhere;margin:6px 0";

  function downloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const a = el("a", { href: url, download: fileName });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }
  const pdfBlob = (bytes) => new Blob([bytes], { type: "application/pdf" });

  function makeRunner(button, statusEl, label) {
    const cancel = el("button", { type: "button", text: "Cancel",
      style: "display:none;background:#dc2626;color:#fff;border:none;padding:12px 20px;margin:10px 0;border-radius:8px;font-weight:bold;cursor:pointer" });
    button.insertAdjacentElement("afterend", cancel);
    const r = { running: false, cancelled: false, cancel };
    cancel.addEventListener("click", () => { if (r.running) { r.cancelled = true; cancel.disabled = true; cancel.textContent = "Cancelling..."; statusEl.textContent = "Cancelling…"; if (r.onCancel) r.onCancel(); } });
    r.start = (msg) => { if (r.running) return false; r.running = true; r.cancelled = false; button.disabled = true; button.textContent = msg; cancel.style.display = "inline-block"; cancel.disabled = false; cancel.textContent = "Cancel"; return true; };
    r.check = () => { if (r.cancelled) { const e = new Error("TASK_CANCELLED"); e.code = "TASK_CANCELLED"; throw e; } };
    r.finish = () => { r.running = false; r.cancelled = false; r.onCancel = null; button.disabled = false; button.textContent = label; cancel.style.display = "none"; };
    return r;
  }
  function section(id, title, intro) {
    const s = el("section", { id, class: "image-tool", style: "display:none" });
    s.appendChild(el("h2", { text: title }));
    s.appendChild(el("p", { text: intro }));
    return s;
  }
  // Friendly "for best results" card, same look in every OCR tool.
  function tipCard(lines, warn) {
    const d = el("div", { style: "margin:12px 0;padding:14px 16px;border-radius:14px;background:linear-gradient(135deg,rgba(20,184,166,.14),rgba(59,130,246,.10));border:1px solid rgba(20,184,166,.35);line-height:1.5;font-size:14px;" });
    d.innerHTML = '<div style="font-weight:800;font-size:15px;margin-bottom:6px;">💡 For best results</div><ul style="margin:0 0 8px 18px;padding:0;">' + lines.map(l => "<li>" + l + "</li>").join("") + '</ul><div style="opacity:.85;">⚠️ ' + warn + "</div>";
    return d;
  }
  const backButton = () => el("button", { type: "button", class: "back-button", text: "← Back to Home", onclick: "goHome()" });
  const field = (labelText, control) => el("div", {}, [el("label", { style: "display:block;margin:10px 0 2px;" + MUTED, text: labelText }), control]);
  const select = (id, options, value) => { const s = el("select", { id }); options.forEach(([v, t]) => s.appendChild(el("option", { value: v, text: t }))); if (value) s.value = value; return s; };
  const checkbox = (id, text, checked) => { const c = el("input", { type: "checkbox", id }); if (checked) c.checked = true; return el("label", { style: "display:block;margin:10px 0;" + MUTED }, [c, el("span", { text: " " + text })]); };
  const needLibs = (names) => names.filter(n => !window[n]);
  const friendly = (e) => {
    const m = String((e && e.message) || e);
    if (e && (e.name === "PasswordException" || /password/i.test(m))) return "This PDF needs a password (or the password is wrong).";
    if (/encrypted/i.test(m)) return "This PDF is protected. Use Protect / Unlock PDF first.";
    return m;
  };
  const readBytes = async (file) => new Uint8Array(await file.arrayBuffer());
  async function openPdfJs(file, password) {
    return await pdfjsLib.getDocument({ data: await readBytes(file), password: password || undefined }).promise;
  }
  async function renderCanvas(page, scale) {
    const vp = page.getViewport({ scale });
    const c = document.createElement("canvas"); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
    const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: g, viewport: vp }).promise;
    return c;
  }
  const canvasToJpegBytes = (c, q) => new Promise(res => c.toBlob(b => b.arrayBuffer().then(a => res(new Uint8Array(a))), "image/jpeg", q));
  const canvasToPngBytes = (c) => new Promise(res => c.toBlob(b => b.arrayBuffer().then(a => res(new Uint8Array(a))), "image/png"));
  const hexToRgb01 = (h) => { const n = parseInt(h.replace("#", ""), 16); return [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255]; };

  // =====================================================================
  // 1) ORGANIZE PAGES
  // =====================================================================
  function buildOrganize() {
    const s = section("organizeTool", "Organize Pages", "Rotate, delete or reorder PDF pages, then save the new PDF.");
    const input = el("input", { type: "file", id: "organizeInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "organizeInfo", style: INFO });
    const grid = el("div", { id: "organizeGrid", style: "display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:10px;margin:12px 0" });
    const btn = el("button", { id: "organizeBtn", type: "button", text: "Save new PDF", style: "display:none" });
    s.append(input, info, grid, btn, backButton());
    const run = makeRunner(btn, info, "Save new PDF");
    let file = null, items = [];

    const draw = () => {
      grid.innerHTML = "";
      items.forEach((it, idx) => {
        const tile = el("div", { style: `background:#0e1929;border:1px solid ${it.del ? "#dc2626" : "#2b3b52"};border-radius:10px;padding:6px;text-align:center;opacity:${it.del ? 0.35 : 1}` });
        const box = el("div", { style: "height:120px;display:flex;align-items:center;justify-content:center;overflow:hidden" });
        if (it.thumb) { const im = el("img", { src: it.thumb, style: `max-width:100%;max-height:118px;transform:rotate(${it.rot}deg);background:#fff` }); box.appendChild(im); }
        tile.appendChild(box);
        tile.appendChild(el("div", { style: MUTED, text: `Page ${it.src + 1}${it.rot ? " · " + it.rot + "°" : ""}` }));
        const mk = (t, fn, title) => { const b = el("button", { type: "button", text: t, title, style: "padding:6px 9px;margin:2px;min-width:34px;font-size:15px" }); b.addEventListener("click", fn); return b; };
        const row = el("div", {});
        row.append(
          mk("◀", () => { if (idx > 0) { [items[idx - 1], items[idx]] = [items[idx], items[idx - 1]]; draw(); } }, "Move left"),
          mk("↻", () => { it.rot = (it.rot + 90) % 360; draw(); }, "Rotate"),
          mk(it.del ? "↩" : "✕", () => { it.del = !it.del; draw(); }, "Delete / restore"),
          mk("▶", () => { if (idx < items.length - 1) { [items[idx + 1], items[idx]] = [items[idx], items[idx + 1]]; draw(); } }, "Move right")
        );
        tile.appendChild(row); grid.appendChild(tile);
      });
      const keep = items.filter(i => !i.del).length;
      info.textContent = `${file.name} · ${items.length} page(s) · ${keep} will be kept`;
    };

    input.addEventListener("change", async () => {
      grid.innerHTML = ""; btn.style.display = "none"; items = []; file = input.files && input.files[0];
      if (!file) { info.textContent = ""; return; }
      const miss = needLibs(["pdfjsLib", "PDFLib"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      info.textContent = "Loading pages…";
      try {
        const pdf = await openPdfJs(file);
        for (let i = 1; i <= pdf.numPages; i++) items.push({ src: i - 1, rot: 0, del: false, thumb: null });
        if (pdf.numPages > 300) throw new Error("This PDF has more than 300 pages; please split it first.");
        btn.style.display = "inline-block"; draw();
        for (let i = 1; i <= pdf.numPages; i++) {
          if (file !== input.files[0]) return;
          const page = await pdf.getPage(i); const c = await renderCanvas(page, 0.28);
          const it = items.find(x => x.src === i - 1); if (it) it.thumb = c.toDataURL("image/jpeg", 0.7);
          if (i % 4 === 0 || i === pdf.numPages) draw();
          await tick();
        }
        draw();
      } catch (e) { info.textContent = "Failed: " + friendly(e); }
    });

    btn.addEventListener("click", async () => {
      if (!file) return;
      const keep = items.filter(i => !i.del);
      if (!keep.length) { alert("All pages are deleted. Keep at least one page."); return; }
      if (!run.start("Saving…")) return;
      try {
        const src = await PDFLib.PDFDocument.load(await readBytes(file));
        const out = await PDFLib.PDFDocument.create();
        const pages = await out.copyPages(src, keep.map(k => k.src));
        pages.forEach((p, i) => { const base = p.getRotation().angle || 0; p.setRotation(PDFLib.degrees((base + keep[i].rot) % 360)); out.addPage(p); });
        run.check();
        const bytes = await out.save();
        downloadBlob(pdfBlob(bytes), baseName(file.name) + "_organized.pdf");
        info.textContent = `Saved: ${keep.length} page(s) · ${fmtSize(bytes.length)}`;
      } catch (e) { info.textContent = e.code === "TASK_CANCELLED" ? "Cancelled." : "Failed: " + friendly(e); }
      finally { run.finish(); }
    });
    return s;
  }

  // =====================================================================
  // 2) PROTECT / UNLOCK
  // =====================================================================
  function buildProtect() {
    const s = section("protectTool", "Protect / Unlock PDF", "Add a password to a PDF, or remove the password from a PDF you can open.");
    const input = el("input", { type: "file", id: "protectInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "protectInfo", style: INFO });
    const mode = select("protectMode", [["protect", "Protect: add a password"], ["unlock", "Unlock: remove the password"]], "protect");
    const pass = el("input", { type: "password", id: "protectPass", placeholder: "Password", autocomplete: "off" });
    const pass2 = el("input", { type: "password", id: "protectPass2", placeholder: "Repeat password", autocomplete: "off" });
    const noPrint = checkbox("protectAllowPrint", "Allow printing", true);
    const q = select("protectQuality", [["1.5", "Standard (smaller file)"], ["2", "High"], ["3", "Very high (large file)"]], "2");
    const note = el("div", { style: "font-size:12px;line-height:1.5;margin:10px 0;padding:10px;border-left:3px solid #f2c879;background:#2a261b;color:#d8c89f;border-radius:5px", text: "Note: the new PDF is rebuilt from page pictures, so text in it cannot be selected or searched. Use Scan to Searchable PDF afterwards if you need that." });
    const btn = el("button", { id: "protectBtn", type: "button", text: "Protect PDF" });
    const result = el("div", { id: "protectResult", style: INFO });
    s.append(input, info, field("What do you want to do?", mode), field("Password", pass), field("Repeat password (protect only)", pass2), noPrint, field("Page quality", q), note, btn, result, backButton());
    const run = makeRunner(btn, info, "Protect PDF");
    const sync = () => { const p = mode.value === "protect"; pass2.parentElement.style.display = p ? "" : "none"; noPrint.style.display = p ? "block" : "none"; btn.textContent = p ? "Protect PDF" : "Unlock PDF"; };
    mode.addEventListener("change", sync); sync();
    input.addEventListener("change", () => { const f = input.files && input.files[0]; info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : ""; result.textContent = ""; });

    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PDF file first!"); return; }
      const isProtect = mode.value === "protect";
      if (isProtect) {
        if (!pass.value) { alert("Please type a password."); return; }
        if (pass.value !== pass2.value) { alert("The two passwords are different."); return; }
        if (!(window.jspdf && window.jspdf.jsPDF)) { alert("Library not loaded: jsPDF. Check internet and refresh."); return; }
      }
      const miss = needLibs(["pdfjsLib", "PDFLib"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start(isProtect ? "Protecting…" : "Unlocking…")) return;
      result.textContent = "";
      try {
        const pdf = await openPdfJs(file, isProtect ? "" : pass.value);
        const scale = Number(q.value);
        let out = null, jp = null;
        for (let n = 1; n <= pdf.numPages; n++) {
          run.check(); info.textContent = `Page ${n} of ${pdf.numPages}…`; await tick();
          const page = await pdf.getPage(n);
          const base = page.getViewport({ scale: 1 });
          const c = await renderCanvas(page, scale);
          if (isProtect) {
            const wPt = base.width, hPt = base.height, land = wPt > hPt;
            if (!jp) jp = new window.jspdf.jsPDF({ orientation: land ? "l" : "p", unit: "pt", format: [wPt, hPt], compress: true,
              encryption: { userPassword: pass.value, ownerPassword: pass.value + "_owner_" + Math.random().toString(36).slice(2), userPermissions: noPrint.querySelector("input").checked ? ["print"] : [] } });
            else jp.addPage([wPt, hPt], land ? "l" : "p");
            jp.addImage(c.toDataURL("image/jpeg", 0.9), "JPEG", 0, 0, wPt, hPt);
          } else {
            if (!out) out = await PDFLib.PDFDocument.create();
            const img = await out.embedJpg(await canvasToJpegBytes(c, 0.9));
            const pg = out.addPage([base.width, base.height]); pg.drawImage(img, { x: 0, y: 0, width: base.width, height: base.height });
          }
          c.width = 1; c.height = 1;
        }
        run.check();
        const blob = isProtect ? jp.output("blob") : pdfBlob(await out.save());
        downloadBlob(blob, baseName(file.name) + (isProtect ? "_protected.pdf" : "_unlocked.pdf"));
        info.textContent = isProtect ? "Done. Remember the password: it cannot be recovered." : "Done. The new PDF has no password.";
        result.textContent = `${pdf.numPages} page(s) · ${fmtSize(blob.size)}`;
      } catch (e) { info.textContent = e.code === "TASK_CANCELLED" ? "Cancelled." : "Failed: " + friendly(e); }
      finally { run.finish(); }
    });
    return s;
  }

  // =====================================================================
  // 3) WATERMARK & PAGE NUMBERS
  // =====================================================================
  function buildMark() {
    const s = section("markTool", "Watermark & Page Numbers", "Put a text watermark and/or page numbers on every page.");
    const input = el("input", { type: "file", id: "markInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "markInfo", style: INFO });
    const wmText = el("input", { type: "text", id: "markText", placeholder: "Watermark text (leave empty for none), e.g. CONFIDENTIAL" });
    const wmStyle = select("markStyle", [["diag", "Diagonal across the page"], ["flat", "Straight, centered"]], "diag");
    const wmColor = el("input", { type: "color", id: "markColor", value: "#666666", style: "height:44px;width:100%" });
    const wmOpacity = el("input", { type: "range", id: "markOpacity", min: "10", max: "80", value: "35", style: "width:100%" });
    const pnOn = checkbox("markNums", "Add page numbers", false);
    const pnPos = select("markNumPos", [["bc", "Bottom center"], ["br", "Bottom right"], ["bl", "Bottom left"], ["tc", "Top center"], ["tr", "Top right"]], "bc");
    const pnFmt = select("markNumFmt", [["n", "1, 2, 3"], ["pn", "Page 1"], ["pnn", "Page 1 of 10"], ["dash", "- 1 -"]], "pnn");
    const pnStart = el("input", { type: "number", id: "markNumStart", value: "1", min: "0", step: "1" });
    const btn = el("button", { id: "markBtn", type: "button", text: "Apply and download" });
    const result = el("div", { id: "markResult", style: INFO });
    s.append(input, info, field("Watermark text", wmText), field("Watermark style", wmStyle), field("Watermark colour", wmColor), field("Watermark strength (higher = darker)", wmOpacity), pnOn, field("Page number position", pnPos), field("Page number format", pnFmt), field("First page number", pnStart), btn, result, backButton());
    const run = makeRunner(btn, info, "Apply and download");
    input.addEventListener("change", () => { const f = input.files && input.files[0]; info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : ""; result.textContent = ""; });

    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PDF file first!"); return; }
      const text = wmText.value.trim(), nums = pnOn.querySelector("input").checked;
      if (!text && !nums) { alert("Type a watermark text or tick page numbers."); return; }
      const miss = needLibs(["PDFLib"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start("Working…")) return;
      try {
        const doc = await PDFLib.PDFDocument.load(await readBytes(file));
        const pages = doc.getPages(), total = pages.length;
        let wmImg = null, wmAspect = 1;
        if (text) {
          // text -> picture (so any language, including Hindi, works)
          const fs = 200, c = document.createElement("canvas"), g = c.getContext("2d");
          g.font = `bold ${fs}px "Noto Sans","Noto Sans Devanagari","Nirmala UI",Arial,sans-serif`;
          const w = Math.ceil(g.measureText(text).width) + 40; c.width = w; c.height = Math.ceil(fs * 1.5);
          g.font = `bold ${fs}px "Noto Sans","Noto Sans Devanagari","Nirmala UI",Arial,sans-serif`; g.textBaseline = "middle"; g.textAlign = "center";
          g.fillStyle = wmColor.value; g.fillText(text, w / 2, c.height / 2);
          wmImg = await doc.embedPng(await canvasToPngBytes(c)); wmAspect = c.width / c.height;
        }
        const font = nums ? await doc.embedFont(PDFLib.StandardFonts.Helvetica) : null;
        const start = Number(pnStart.value) || 1;
        for (let i = 0; i < total; i++) {
          run.check();
          const p = pages[i], { width: W, height: H } = p.getSize();
          if (wmImg) {
            const diag = wmStyle.value === "diag", ang = diag ? Math.atan2(H, W) * 180 / Math.PI * 0.8 : 0;
            let w = Math.min(W, H) * 0.8 * (diag ? 1.25 : 1.1); w = Math.min(w, W * 0.9 / (diag ? 0.8 : 1)); let h = w / wmAspect;
            const rad = ang * Math.PI / 180;
            // rotate about the centre: pdf-lib rotates around the draw origin, so shift the origin
            const x = W / 2 - (w / 2) * Math.cos(rad) + (h / 2) * Math.sin(rad), y = H / 2 - (w / 2) * Math.sin(rad) - (h / 2) * Math.cos(rad);
            p.drawImage(wmImg, { x, y, width: w, height: h, rotate: PDFLib.degrees(ang), opacity: Number(wmOpacity.value) / 100 });
          }
          if (nums) {
            const n = start + i, lastN = start + total - 1;
            const label = pnFmt.value === "n" ? String(n) : pnFmt.value === "pn" ? `Page ${n}` : pnFmt.value === "dash" ? `- ${n} -` : `Page ${n} of ${lastN}`;
            const size = 10, tw = font.widthOfTextAtSize(label, size), m = 28, pos = pnPos.value;
            const x = pos.endsWith("c") ? (W - tw) / 2 : pos.endsWith("r") ? W - m - tw : m;
            const y = pos.startsWith("b") ? m * 0.7 : H - m;
            p.drawText(label, { x, y, size, font, color: PDFLib.rgb(0.25, 0.25, 0.25) });
          }
          if (i % 10 === 0) { info.textContent = `Page ${i + 1} of ${total}…`; await tick(); }
        }
        const bytes = await doc.save();
        downloadBlob(pdfBlob(bytes), baseName(file.name) + "_marked.pdf");
        info.textContent = "Done."; result.textContent = `${total} page(s) · ${fmtSize(bytes.length)}`;
      } catch (e) { info.textContent = e.code === "TASK_CANCELLED" ? "Cancelled." : "Failed: " + friendly(e); }
      finally { run.finish(); }
    });
    return s;
  }

  // =====================================================================
  // OCR helper (Tesseract.js) shared by PDF to Text and Scan to Searchable PDF
  // =====================================================================
  async function makeOcrWorker(lang, onProgress, runner) {
    if (!window.Tesseract || typeof Tesseract.createWorker !== "function") throw new Error("OCR library did not load. Check internet and refresh.");
    const w = await Tesseract.createWorker(lang, 1, { logger: (m) => { if (m.status === "recognizing text" && onProgress) onProgress(Math.round((m.progress || 0) * 100)); } });
    if (runner) runner.onCancel = () => { try { w.terminate(); } catch (e) { /* ignore */ } };
    return w;
  }

  // =====================================================================
  // 4) PDF TO TEXT
  // =====================================================================
  function buildToText() {
    const s = section("pdfToTextTool", "PDF to Text", "Get the text of a PDF as a .txt file. Turn on OCR for scanned PDFs.");
    s.appendChild(tipCard(["A <b>normal PDF</b> (text can be selected) gives perfect text", "For a <b>scan or photo</b>: keep the page <b>flat and straight</b>, with <b>bright, even light</b> and no shadows", "Pick <b>Hindi + English</b> if the page has Hindi"], "Blurry or tilted pages may give a few wrong characters — please read the text once."));
    const input = el("input", { type: "file", id: "pdfToTextInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "pdfToTextInfo", style: INFO });
    const ocr = select("pdfToTextOcr", [["auto", "Automatic (OCR only for pages without text)"], ["off", "Never use OCR (fast)"], ["all", "Always use OCR (scans, Hindi problems)"]], "auto");
    const lang = select("pdfToTextLang", [["eng", "English"], ["hin+eng", "Hindi + English"], ["hin", "Hindi"]], "eng");
    const btn = el("button", { id: "pdfToTextBtn", type: "button", text: "Extract text" });
    const out = el("textarea", { id: "pdfToTextOut", rows: "12", style: "width:100%;margin:10px 0;display:none;background:#0c1726;color:#eef4ff;border:1px solid #2b3b52;border-radius:9px;padding:10px", readonly: "readonly" });
    const dl = el("button", { id: "pdfToTextDl", type: "button", text: "Download .txt", style: "display:none" });
    const cp = el("button", { id: "pdfToTextCopy", type: "button", text: "Copy text", style: "display:none;margin-left:8px" });
    s.append(input, info, field("OCR (reads text from pictures)", ocr), field("OCR language", lang), btn, out, dl, cp, backButton());
    const run = makeRunner(btn, info, "Extract text");
    let fileName = "text";
    input.addEventListener("change", () => { const f = input.files && input.files[0]; info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : ""; out.style.display = dl.style.display = cp.style.display = "none"; });

    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PDF file first!"); return; }
      const miss = needLibs(["pdfjsLib"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start("Extracting…")) return;
      fileName = baseName(file.name); out.style.display = dl.style.display = cp.style.display = "none";
      let worker = null;
      try {
        const pdf = await openPdfJs(file);
        const parts = []; let ocrPages = 0;
        for (let n = 1; n <= pdf.numPages; n++) {
          run.check(); info.textContent = `Page ${n} of ${pdf.numPages}…`; await tick();
          const page = await pdf.getPage(n);
          let text = "";
          if (ocr.value !== "all") {
            const items = (await page.getTextContent()).items.filter(i => i.str && i.str.trim());
            const rows = [];
            items.sort((a, b) => b.transform[5] - a.transform[5] || a.transform[4] - b.transform[4]).forEach(it => {
              const y = it.transform[5], r = rows.find(r => Math.abs(r.y - y) <= Math.max(2, (it.height || 8) * 0.4));
              if (r) r.items.push(it); else rows.push({ y, items: [it] });
            });
            text = rows.map(r => r.items.sort((a, b) => a.transform[4] - b.transform[4]).map(i => i.str).join(" ").replace(/\s+/g, " ").trim()).filter(Boolean).join("\n");
          }
          if (ocr.value === "all" || (ocr.value === "auto" && text.replace(/\s/g, "").length < 5)) {
            if (!worker) { info.textContent = "Loading OCR…"; worker = await makeOcrWorker(lang.value, (p) => { info.textContent = `Page ${n} of ${pdf.numPages} · OCR ${p}%`; }, run); }
            run.check();
            const c = await renderCanvas(page, 2.2);
            const r = await worker.recognize(c); text = (r.data.text || "").trim(); ocrPages++;
            c.width = 1; c.height = 1;
          }
          parts.push(`--- Page ${n} ---\n${text}`);
        }
        run.check();
        const all = parts.join("\n\n");
        out.value = all; out.style.display = "block"; dl.style.display = "inline-block"; cp.style.display = "inline-block";
        info.textContent = `Done: ${pdf.numPages} page(s), ${all.length.toLocaleString()} characters` + (ocrPages ? ` (OCR used on ${ocrPages} page(s))` : "") + ".";
      } catch (e) { info.textContent = e.code === "TASK_CANCELLED" || run.cancelled ? "Cancelled." : "Failed: " + friendly(e); }
      finally { if (worker) { try { await worker.terminate(); } catch (e) { /* ignore */ } } run.finish(); }
    });
    dl.addEventListener("click", () => downloadBlob(new Blob(["﻿" + out.value], { type: "text/plain;charset=utf-8" }), fileName + ".txt"));
    cp.addEventListener("click", async () => { try { await navigator.clipboard.writeText(out.value); cp.textContent = "Copied!"; } catch (e) { out.select(); document.execCommand && document.execCommand("copy"); cp.textContent = "Copied!"; } setTimeout(() => { cp.textContent = "Copy text"; }, 1500); });
    return s;
  }

  // =====================================================================
  // 5) SIGN PDF
  // =====================================================================
  function buildSign() {
    const s = section("signTool", "Sign PDF", "Draw your signature, tap on the page where it should go, then save.");
    const input = el("input", { type: "file", id: "signInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "signInfo", style: INFO });
    const pad = el("canvas", { id: "signPad", width: "700", height: "220", style: "width:100%;max-width:700px;height:auto;background:#fff;border-radius:10px;touch-action:none;display:block;margin:8px 0" });
    const clear = el("button", { id: "signClear", type: "button", text: "Clear signature" });
    const pageNav = el("div", { style: "display:none;margin:10px 0;align-items:center;gap:8px;flex-wrap:wrap" });
    const prev = el("button", { type: "button", text: "◀ Page" }), next = el("button", { type: "button", text: "Page ▶" });
    const pageLbl = el("span", { style: MUTED });
    pageNav.append(prev, pageLbl, next);
    const preview = el("canvas", { id: "signPreview", style: "width:100%;max-width:760px;height:auto;background:#fff;border-radius:6px;display:none;touch-action:manipulation;margin:6px 0" });
    const size = el("input", { type: "range", id: "signSize", min: "8", max: "60", value: "28", style: "width:100%" });
    const where = select("signWhere", [["this", "This page only"], ["all", "All pages"], ["first", "First page"], ["last", "Last page"]], "this");
    const btn = el("button", { id: "signBtn", type: "button", text: "Save signed PDF", style: "display:none" });
    const result = el("div", { id: "signResult", style: INFO });
    s.append(input, info, el("div", { style: MUTED, text: "1) Sign here with your finger or pen:" }), pad, clear, el("div", { style: MUTED + ";margin-top:10px", text: "2) Choose the PDF, then tap where the signature should go:" }), pageNav, preview, field("Signature size", size), field("Put the signature on", where), btn, result, backButton());
    const run = makeRunner(btn, info, "Save signed PDF");

    // signature pad
    const pg = pad.getContext("2d"); pg.lineWidth = 4; pg.lineCap = "round"; pg.lineJoin = "round"; pg.strokeStyle = "#111";
    let drawing = false, last = null, hasSig = false;
    const pos = (e) => { const r = pad.getBoundingClientRect(); return [(e.clientX - r.left) * pad.width / r.width, (e.clientY - r.top) * pad.height / r.height]; };
    pad.addEventListener("pointerdown", (e) => { drawing = true; last = pos(e); pad.setPointerCapture && pad.setPointerCapture(e.pointerId); pg.beginPath(); pg.arc(last[0], last[1], 2, 0, 7); pg.fillStyle = "#111"; pg.fill(); hasSig = true; e.preventDefault(); });
    pad.addEventListener("pointermove", (e) => { if (!drawing) return; const p = pos(e); pg.beginPath(); pg.moveTo(last[0], last[1]); pg.lineTo(p[0], p[1]); pg.stroke(); last = p; e.preventDefault(); });
    const end = () => { drawing = false; redraw(); };
    pad.addEventListener("pointerup", end); pad.addEventListener("pointercancel", end);
    clear.addEventListener("click", () => { pg.clearRect(0, 0, pad.width, pad.height); hasSig = false; redraw(); });
    const sigCanvas = () => {   // trimmed, transparent copy of the signature
      const d = pg.getImageData(0, 0, pad.width, pad.height).data; let x0 = 1e9, y0 = 1e9, x1 = -1, y1 = -1;
      for (let y = 0; y < pad.height; y++) for (let x = 0; x < pad.width; x++) { if (d[(y * pad.width + x) * 4 + 3] > 20) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; } }
      if (x1 < 0) return null; const m = 6; x0 = Math.max(0, x0 - m); y0 = Math.max(0, y0 - m); x1 = Math.min(pad.width - 1, x1 + m); y1 = Math.min(pad.height - 1, y1 + m);
      const c = document.createElement("canvas"); c.width = x1 - x0 + 1; c.height = y1 - y0 + 1; c.getContext("2d").drawImage(pad, x0, y0, c.width, c.height, 0, 0, c.width, c.height); return c;
    };
    // pad background is white in CSS only, the canvas itself stays transparent

    let pdf = null, file = null, curPage = 1, placed = {}, pageCanvas = null, pageVp = null;
    const redraw = () => {
      if (!pageCanvas) return;
      preview.width = pageCanvas.width; preview.height = pageCanvas.height;
      const g = preview.getContext("2d"); g.drawImage(pageCanvas, 0, 0);
      const pl = placed[curPage] || placed.__last;
      const sc = hasSig ? sigCanvas() : null;
      if (pl && sc) { const w = preview.width * Number(size.value) / 100, h = w * sc.height / sc.width; g.drawImage(sc, pl.fx * preview.width - w / 2, pl.fy * preview.height - h / 2, w, h); }
    };
    const showPage = async (n) => {
      curPage = n; pageLbl.textContent = `Page ${n} of ${pdf.numPages}`;
      const page = await pdf.getPage(n); pageVp = page.getViewport({ scale: 1 });
      pageCanvas = await renderCanvas(page, Math.min(1.6, 900 / pageVp.width)); redraw();
    };
    prev.addEventListener("click", () => { if (pdf && curPage > 1) showPage(curPage - 1); });
    next.addEventListener("click", () => { if (pdf && curPage < pdf.numPages) showPage(curPage + 1); });
    preview.addEventListener("click", (e) => {
      const r = preview.getBoundingClientRect(); const pl = { fx: (e.clientX - r.left) / r.width, fy: (e.clientY - r.top) / r.height };
      placed[curPage] = pl; placed.__last = pl; redraw();
    });
    size.addEventListener("input", redraw);

    input.addEventListener("change", async () => {
      file = input.files && input.files[0]; pdf = null; placed = {}; preview.style.display = "none"; pageNav.style.display = "none"; btn.style.display = "none"; result.textContent = "";
      if (!file) { info.textContent = ""; return; }
      const miss = needLibs(["pdfjsLib", "PDFLib"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      try {
        info.textContent = "Loading…"; pdf = await openPdfJs(file);
        info.textContent = `${file.name} · ${pdf.numPages} page(s). Tap on the page to place the signature.`;
        pageNav.style.display = "flex"; preview.style.display = "block"; btn.style.display = "inline-block"; await showPage(1);
      } catch (e) { info.textContent = "Failed: " + friendly(e); }
    });

    btn.addEventListener("click", async () => {
      if (!file || !pdf) return;
      if (!hasSig) { alert("Please draw your signature first."); return; }
      if (!placed.__last) { alert("Tap on the page to choose where the signature goes."); return; }
      if (!run.start("Saving…")) return;
      try {
        const sc = sigCanvas(); const doc = await PDFLib.PDFDocument.load(await readBytes(file));
        const img = await doc.embedPng(await canvasToPngBytes(sc));
        const pages = doc.getPages(); const total = pages.length;
        const targets = where.value === "all" ? pages.map((_, i) => i + 1) : where.value === "first" ? [1] : where.value === "last" ? [total] : [curPage];
        targets.forEach(n => {
          const p = pages[n - 1], { width: W, height: H } = p.getSize(); const pl = placed[n] || placed.__last;
          const w = W * Number(size.value) / 100, h = w * sc.height / sc.width;
          p.drawImage(img, { x: pl.fx * W - w / 2, y: H - pl.fy * H - h / 2, width: w, height: h });
        });
        const bytes = await doc.save();
        downloadBlob(pdfBlob(bytes), baseName(file.name) + "_signed.pdf");
        info.textContent = "Done."; result.textContent = `Signed ${targets.length} page(s) · ${fmtSize(bytes.length)}`;
      } catch (e) { info.textContent = "Failed: " + friendly(e); }
      finally { run.finish(); }
    });
    return s;
  }

  // =====================================================================
  // 6) SCAN TO SEARCHABLE PDF (OCR)
  // =====================================================================

  // ---------------------------------------------------------------------
  // PDF search viewer: type a word, then go through the matches one by one
  // ---------------------------------------------------------------------
  function buildViewer() {
    const box = el("div", { id: "searchViewer", style: "margin-top:18px;padding-top:14px;border-top:1px solid #3a4558" });
    box.append(el("h3", { text: "Search inside a PDF", style: "margin:0 0 8px" }));
    const fileIn = el("input", { type: "file", id: "viewerFile", accept: "application/pdf,.pdf" });
    const msg = el("div", { id: "viewerMsg", style: INFO });
    const row = el("div", { style: "display:none;gap:8px;flex-wrap:wrap;align-items:center;margin:10px 0" });
    const q = el("input", { type: "search", id: "viewerQuery", placeholder: "Search… (e.g. a date or name)", autocomplete: "off", style: "flex:1 1 220px;padding:12px;border-radius:8px;font-size:16px" });
    const prev = el("button", { type: "button", id: "viewerPrev", text: "◀ Previous" });
    const next = el("button", { type: "button", id: "viewerNext", text: "Next ▶" });
    const count = el("span", { id: "viewerCount", style: "font-size:14px;min-width:120px" });
    row.append(q, prev, next, count);
    const holder = el("div", { id: "viewerHolder", style: "display:none;max-height:70vh;overflow:auto;border:1px solid #3a4558;border-radius:8px;background:#fff" });
    const canvas = el("canvas", { id: "viewerCanvas", style: "display:block;width:100%;height:auto" });
    holder.append(canvas);
    box.append(fileIn, msg, row, holder);

    let doc = null, cache = {}, matches = [], idx = -1, shown = null, token = 0;

    async function pageData(n) {
      if (cache[n]) return cache[n];
      const page = await doc.getPage(n);
      const base = page.getViewport({ scale: 1 });
      const cssW = Math.max(300, holder.clientWidth || 700);
      const sc = (cssW / base.width) * Math.min(window.devicePixelRatio || 1, 2);
      const vp = page.getViewport({ scale: sc });
      const tc = await page.getTextContent();
      let str = ""; const parts = [];
      tc.items.forEach((it) => {
        if (typeof it.str !== "string") return;
        const tx = pdfjsLib.Util.transform(vp.transform, it.transform);
        parts.push({ start: str.length, len: it.str.length, x: tx[4], y: tx[5], h: Math.hypot(tx[2], tx[3]), w: (it.width || 0) * sc });
        str += it.str + " ";
      });
      cache[n] = { page, vp, str, lower: str.toLowerCase(), parts };
      return cache[n];
    }

    async function runSearch() {
      const my = ++token;
      matches = []; idx = -1;
      const term = q.value.trim().toLowerCase();
      if (!doc || !term) { count.textContent = ""; draw(); return; }
      count.textContent = "Searching…";
      for (let n = 1; n <= doc.numPages; n++) {
        const d = await pageData(n);
        if (my !== token) return;
        const re = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s+"), "g");
        let hit;
        while ((hit = re.exec(d.lower)) !== null) {
          if (!hit[0].length) { re.lastIndex++; continue; }
          const at = hit.index, end = hit.index + hit[0].length; const rects = [];
          d.parts.forEach((p) => {
            if (!p.len) return;
            const a = Math.max(at, p.start), b = Math.min(end, p.start + p.len);
            if (b <= a) return;
            const x = p.x + p.w * ((a - p.start) / p.len), w = p.w * ((b - a) / p.len);
            rects.push({ x, y: p.y - p.h * 0.95, w: Math.max(w, 4), h: p.h * 1.2 });
          });
          if (rects.length) matches.push({ page: n, rects });
        }
      }
      if (my !== token) return;
      if (!matches.length) { count.textContent = "No match"; await draw(); return; }
      idx = 0; await show();
    }

    async function draw() {
      if (!doc) return;
      const n = idx >= 0 ? matches[idx].page : (shown || 1);
      const d = await pageData(n);
      canvas.width = Math.ceil(d.vp.width); canvas.height = Math.ceil(d.vp.height);
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
      await d.page.render({ canvasContext: ctx, viewport: d.vp }).promise;
      shown = n;
      ctx.globalCompositeOperation = "multiply";
      matches.forEach((m, i) => {
        if (m.page !== n) return;
        ctx.fillStyle = i === idx ? "rgba(255,120,0,0.55)" : "rgba(255,230,0,0.5)";
        m.rects.forEach((r) => ctx.fillRect(r.x - 2, r.y, r.w + 4, r.h));
      });
      ctx.globalCompositeOperation = "source-over";
      if (idx >= 0) {
        ctx.strokeStyle = "#d94a00"; ctx.lineWidth = Math.max(2, canvas.width / 400);
        matches[idx].rects.forEach((r) => ctx.strokeRect(r.x - 2, r.y, r.w + 4, r.h));
        const r0 = matches[idx].rects[0]; const k = canvas.clientWidth / canvas.width;
        holder.scrollTop = Math.max(0, r0.y * k - holder.clientHeight / 3);
      }
    }

    async function show() {
      count.textContent = `${idx + 1} of ${matches.length}  (page ${matches[idx].page})`;
      await draw();
    }

    async function go(delta) {
      if (!matches.length) return;
      idx = (idx + delta + matches.length) % matches.length; await show();
    }

    let timer = null;
    q.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(runSearch, 400); });
    q.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); clearTimeout(timer); if (matches.length && !e.shiftKey) go(1); else runSearch(); } });
    next.addEventListener("click", () => go(1));
    prev.addEventListener("click", () => go(-1));

    async function loadDoc(pdfDoc, label) {
      if (doc) { try { doc.destroy(); } catch (e) { /* ignore */ } }
      doc = pdfDoc; cache = {}; matches = []; idx = -1; shown = 1; token++;
      row.style.display = "flex"; holder.style.display = "block";
      msg.textContent = (label || "PDF") + " · " + doc.numPages + " page(s). Type a word above.";
      count.textContent = "";
      await draw();
      if (q.value.trim()) runSearch();
    }

    fileIn.addEventListener("change", async () => {
      const f = fileIn.files && fileIn.files[0]; if (!f) return;
      if (!window.pdfjsLib) { alert("Library not loaded: pdfjsLib. Check internet and refresh."); return; }
      try { msg.textContent = "Opening…"; await loadDoc(await openPdfJs(f), f.name); }
      catch (e) { msg.textContent = "Failed: " + friendly(e); }
    });

    return {
      el: box,
      async loadBytes(bytes, label) {
        const d = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;
        await loadDoc(d, label);
      }
    };
  }

  function buildSearchable() {
    const s = section("searchableTool", "Scan to Searchable PDF", "Reads the text of a scanned PDF with OCR and makes a PDF in which text can be selected, searched and copied.");
    s.appendChild(tipCard(["Use a <b>clear, straight scan</b>: page <b>flat</b>, camera <b>straight above</b> it", "Use <b>bright, even light</b> with <b>no shadows</b>", "Choose the right <b>language</b> (Hindi + English for Hindi pages)"], "Blurry or tilted pages may miss some words, so a search might not find every match."));
    const input = el("input", { type: "file", id: "searchableInput", accept: "application/pdf,.pdf" });
    const info = el("div", { id: "searchableInfo", style: INFO });
    const lang = select("searchableLang", [["eng", "English"], ["hin+eng", "Hindi + English"], ["hin", "Hindi"]], "eng");
    const q = select("searchableQuality", [["2", "Standard (recommended)"], ["2.6", "High (slower)"], ["1.6", "Fast (lower accuracy)"]], "2");
    const btn = el("button", { id: "searchableBtn", type: "button", text: "Make searchable PDF" });
    const result = el("div", { id: "searchableResult", style: INFO });
    const viewer = buildViewer();
    s.append(input, info, field("Language of the text", lang), field("Reading quality", q), btn, result, viewer.el, backButton());
    const run = makeRunner(btn, info, "Make searchable PDF");
    input.addEventListener("change", () => { const f = input.files && input.files[0]; info.textContent = f ? `Selected: ${f.name} (${fmtSize(f.size)})` : ""; result.textContent = ""; });

    btn.addEventListener("click", async () => {
      const file = input.files && input.files[0];
      if (!file) { alert("Please select a PDF file first!"); return; }
      const miss = needLibs(["pdfjsLib", "PDFLib", "Tesseract"]); if (miss.length) { alert("Library not loaded: " + miss.join(", ") + ". Check internet and refresh."); return; }
      if (!run.start("Reading…")) return;
      let worker = null;
      try {
        const pdf = await openPdfJs(file);
        info.textContent = "Loading OCR…";
        let cur = 1;
        worker = await makeOcrWorker(lang.value, (p) => { info.textContent = `Page ${cur} of ${pdf.numPages} · reading ${p}%`; }, run);
        const out = await PDFLib.PDFDocument.create();
        for (let n = 1; n <= pdf.numPages; n++) {
          run.check(); cur = n; info.textContent = `Page ${n} of ${pdf.numPages}…`; await tick();
          const page = await pdf.getPage(n);
          const c = await renderCanvas(page, Number(q.value));
          const r = await worker.recognize(c, {}, { pdf: true });
          run.check();
          if (!r.data || !r.data.pdf) throw new Error("OCR did not return a PDF page.");
          const one = await PDFLib.PDFDocument.load(new Uint8Array(r.data.pdf));
          const [cp] = await out.copyPages(one, [0]);
          // keep the original page size so the PDF looks the same
          const base = page.getViewport({ scale: 1 }); const { width, height } = cp.getSize();
          if (Math.abs(width - base.width) > 1 || Math.abs(height - base.height) > 1) cp.scale(base.width / width, base.height / height);
          out.addPage(cp);
          c.width = 1; c.height = 1;
        }
        run.check();
        const bytes = await out.save();
        downloadBlob(pdfBlob(bytes), baseName(file.name) + "_searchable.pdf");
        info.textContent = "Done."; result.textContent = `${pdf.numPages} page(s) · ${fmtSize(bytes.length)}`;
        try { await viewer.loadBytes(bytes, baseName(file.name) + "_searchable.pdf"); } catch (e) { /* viewer is optional */ }
      } catch (e) { info.textContent = e.code === "TASK_CANCELLED" || run.cancelled ? "Cancelled." : "Failed: " + friendly(e); }
      finally { if (worker) { try { await worker.terminate(); } catch (e) { /* ignore */ } } run.finish(); }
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
    register("Organize Pages", "Rotate, delete and reorder pages", buildOrganize);
    register("Protect / Unlock PDF", "Add or remove a PDF password", buildProtect);
    register("Watermark & Page Numbers", "Stamp text and number the pages", buildMark);
    register("PDF to Text", "Extract text (with OCR for scans)", buildToText);
    register("Sign PDF", "Draw a signature and place it", buildSign);
    register("Scan to Searchable PDF", "OCR: make scanned PDFs searchable", buildSearchable);
    // search box on the home page
    const gridEl = document.querySelector(".tools-container");
    if (gridEl && !$("toolSearch")) {
      const box = el("input", { type: "search", id: "toolSearch", placeholder: "Search tools… (e.g. pdf, word, sign, ocr)", autocomplete: "off", style: "width:100%;margin:0 0 14px;padding:12px 14px;border-radius:10px;font-size:16px" });
      gridEl.parentNode.insertBefore(box, gridEl);
      box.addEventListener("input", () => {
        const q = box.value.trim().toLowerCase();
        gridEl.querySelectorAll(".tool-card").forEach(c => { c.style.display = !q || c.textContent.toLowerCase().includes(q) ? "" : "none"; });
      });
    }
    const tag = document.querySelector("#homePage .step-tag");
    if (tag) tag.textContent = document.querySelectorAll(".tools-container .tool-card").length + " TOOLS";

    const origOpen = window.openTool, origHome = window.goHome;
    const hideMine = () => Object.values(TOOLS).forEach(s => { s.style.display = "none"; });
    window.openTool = function (name) {
      hideMine();
      if (TOOLS[name]) {
        $("homePage").style.display = "none";
        document.querySelectorAll(".image-tool").forEach(s => { if (!Object.values(TOOLS).includes(s)) s.style.display = "none"; });
        TOOLS[name].style.display = "block";
        window.scrollTo(0, 0);
        return;
      }
      return origOpen.apply(this, arguments);
    };
    window.goHome = function () { hideMine(); return origHome.apply(this, arguments); };
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
