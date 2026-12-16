/* My PDF Tools — New PDF-to-Excel Engine
 * Independent implementation. No legacy application code is used.
 * Detection is geometry-driven and has no fixed row/column count.
 */
(() => {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const state = { cancelReject: null, file: null, workbook: null, rows: [], pages: 0, busy: false, cancelRequested: false, activeWorker: null, pdfLoadingTask: null, usedOcr: false, suspect: 0, cellsTotal: 0, warnAck: false };
  const els = {
    input: $("engine_pdfInput"), drop: $("engine_dropZone"), fileInfo: $("engine_fileInfo"),
    start: $("engine_startBtn"), download: $("engine_downloadBtn"), lang: $("engine_ocrLanguage"),
    scale: $("engine_renderScale"), status: $("engine_statusText"), tag: $("engine_statusTag"),
    bar: $("engine_progressBar"), progress: $("engine_progressLabel"), page: $("engine_pageLabel"),
    log: $("engine_logBox"), preview: $("engine_previewTable"), previewLabel: $("engine_previewLabel")
  };


  // Friendly "how to get the best result" card above the upload box.
  if (els.drop && !document.getElementById("engine_tipsCard")) {
    const tips = document.createElement("div");
    tips.id = "engine_tipsCard";
    tips.style.cssText = "margin:0 0 14px;padding:14px 16px;border-radius:14px;background:linear-gradient(135deg,rgba(20,184,166,.14),rgba(59,130,246,.10));border:1px solid rgba(20,184,166,.35);line-height:1.5;font-size:14px;";
    tips.innerHTML =
      '<div style="font-weight:800;font-size:15px;margin-bottom:6px;">💡 For best results</div>' +
      '<div style="margin-bottom:8px;">✅ <b>Use the original PDF</b> (one where you can select the text) — you get a 100% accurate Excel file.</div>' +
      '<div style="margin-bottom:4px;">📷 <b>If it is a photo or a scan:</b></div>' +
      '<ul style="margin:0 0 8px 18px;padding:0;">' +
        '<li>Keep the page <b>flat</b> and hold the camera <b>straight above</b> it</li>' +
        '<li>Use <b>bright, even light</b> with <b>no shadows</b></li>' +
        '<li>Fit the <b>whole table</b> in the frame, with the lines looking <b>straight</b></li>' +
      '</ul>' +
      '<div style="opacity:.85;">⚠️ Tilted or curved photos may give a few wrong characters — please check the Excel file once.</div>';
    els.drop.parentNode.insertBefore(tips, els.drop);
  }

  // Engine-level cancellation, separate from the legacy app task controls.
  const cancelButton = document.createElement("button");
  cancelButton.type = "button";
  cancelButton.textContent = "Cancel Processing";
  cancelButton.disabled = true;
  cancelButton.style.cssText = "display:none;margin:8px 0 8px 10px;padding:10px 16px;border:0;border-radius:8px;background:#dc2626;color:#fff;font-weight:700;font-size:14px;";
  els.start.insertAdjacentElement("afterend", cancelButton);

  function checkCancelled() {
    if (state.cancelRequested) {
      const error = new Error("TASK_CANCELLED");
      error.code = "TASK_CANCELLED";
      throw error;
    }
  }

  cancelButton.addEventListener("click", () => {
    if (!state.busy || state.cancelRequested) return;
    state.cancelRequested = true;
    if (state.cancelReject) state.cancelReject(); // stop waiting right away, even if OCR/render never answers
    cancelButton.disabled = true;
    cancelButton.textContent = "Cancelling…";
    status("Cancellation requested. Stopping OCR safely…", "CANCELLING");
    log("Cancellation requested by user.");
    if (state.activeWorker) {
      try { Promise.resolve(state.activeWorker.terminate()).catch(() => {}); } catch (e) { /* cleanup continues in finally */ }
      state.activeWorker = null;
    }
    if (state.pdfLoadingTask) {
      try { Promise.resolve(state.pdfLoadingTask.destroy()).catch(() => {}); } catch (e) { /* cleanup continues in finally */ }
    }
  });

  if (window.pdfjsLib) {
    pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
  }

  function log(message) {
    const stamp = new Date().toLocaleTimeString();
    els.log.textContent += `\n[${stamp}] ${message}`;
    els.log.scrollTop = els.log.scrollHeight;
  }
  function status(message, tag = "WORKING") {
    els.status.textContent = message;
    els.tag.textContent = tag;
  }
  function progress(value, page, total) {
    const p = Math.max(0, Math.min(100, value));
    els.bar.style.width = `${p}%`;
    els.progress.textContent = `${Math.round(p)}%`;
    els.page.textContent = `${page} / ${total} pages`;
  }
  function setStats({pages=0, rows=0, cols=0, cells=0, words=0, review=0}={}) {
    $("engine_statPages").textContent = pages;
    $("engine_statRows").textContent = rows;
    $("engine_statCols").textContent = cols;
    $("engine_statCells").textContent = cells;
    $("engine_statWords").textContent = words;
    $("engine_statReview").textContent = review;
  }
  function resetResults() {
    state.workbook = null; state.rows = [];
    els.download.disabled = true;
    els.preview.innerHTML = '<tbody><tr><td class="empty-cell">The first detected rows will appear here.</td></tr></tbody>';
    els.previewLabel.textContent = "No data yet";
    setStats();
    progress(0, 0, 0);
    els.log.textContent = "New PDF-to-Excel engine ready.";
  }
  function acceptFile(file) {
    if (!file) return;
    if (file.type !== "application/pdf" && !file.name.toLowerCase().endsWith(".pdf")) {
      alert("Please select a PDF file."); return;
    }
    state.file = file;
    els.fileInfo.textContent = `${file.name} · ${(file.size / 1024 / 1024).toFixed(2)} MB`;
    els.start.disabled = false;
    resetResults();
    log(`Selected: ${file.name}`);
  }

  els.input.addEventListener("change", e => acceptFile(e.target.files[0]));
  ["dragenter","dragover"].forEach(type => els.drop.addEventListener(type, e => {
    e.preventDefault(); els.drop.classList.add("dragging");
  }));
  ["dragleave","drop"].forEach(type => els.drop.addEventListener(type, e => {
    e.preventDefault(); els.drop.classList.remove("dragging");
  }));
  els.drop.addEventListener("drop", e => acceptFile(e.dataTransfer.files[0]));

  function median(values) {
    if (!values.length) return 0;
    const a = [...values].sort((x,y)=>x-y), m = Math.floor(a.length/2);
    return a.length % 2 ? a[m] : (a[m-1]+a[m])/2;
  }
  function clusterPositions(values, tolerance) {
    const sorted = [...values].sort((a,b)=>a-b), groups = [];
    for (const v of sorted) {
      const last = groups[groups.length-1];
      if (!last || Math.abs(v - last.mean) > tolerance) groups.push({values:[v],mean:v});
      else { last.values.push(v); last.mean = last.values.reduce((s,n)=>s+n,0)/last.values.length; }
    }
    return groups.map(g=>g.mean);
  }

  // Detect vertical and horizontal ruling lines from pixel darkness projections.
  // The number of boundaries is data-driven; there is no fixed column/row count.
  function detectRasterGrid(ctx, width, height) {
    const {data} = ctx.getImageData(0,0,width,height);
    const colScore = new Float32Array(width), rowScore = new Float32Array(height);
    for (let y=0; y<height; y++) {
      for (let x=0; x<width; x++) {
        const i=(y*width+x)*4;
        const lum=(data[i]*.299 + data[i+1]*.587 + data[i+2]*.114);
        if (lum < 190) { colScore[x]++; rowScore[y]++; }
      }
    }
    // Printed table rules are often light grey rather than black. A lower
    // contrast cutoff plus a long-span requirement suppresses text rows.
    const vThreshold = Math.max(Math.floor(height*.68), 24);
    const hThreshold = Math.max(Math.floor(width*.78), 24);
    const vertical = [], horizontal = [];
    for(let x=0;x<width;x++) if(colScore[x]>=vThreshold) vertical.push(x);
    for(let y=0;y<height;y++) if(rowScore[y]>=hThreshold) horizontal.push(y);
    const xLines=clusterPositions(vertical, Math.max(2,Math.round(width*.003)));
    const yLines=clusterPositions(horizontal, Math.max(2,Math.round(height*.003)));
    return {xLines,yLines};
  }

  // Remove long table rules from scanned pages so they are not read as
  // "|", "E", "K" etc. Only long continuous dark runs are erased; letters
  // and digits are far too short to qualify.
  function removeRulingLinesFromPixels(data, width, height) {
    const dark = (i) => (data[i]*.299 + data[i+1]*.587 + data[i+2]*.114) < 200;
    const mark = new Uint8Array(width*height);
    const minH = Math.max(40, Math.round(width*0.15));
    for (let y=0; y<height; y++) {
      let start=-1;
      for (let x=0; x<=width; x++) {
        const d = x<width && dark((y*width+x)*4);
        if (d && start<0) start=x;
        if (!d && start>=0) { if (x-start>=minH) for (let k=start;k<x;k++) mark[y*width+k]=1; start=-1; }
      }
    }
    const minV = Math.max(40, Math.round(height*0.08));
    for (let x=0; x<width; x++) {
      let start=-1;
      for (let y=0; y<=height; y++) {
        const d = y<height && dark((y*width+x)*4);
        if (d && start<0) start=y;
        if (!d && start>=0) { if (y-start>=minV) for (let k=start;k<y;k++) mark[k*width+x]=1; start=-1; }
      }
    }
    let erased=0;
    for (let y=0;y<height;y++) for (let x=0;x<width;x++) {
      let hit=false;
      for (let dy=-1; dy<=1 && !hit; dy++) for (let dx=-1; dx<=1; dx++) {
        const yy=y+dy, xx=x+dx;
        if (yy>=0&&yy<height&&xx>=0&&xx<width&&mark[yy*width+xx]) { hit=true; break; }
      }
      if (hit) { const i=(y*width+x)*4; data[i]=data[i+1]=data[i+2]=255; erased++; }
    }
    return erased;
  }
  // Devanagari digits (०-९) become ASCII digits so numeric logic works for Hindi PDFs.
  function normDigits(text) {
    if (!/^[०-९.,\-+()%]+$/.test(text)) return text;
    return text.replace(/[०-९]/g, ch => String(ch.charCodeAt(0) - 0x0966));
  }

  // ---- Scan preparation: even out shadows and straighten tilted pages ----
  function grayFromRGBA(data, w, h) {
    const g = new Uint8Array(w * h);
    for (let i = 0, j = 0; i < g.length; i++, j += 4) g[i] = (data[j] * 77 + data[j+1] * 150 + data[j+2] * 29) >> 8;
    return g;
  }

  // Returns a flattened copy when the page has uneven lighting / grey background, else null.
  function flattenIllumination(gray, w, h) {
    const bs = Math.max(16, Math.round(Math.min(w, h) / 24));
    const bw = Math.ceil(w / bs), bh = Math.ceil(h / bs), bg = [];
    for (let by = 0; by < bh; by++) for (let bx = 0; bx < bw; bx++) {
      const hist = new Uint32Array(256); let n = 0;
      for (let y = by * bs; y < Math.min(h, (by + 1) * bs); y += 2)
        for (let x = bx * bs; x < Math.min(w, (bx + 1) * bs); x += 2) { hist[gray[y * w + x]]++; n++; }
      let acc = 0, v = 255; const target = n * 0.9;
      for (let k = 0; k < 256; k++) { acc += hist[k]; if (acc >= target) { v = k; break; } }
      bg.push(v);
    }
    const sorted = [...bg].sort((a, b) => a - b);
    const lo = sorted[Math.floor(sorted.length * 0.1)], hi = sorted[Math.floor(sorted.length * 0.9)];
    if (hi - lo < 22 && lo > 225) return null;      // already flat and white
    // Local mean via integral image, then divide.
    const r = Math.max(12, Math.round(w / 50)), W = w + 1;
    const integ = new Float64Array(W * (h + 1));
    for (let y = 0; y < h; y++) {
      let row = 0;
      for (let x = 0; x < w; x++) { row += gray[y * w + x]; integ[(y + 1) * W + x + 1] = integ[y * W + x + 1] + row; }
    }
    const out = new Uint8Array(w * h);
    for (let y = 0; y < h; y++) {
      const y0 = Math.max(0, y - r), y1 = Math.min(h, y + r + 1);
      for (let x = 0; x < w; x++) {
        const x0 = Math.max(0, x - r), x1 = Math.min(w, x + r + 1);
        const sum = integ[y1 * W + x1] - integ[y0 * W + x1] - integ[y1 * W + x0] + integ[y0 * W + x0];
        const mean = sum / ((x1 - x0) * (y1 - y0));
        const v = gray[y * w + x] * 255 / Math.max(1, mean * 1.03);
        out[y * w + x] = v > 255 ? 255 : v;
      }
    }
    return out;
  }

  // Skew angle in degrees (text rows descend by +angle when angle>0 in image coords).
  function estimateSkewDeg(gray, w, h) {
    const step = Math.max(1, Math.round(w / 900));
    const hist = new Uint32Array(256);
    for (let i = 0; i < gray.length; i += 7) hist[gray[i]]++;
    let acc = 0, bgv = 255; const tot = Math.ceil(gray.length / 7);
    for (let k = 0; k < 256; k++) { acc += hist[k]; if (acc >= tot * 0.9) { bgv = k; break; } }
    const thr = bgv * 0.6, xs = [], ys = [];
    for (let y = 0; y < h; y += step) for (let x = 0; x < w; x += step)
      if (gray[y * w + x] < thr) { xs.push(x / step); ys.push(y / step); }
    if (xs.length < 300) return 0;
    const hh = Math.ceil(h / step), ww = Math.ceil(w / step);
    const score = deg => {
      const t = Math.tan(deg * Math.PI / 180), off = Math.ceil(ww * Math.abs(t)) + 2;
      const bins = new Int32Array(hh + 2 * off + 2);
      for (let i = 0; i < xs.length; i++) bins[Math.round(ys[i] + xs[i] * t) + off]++;
      let sc = 0; for (let i = 0; i < bins.length; i++) sc += bins[i] * bins[i];
      return sc;
    };
    let best = 0, bestSc = -1;
    for (let d = -6; d <= 6.001; d += 0.5) { const sc = score(d); if (sc > bestSc) { bestSc = sc; best = d; } }
    const coarse = best;
    for (let d = coarse - 0.5; d <= coarse + 0.501; d += 0.1) { const sc = score(d); if (sc > bestSc) { bestSc = sc; best = d; } }
    const base = score(0);
    if (bestSc < base * 1.04) return 0;             // no clear improvement: leave as is
    return -best;                                    // rotate by this to straighten
  }

  // Improves a scanned page in place: flatten shadows, then straighten.
  function prepareScanCanvas(canvas, ctx) {
    try {
      const w = canvas.width, h = canvas.height;
      let img = ctx.getImageData(0, 0, w, h);
      let gray = grayFromRGBA(img.data, w, h);
      const flat = flattenIllumination(gray, w, h);
      if (flat) {
        for (let i = 0, j = 0; i < flat.length; i++, j += 4) { img.data[j] = img.data[j+1] = img.data[j+2] = flat[i]; img.data[j+3] = 255; }
        ctx.putImageData(img, 0, 0);
        gray = flat;
      }
      const deg = estimateSkewDeg(gray, w, h);
      if (Math.abs(deg) >= 0.25) {
        const tmp = document.createElement("canvas"); tmp.width = w; tmp.height = h;
        tmp.getContext("2d").drawImage(canvas, 0, 0);
        ctx.save();
        ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, w, h);
        ctx.translate(w / 2, h / 2); ctx.rotate(-deg * Math.PI / 180); ctx.translate(-w / 2, -h / 2);
        ctx.drawImage(tmp, 0, 0);
        ctx.restore();
        tmp.width = 1; tmp.height = 1;
      }
      return {deskew: deg, flattened: !!flat};
    } catch (e) { return {deskew: 0, flattened: false}; }
  }

  // A wrapped cell (text on 2-3 lines) becomes several rows. Join the extra lines
  // back into the row above when they only continue its text columns.
  function mergeWrappedRows(rows, indices) {
    if (rows.length < 4) return {rows, indices};
    const cols = Math.max(...rows.map(r => r.length));
    const str = v => String(v == null ? "" : v).trim();
    const fill = new Array(cols).fill(0), num = new Array(cols).fill(0);
    for (let ri = 1; ri < rows.length; ri++) rows[ri].forEach((v, c) => {
      const t = str(v); if (!t) return; fill[c]++;
      if (/^[-+(]?[\d.,]+\)?$/.test(t)) num[c]++;
    });
    const n = rows.length - 1;
    const keyCol = fill.findIndex(f => f / n >= 0.3);
    if (keyCol < 0) return {rows, indices};
    const isNumCol = c => fill[c] > 0 && num[c] / fill[c] >= 0.6;
    const outRows = [], outIdx = [];
    rows.forEach((r, ri) => {
      const prev = outRows[outRows.length - 1];
      let cont = ri >= 1 && !!prev && str(r[keyCol]) === "" && !/\btotal\b/i.test(r.join(" "));
      if (cont) {
        let any = false;
        for (let c = 0; c < cols && cont; c++) {
          const t = str(r[c]); if (!t) continue; any = true;
          if (isNumCol(c)) cont = false;
          else if (str(prev[c]) === "" || /^[-+(]?[\d.,]+\)?$/.test(str(prev[c]))) cont = false;
        }
        if (!any) cont = false;
      }
      if (cont) {
        for (let c = 0; c < cols; c++) { const t = str(r[c]); if (t) prev[c] = str(prev[c]) + " " + t; }
      } else { outRows.push([...r]); outIdx.push(indices ? indices[ri] : ri); }
    });
    return {rows: outRows, indices: outIdx};
  }

  function createLineFreeCanvas(source) {
    const c=document.createElement("canvas");
    c.width=source.width; c.height=source.height;
    const cx=c.getContext("2d",{willReadFrequently:true});
    cx.drawImage(source,0,0);
    const img=cx.getImageData(0,0,c.width,c.height);
    removeRulingLinesFromPixels(img.data,c.width,c.height);
    cx.putImageData(img,0,0);
    return c;
  }

  function groupWordsIntoLines(words) {
    const sorted=[...words].sort((a,b)=>a.cy-b.cy || a.x-b.x), lines=[];
    for(const w of sorted) {
      let line=lines.find(l=>Math.abs(l.cy-w.cy)<=Math.max(5,Math.min(l.h,w.h)*.55));
      if(!line) { line={words:[],cy:w.cy,h:w.h}; lines.push(line); }
      line.words.push(w);
      line.cy=line.words.reduce((s,v)=>s+v.cy,0)/line.words.length;
      line.h=Math.max(line.h,w.h);
    }
    lines.sort((a,b)=>a.cy-b.cy);
    lines.forEach(l=>l.words.sort((a,b)=>a.x-b.x));
    return lines;
  }

  function inferBoundariesFromHeader(words, pageWidth) {
    // Find the most likely header line and derive a variable number of columns
    // from semantic header anchors. Supporting words (No, Description, INR, %)
    // remain attached to the preceding anchor.
    const lines = groupWordsIntoLines(words);
    const anchor = /^(sr\.?|s\.?no\.?|invoice|date|customer|client|party|product|item|qty|quantity|unit|rate|price|taxable|gst|igst|cgst|sgst|total|amount|hsn|code|account|name|address|phone|email|debit|credit|balance|particulars)$/i;
    const support = /^(no\.?|number|name|desc\.?|details|inr|rs\.?|%|\(|\)|\(inr\)|₹)$/i;

    let best = null;
    for (const line of lines) {
      const tokens = line.words.map(w => ({...w, token:w.text.replace(/[,:;]/g,"").trim()}));
      const anchors = tokens.filter(w => anchor.test(w.token));
      if (anchors.length < 3) continue;
      const score = anchors.length * 10 + (tokens.length >= anchors.length ? 2 : 0);
      if (!best || score > best.score) best = {line, tokens, anchors, score};
    }
    if (!best) return null;

    const groups = [];
    for (const w of best.tokens) {
      // "Name" right after Customer/Client/Item... is part of that header.
      const prevWord = groups.length ? groups[groups.length-1].words.slice(-1)[0].token : "";
      const isNamePart = /^name$/i.test(w.token) && /^(customer|client|party|item|product|account|full|first|last)$/i.test(prevWord);
      const isAnchor = anchor.test(w.token) && !isNamePart;
      if (isAnchor || !groups.length) {
        groups.push({words:[w], left:w.x, right:w.x2});
      } else {
        const g = groups[groups.length-1];
        // Header subwords belong to the previous field. For other words,
        // attach only when physically close; otherwise start another field.
        const gap = w.x - g.right;
        if (support.test(w.token) || gap <= Math.max(10, lineHeight(best.line)*1.15)) {
          g.words.push(w); g.right = Math.max(g.right,w.x2);
        } else {
          groups.push({words:[w],left:w.x,right:w.x2});
        }
      }
    }
    const centers = groups.map(g => (g.left+g.right)/2).sort((a,b)=>a-b);
    if (centers.length < 3) return null;
    const bounds = [0];
    for (let i=1;i<centers.length;i++) bounds.push((centers[i-1]+centers[i])/2);
    bounds.push(pageWidth);
    return {bounds, columns:centers.length, headerY:best.line.cy};
  }

  function lineHeight(line) {
    return Math.max(1, line.h || median(line.words.map(w=>w.h)) || 10);
  }

  function inferBoundariesFromWords(words, pageWidth) {
    // Borderless fallback: build an X occupancy profile from OCR word centers.
    // Smooth nearby positions, then use recurring empty gutters between text bands.
    const bins = new Float32Array(Math.max(1, Math.ceil(pageWidth)));
    for (const w of words) {
      const left = Math.max(0, Math.floor(w.x));
      const right = Math.min(bins.length-1, Math.ceil(w.x2));
      for (let x=left;x<=right;x++) bins[x] += 1;
    }
    const window = Math.max(3, Math.round(pageWidth*0.004));
    const smooth = new Float32Array(bins.length);
    let rolling = 0;
    for (let x=0;x<bins.length;x++) {
      rolling += bins[x];
      if (x>=window) rolling -= bins[x-window];
      smooth[x] = rolling;
    }
    const max = Math.max(...smooth);
    const valleys = [];
    const minGap = Math.max(18, pageWidth*0.018);
    let last = -minGap;
    for (let x=window;x<bins.length-window;x++) {
      if (smooth[x] <= max*0.025 && x-last>=minGap) {
        valleys.push(x); last=x;
      }
    }
    const candidates = clusterPositions(valleys, Math.max(4,pageWidth*0.006));
    return [0,...candidates.filter(x=>x>pageWidth*.02 && x<pageWidth*.98),pageWidth];
  }

  // Native-text tables: find columns from the gaps between text *segments*
  // (words joined across normal spaces). Only table lines are used, so a title
  // or footer cannot hide the column gaps. Works with or without ruling lines.
  function detectTableBySegments(words, pageWidth, minCols = 3) {
    const lines = groupWordsIntoLines(words);
    if (lines.length < 3) return null;
    const info = lines.map(line => {
      const gapLimit = Math.max(6, lineHeight(line) * 0.9);
      const segs = [];
      for (const w of line.words) {
        const last = segs[segs.length - 1];
        if (last && w.x - last.x2 <= gapLimit) { last.x2 = Math.max(last.x2, w.x2); last.words.push(w); }
        else segs.push({ x: w.x, x2: w.x2, words: [w] });
      }
      return { line, segs };
    });
    const counts = new Map();
    info.forEach(i => { if (i.segs.length >= minCols) counts.set(i.segs.length, (counts.get(i.segs.length) || 0) + 1); });
    if (!counts.size) return null;
    const mode = [...counts.entries()].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
    const minSeg = Math.max(minCols, Math.ceil(mode * 0.6));
    const good = [];
    info.forEach((i, idx) => { if (i.segs.length >= minSeg) good.push(idx); });
    if (good.length < (minCols === 2 ? 4 : 3)) return null;
    const first = good[0];
    let last = good[good.length - 1];
    if (minCols === 2) {
      // A two-column table must fill most lines of its region and line up on the left edge of column 2.
      if (good.length / (last - first + 1) < 0.6) return null;
      const starts = good.map(ix => info[ix].segs[1].x).sort((a, b) => a - b);
      const med = starts[Math.floor(starts.length / 2)];
      const tol = Math.max(10, median(good.map(ix => lineHeight(info[ix].line))) * 2);
      if (starts.filter(v => Math.abs(v - med) <= tol).length / starts.length < 0.7) return null;
    }
    // Keep short rows right after the table (e.g. a "Total" row with 2 cells).
    while (last + 1 < info.length && info[last + 1].segs.length >= 2) last++;
    // Wrapped text under the last row (single-segment lines tight below it) belongs to that row.
    {
      let extra = 0;
      while (extra < 3 && last + 1 < info.length) {
        const prevL = info[last].line, nextL = info[last + 1];
        const lh = Math.max(lineHeight(prevL), lineHeight(nextL.line));
        if (nextL.line.cy - prevL.cy > lh * 1.3) break;
        last++; extra++;
      }
    }
    const region = info.slice(first, last + 1);
    const occ = new Int32Array(Math.max(1, Math.ceil(pageWidth)) + 1);
    let minX = Infinity, maxX = -Infinity;
    for (const i of region) {
      if (i.segs.length < minSeg) continue;
      for (const sg of i.segs) {
        const a = Math.max(0, Math.floor(sg.x)), b = Math.min(occ.length - 1, Math.ceil(sg.x2));
        for (let x = a; x <= b; x++) occ[x]++;
        minX = Math.min(minX, a); maxX = Math.max(maxX, b);
      }
    }
    const bounds = [0];
    let runStart = -1;
    for (let x = minX; x <= maxX + 1; x++) {
      const empty = x <= maxX && occ[x] === 0;
      if (empty && runStart < 0) runStart = x;
      if (!empty && runStart >= 0) {
        if (x - runStart >= 4) bounds.push((runStart + x - 1) / 2);
        runStart = -1;
      }
    }
    bounds.push(pageWidth);
    // A column that only holds the header word (header not aligned with right-aligned
    // numbers) is merged into its neighbour so the header stays above its data.
    for (let guard = 0; guard < 6 && bounds.length > 3; guard++) {
      const nc = bounds.length - 1, filled = Array.from({length: nc}, () => []);
      region.forEach((i, ri) => i.line.words.forEach(w => {
        let c = 0; while (c < nc - 1 && w.cx >= bounds[c + 1]) c++;
        if (!filled[c].includes(ri)) filled[c].push(ri);
      }));
      let merged = false;
      for (let c = 0; c < nc && !merged; c++) {
        const only = filled[c].length === 1 && filled[c][0] === 0;
        if (!only) continue;
        for (const nb of [c + 1, c - 1]) {
          if (nb < 0 || nb >= nc) continue;
          if (filled[nb].length >= 3 && !filled[nb].includes(0)) {
            bounds.splice(Math.max(c, nb), 1); merged = true; break;
          }
        }
      }
      if (!merged) break;
    }
    if (bounds.length < 3) return null; // need at least 2 columns
    const tableLines = region.map(i => i.line);
    const centers = tableLines.map(l => l.cy);
    const gaps = centers.slice(1).map((v, k) => v - centers[k]).filter(g => g > 0);
    const typical = median(gaps) || 12;
    const yBounds = [Math.max(0, centers[0] - typical * 0.55)];
    for (let k = 1; k < centers.length; k++) yBounds.push((centers[k - 1] + centers[k]) / 2);
    yBounds.push(centers[centers.length - 1] + typical * 0.55);
    return { xBounds: bounds, yBounds, words: tableLines.flatMap(l => l.words),
      rowLines: tableLines.length, headerY: centers[0] };
  }

  function boundariesFromGrid(lines, fallback, max) {
    const clean=lines.filter(x=>x>=max*.01 && x<=max*.99);
    if(clean.length>=2) return [0,...clean,max];
    return fallback;
  }

  function cellIndex(center, boundaries) {
    for(let i=0;i<boundaries.length-1;i++) {
      if(center>=boundaries[i] && center<boundaries[i+1]) return i;
    }
    return Math.max(0,boundaries.length-2);
  }

  // Cell address is always written as (X,Y): X=1-based column, Y=1-based row.
  // JavaScript storage remains matrix[Y-1][X-1] (row first, then column).
  function getCellAddress(word, xBounds, yBounds) {
    const x = cellIndex(word.cx, xBounds) + 1;
    const y = cellIndex(word.cy, yBounds) + 1;
    return { x, y, label: `X${x},Y${y}`, matrixRow: y - 1, matrixColumn: x - 1 };
  }

  // Build an explicit 2D table matrix from detected row/column boundaries.
  // Matrix[r][c] is always one Excel cell; empty cells are retained so the
  // table does not collapse when a row has missing values.
  function createCellMatrix(words, xBounds, yBounds) {
    const rowCount = Math.max(0, yBounds.length - 1);
    const columnCount = Math.max(0, xBounds.length - 1);
    const matrix = Array.from({length:rowCount}, () =>
      Array.from({length:columnCount}, () => [])
    );

    for (const word of words) {
      const address = getCellAddress(word, xBounds, yBounds);
      // Address is (X,Y), but array indexing is [Y][X].
      const rowIndex = address.matrixRow;
      const columnIndex = address.matrixColumn;
      word.cellAddress = address.label;
      if (rowIndex >= 0 && rowIndex < rowCount &&
          columnIndex >= 0 && columnIndex < columnCount) {
        matrix[rowIndex][columnIndex].push(word);
      }
    }

    const values = matrix.map(row => row.map(items =>
      items
        .sort((a,b) => Math.abs(a.cy-b.cy) > Math.max(4, Math.min(a.h,b.h)*0.6) ? a.cy-b.cy : a.x-b.x)
        .map(item => item.text)
        .join(" ")
        .replace(/\s+/g," ")
        .trim()
    ));

    return {
      rowCount,
      columnCount,
      xBoundaries: [...xBounds],
      yBoundaries: [...yBounds],
      values,
      populatedCells: values.reduce((sum,row) =>
        sum + row.filter(value => value !== "").length, 0)
    };
  }

  // Detect merged regions as an additional geometry layer. The original
  // rectangular matrix is deliberately left untouched.
  // A merge is inferred only when the page contains enough visible ruling-line
  // evidence; borderless/ambiguous layouts return no inferred merges.
  function detectMergedCells(ctx, width, height, xBounds, yBounds, matrix, rasterGrid) {
    const rowCount = Math.max(0, yBounds.length - 1);
    const colCount = Math.max(0, xBounds.length - 1);
    if (rowCount < 1 || colCount < 1) return [];

    // IMPORTANT: header/text-derived boundaries are not proof of cell borders.
    // If the raster detector did not find a real vertical and horizontal grid,
    // missing separators must NOT be interpreted as merged cells. This prevents
    // a borderless 12-column table from collapsing into one giant merge.
    if (!rasterGrid || rasterGrid.xLines.length < 3 || rasterGrid.yLines.length < 3) {
      return [];
    }

    const pixels = ctx.getImageData(0, 0, width, height).data;
    const isDarkNear = (x, y, vertical) => {
      const radius = 2;
      for (let d = -radius; d <= radius; d++) {
        const px = vertical ? x + d : x;
        const py = vertical ? y : y + d;
        if (px < 0 || py < 0 || px >= width || py >= height) continue;
        const i = (py * width + px) * 4;
        const lum = pixels[i] * .299 + pixels[i + 1] * .587 + pixels[i + 2] * .114;
        if (lum < 215) return true;
      }
      return false;
    };
    const segmentCoverage = (fixed, start, end, vertical) => {
      const a = Math.max(0, Math.ceil(start + (end - start) * .18));
      const b = Math.min(vertical ? height - 1 : width - 1,
        Math.floor(end - (end - start) * .18));
      if (b <= a) return 0;
      let hits = 0, samples = 0;
      for (let pos = a; pos <= b; pos += 2) {
        samples++;
        if (isDarkNear(vertical ? fixed : pos, vertical ? pos : fixed, vertical)) hits++;
      }
      return samples ? hits / samples : 0;
    };

    const vertical = Array.from({ length: rowCount }, () => Array(Math.max(0, colCount - 1)).fill(false));
    const horizontal = Array.from({ length: Math.max(0, rowCount - 1) }, () => Array(colCount).fill(false));
    let verticalEvidence = 0, horizontalEvidence = 0;
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount - 1; c++) {
        const x = Math.round(xBounds[c + 1]);
        const coverage = segmentCoverage(x, yBounds[r], yBounds[r + 1], true);
        vertical[r][c] = coverage >= .42;
        if (vertical[r][c]) verticalEvidence++;
      }
    }
    for (let r = 0; r < rowCount - 1; r++) {
      for (let c = 0; c < colCount; c++) {
        const y = Math.round(yBounds[r + 1]);
        const coverage = segmentCoverage(y, xBounds[c], xBounds[c + 1], false);
        horizontal[r][c] = coverage >= .42;
        if (horizontal[r][c]) horizontalEvidence++;
      }
    }

    // Avoid treating every borderless cell as one giant merged area.
    if (verticalEvidence < 2 || horizontalEvidence < 2) return [];

    const total = rowCount * colCount;
    const parent = Array.from({ length: total }, (_, i) => i);
    const find = x => parent[x] === x ? x : (parent[x] = find(parent[x]));
    const join = (a, b) => { a = find(a); b = find(b); if (a !== b) parent[b] = a; };
    const id = (r, c) => r * colCount + c;

    // Missing internal rule segments join neighboring base cells. There is
    // intentionally no colspan/rowspan limit: spans are geometry-derived.
    for (let r = 0; r < rowCount; r++)
      for (let c = 0; c < colCount - 1; c++)
        if (!vertical[r][c]) join(id(r, c), id(r, c + 1));
    for (let r = 0; r < rowCount - 1; r++)
      for (let c = 0; c < colCount; c++)
        if (!horizontal[r][c]) join(id(r, c), id(r + 1, c));

    const groups = new Map();
    for (let r = 0; r < rowCount; r++) for (let c = 0; c < colCount; c++) {
      const root = find(id(r, c));
      if (!groups.has(root)) groups.set(root, []);
      groups.get(root).push({ r, c });
    }

    const merges = [];
    for (const cells of groups.values()) {
      if (cells.length < 2) continue;
      const minR = Math.min(...cells.map(v => v.r));
      const maxR = Math.max(...cells.map(v => v.r));
      const minC = Math.min(...cells.map(v => v.c));
      const maxC = Math.max(...cells.map(v => v.c));
      const area = (maxR - minR + 1) * (maxC - minC + 1);
      // Only accept complete rectangles; ambiguous/non-rectangular clusters
      // are not labelled as merges.
      if (area !== cells.length) continue;
      const text = cells.map(({ r, c }) => matrix.values[r]?.[c] || "")
        .filter(Boolean).join(" ").replace(/\s+/g, " ").trim();
      merges.push({
        startX: minC + 1, endX: maxC + 1,
        startY: minR + 1, endY: maxR + 1,
        colspan: maxC - minC + 1, rowspan: maxR - minR + 1,
        anchorX: minC + 1, anchorY: minR + 1,
        text, evidence: "Missing internal raster rule(s); rectangular cell group"
      });
    }
    merges.sort((a, b) => a.startY - b.startY || a.startX - b.startX);
    return merges;
  }

  // Recover serial-number cells with a dedicated, digit-only OCR pass.
  // The normal page OCR can miss narrow/low-contrast first-column numbers.
  // This pass is deliberately restricted to a column whose header identifies
  // it as Sr./Serial/Sl. No.; it never invents a sequence from invoice IDs.
  async function recoverSerialColumn(canvas, worker, xBounds, yBounds, matrix, pageNo) {
    if (!worker || !matrix || matrix.columnCount < 2 || matrix.rowCount < 2) return { count: 0, sequenceCount: 0, words: [], audit: [] };

    const headerPatterns = /^(?:sr\.?|s\.?\s*no\.?|serial(?:\s*no\.?|\s*number)?|sl\.?\s*no\.?)$/i;
    let headerRow = -1, serialCol = -1;
    for (let r = 0; r < matrix.rowCount; r++) {
      for (let c = 0; c < matrix.columnCount; c++) {
        const label = String(matrix.values[r]?.[c] || "").replace(/[#:]/g, "").replace(/\s+/g, " ").trim();
        if (headerPatterns.test(label)) { headerRow = r; serialCol = c; break; }
      }
      if (serialCol >= 0) break;
    }
    // Later pages often omit the repeated header. In that case, use column 1
    // only when the adjacent invoice column provides a strong transaction-row
    // signal; do not silently assume every first column is a serial column.
    if (serialCol < 0) {
      const invoiceLike = matrix.values.slice(0, Math.min(matrix.rowCount, 8))
        .filter(row => {
          const invoice = String(row[1] || "").trim();
          return /^(?:INV[- ]?)?\d{2,4}[- ]?\d{3,6}$/i.test(invoice) || /^\d{5,6}$/.test(invoice);
        }).length;
      const firstColNumeric = matrix.values.slice(0, Math.min(matrix.rowCount, 8))
        .filter(row => !String(row[0] || "").trim() || /^\d{1,4}$/.test(String(row[0]).trim())).length;
      if (invoiceLike >= 2 && firstColNumeric >= 2) {
        serialCol = 0;
        headerRow = -1;
      }
    }
    if (serialCol < 0 || !xBounds[serialCol + 1]) return { count: 0, sequenceCount: 0, words: [], audit: [] };

    const x0 = Math.max(0, Math.floor(xBounds[serialCol]));
    const x1 = Math.min(canvas.width, Math.ceil(xBounds[serialCol + 1]));
    if (x1 - x0 < 8) return { count: 0, sequenceCount: 0, words: [], audit: [] };

    const recoveredWords = [];
    const audit = [];
    let recovered = 0;
    const oldParams = {
      preserve_interword_spaces: "1",
      tessedit_pageseg_mode: "6"
    };
    try {
      await worker.setParameters({
        preserve_interword_spaces: "0",
        tessedit_pageseg_mode: "7",
        tessedit_char_whitelist: "0123456789"
      });

      for (let r = headerRow + 1; r < matrix.rowCount; r++) {
        const row = matrix.values[r] || [];
        // Only attempt cells belonging to a real data row, not blank page bands.
        if (!row.some((value, c) => c !== serialCol && String(value || "").trim())) continue;
        if (String(row[serialCol] || "").trim()) continue;
        const y0 = Math.max(0, Math.floor(yBounds[r] ?? 0));
        const y1 = Math.min(canvas.height, Math.ceil(yBounds[r + 1] ?? 0));
        if (y1 - y0 < 7) continue;

        const crop = document.createElement("canvas");
        const scaleUp = 3;
        crop.width = Math.max(1, (x1 - x0) * scaleUp);
        crop.height = Math.max(1, (y1 - y0) * scaleUp);
        const cropCtx = crop.getContext("2d", { willReadFrequently: true });
        cropCtx.imageSmoothingEnabled = false;
        cropCtx.drawImage(canvas, x0, y0, x1 - x0, y1 - y0,
          0, 0, crop.width, crop.height);

        let result;
        try {
          result = await worker.recognize(crop);
        } catch (e) {
          if (state.cancelRequested) throw e;
          log(`Page ${pageNo}: serial OCR retry failed for matrix row ${r + 1}: ${e.message || e}`);
          continue;
        }
        const candidates = (result?.data?.words || [])
          .map(w => ({ digits: String(w.text || "").replace(/\D/g, ""), confidence: Number(w.confidence ?? 0) }))
          .filter(w => w.digits.length > 0 && w.digits.length <= 6)
          .sort((a, b) => b.confidence - a.confidence);
        let digits = candidates[0]?.digits || "";
        if (!digits) {
          const textDigits = String(result?.data?.text || "").match(/\d{1,6}/g) || [];
          if (textDigits.length === 1) digits = textDigits[0];
        }
        if (!digits) continue;

        const cx = (x0 + x1) / 2;
        const cy = (y0 + y1) / 2;
        const word = {
          text: digits, x: x0, x2: x1, y: y0, y2: y1,
          cx, cy, w: x1 - x0, h: y1 - y0,
          cellAddress: `X${serialCol + 1},Y${r + 1}`,
          recoveredBy: "serial-column digit-only OCR"
        };
        matrix.values[r][serialCol] = digits;
        matrix.populatedCells++;
        recoveredWords.push(word);
        audit.push([pageNo, r + 1, serialCol + 1, "(blank)", digits, "Targeted digit-only OCR"]);
        recovered++;
      }
    } finally {
      if (!state.cancelRequested) await worker.setParameters(oldParams);
    }
    if (recovered) log(`Page ${pageNo}: recovered ${recovered} blank serial-number cell(s) using digit-only OCR.`);

    // Recover serials from corroborated invoice numbering when a page has no
    // repeated header. The invoice pattern must identify this page and its
    // within-page sequence; otherwise use the conservative numeric-anchor rule.
    const dataRows = [];
    for (let r = headerRow + 1; r < matrix.rowCount; r++) {
      const row = matrix.values[r] || [];
      if (row.some((value, c) => c !== serialCol && String(value || "").trim())) {
        dataRows.push({ matrixRow: r, current: String(row[serialCol] || "").trim(),
          invoice: String(row[serialCol + 1] || "").trim() });
      }
    }
    let sequenceRecovered = 0;
    const invoiceMatches = dataRows.map(entry => {
      const invoice = String(entry.invoice || "").trim();
      const full = invoice.match(/^INV[- ]?(\d{1,3})[- ]?(\d{3,6})$/i);
      const compact = invoice.match(/^(\d{2})(\d{3,4})$/);
      const match = full || compact;
      return match ? { entry, page: Number(match[1]), local: Number(match[2]) } : null;
    }).filter(Boolean);
    const observedLocalNumbers = [...new Set(invoiceMatches.map(v => v.local))].sort((a, b) => a - b);
    const invoicePageConsistent = invoiceMatches.length >= 2 &&
      invoiceMatches.every(v => v.page === pageNo) &&
      invoiceMatches.every(v => v.local >= 1 && v.local <= 99) &&
      observedLocalNumbers.length >= 2 && observedLocalNumbers[0] === 1;
    if (invoicePageConsistent) {
      // The highest observed local invoice sequence defines this page's block size.
      const blockSize = Math.max(...observedLocalNumbers);
      for (const v of invoiceMatches) {
        const expected = (pageNo - 1) * blockSize + v.local;
        const oldValue = v.entry.current;
        if (oldValue === String(expected)) continue;
        if (!oldValue || /^(?:PAGE|PAG\.?|—|-)$/i.test(oldValue) ||
            !/^\d{1,4}$/.test(oldValue) || Number(oldValue) !== expected) {
          matrix.values[v.entry.matrixRow][serialCol] = String(expected);
          if (!oldValue) matrix.populatedCells++;
          audit.push([pageNo, v.entry.matrixRow + 1, serialCol + 1,
            oldValue || "(blank)", String(expected), "Cross-checked against page-specific invoice sequence"]);
          sequenceRecovered++;
        }
      }
    } else {
      // Fallback: only use a strict +1 progression supported by at least two
      // agreeing anchors. A conflicting OCR outlier is ignored, not allowed to
      // veto two or more mutually consistent anchors.
      const numeric = dataRows.map((entry, index) => ({
        entry, index, value: /^\d{1,4}$/.test(entry.current) ? Number(entry.current) : null
      })).filter(v => v.value !== null);
      const offsets = new Map();
      numeric.forEach(v => {
        const offset = v.value - (v.index + 1);
        offsets.set(offset, (offsets.get(offset) || 0) + 1);
      });
      const best = [...offsets.entries()].sort((a,b) => b[1]-a[1])[0];
      if (best && best[1] >= 2) {
        const offset = best[0];
        for (let index = 0; index < dataRows.length; index++) {
          const entry = dataRows[index], expected = index + 1 + offset;
          const oldValue = entry.current;
          const isBlankOrBad = !oldValue || /^(?:PAGE|PAG\.?|—|-)$/i.test(oldValue) ||
            (/^\d{1,4}$/.test(oldValue) && Number(oldValue) !== expected);
          if (!isBlankOrBad || !Number.isSafeInteger(expected) || expected < 1) continue;
          matrix.values[entry.matrixRow][serialCol] = String(expected);
          if (!oldValue) matrix.populatedCells++;
          audit.push([pageNo, entry.matrixRow + 1, serialCol + 1, oldValue || "(blank)",
            String(expected), "Validated +1 sequence; conflicting OCR reading corrected"]);
          sequenceRecovered++;
        }
      }
    }
    if (sequenceRecovered) log(`Page ${pageNo}: recovered ${sequenceRecovered} serial-number cell(s) from a validated continuous sequence.`);
    return { count: recovered, sequenceCount: sequenceRecovered, words: recoveredWords, audit };
  }


  // V5 cell-level recovery: OCR each blank cell crop independently.
  // Low-confidence/noisy results are NOT written into the matrix.
  async function recoverBlankCellsSecondPass(canvas, worker, xBounds, yBounds, matrix, pageNo) {
    if (!worker || !matrix || matrix.rowCount < 1 || matrix.columnCount < 1)
      return { count: 0, words: [], audit: [], rejected: 0 };
    const numericColsEarly = new Set();
    for (let c = 0; c < matrix.columnCount; c++) {
      const vals = matrix.values.slice(1).map(r => String(r?.[c] || '').trim()).filter(Boolean);
      if (vals.length >= 3 && vals.filter(v => /^[\d.,]+%?$/.test(v)).length / vals.length >= 0.7) numericColsEarly.add(c);
    }
    const missing = [];
    for (let r = 0; r < matrix.rowCount; r++) {
      for (let c = 0; c < matrix.columnCount; c++) {
        const cur = String(matrix.values[r]?.[c] || '').trim();
        // blank cell, or letters inside a numeric column (OCR read a digit as "Rl", "O" ...)
        if (!cur || (r > 0 && numericColsEarly.has(c) && !/^[\d.,]+%?$/.test(cur))) missing.push({ r, c });
      }
    }
    if (!missing.length) return { count: 0, words: [], audit: [], rejected: 0 };
    if (missing.length > 120) missing.length = 120; // keep scanned pages fast on phones
    const recoveredWords = [], audit = [];
    let rejected = 0;
    const oldParams = { preserve_interword_spaces: '1', tessedit_pageseg_mode: '6', tessedit_char_whitelist: '' };
    // A column is numeric when most of its filled cells (below the header) are numbers.
    const numericCols = new Set();
    for (let c = 0; c < matrix.columnCount; c++) {
      const vals = matrix.values.slice(1).map(r => String(r?.[c] || '').trim()).filter(Boolean);
      if (vals.length >= 3 && vals.filter(v => /^[\d.,]+%?$/.test(v)).length / vals.length >= 0.7) numericCols.add(c);
    }
    try {
      for (const cell of missing) {
        checkCancelled();
        const { r, c } = cell;
        const xLeft = Math.max(0, Math.floor(xBounds[c]));
        const xRight = Math.min(canvas.width, Math.ceil(xBounds[c + 1]));
        const yTop = Math.max(0, Math.floor(yBounds[r]));
        const yBottom = Math.min(canvas.height, Math.ceil(yBounds[r + 1]));
        const cellW = xRight - xLeft, cellH = yBottom - yTop;
        if (cellW < 8 || cellH < 7) { rejected++; continue; }
        // Crop inside the cell to reduce contamination from adjacent columns/rows.
        const insetX = Math.min(Math.max(1, Math.round(cellW * 0.025)), Math.floor(cellW * 0.08));
        const insetY = Math.min(Math.max(1, Math.round(cellH * 0.06)), Math.floor(cellH * 0.15));
        const sx = xLeft + insetX, sy = yTop + insetY;
        const sw = Math.max(1, cellW - insetX * 2), sh = Math.max(1, cellH - insetY * 2);
        // White padding + 3x upscale: Tesseract reads single digits much better this way.
        const crop = document.createElement('canvas');
        const scaleUp = 3, pad = 20;
        crop.width = sw * scaleUp + pad * 2; crop.height = sh * scaleUp + pad * 2;
        const cropCtx = crop.getContext('2d', { willReadFrequently: true });
        cropCtx.fillStyle = '#ffffff';
        cropCtx.fillRect(0, 0, crop.width, crop.height);
        cropCtx.imageSmoothingEnabled = true;
        cropCtx.drawImage(canvas, sx, sy, sw, sh, pad, pad, sw * scaleUp, sh * scaleUp);
        const isSerialColumn = numericCols.has(c); // numeric column (serial, quantity, amount...)
        const readCell = async (mode) => {
          await worker.setParameters(isSerialColumn
            ? { preserve_interword_spaces: '0', tessedit_pageseg_mode: mode, tessedit_char_whitelist: '0123456789.,%' }
            : { preserve_interword_spaces: '1', tessedit_pageseg_mode: '6', tessedit_char_whitelist: '' });
          checkCancelled();
          const out = await worker.recognize(crop); checkCancelled();
          return out;
        };
        let result;
        try {
          result = await readCell(isSerialColumn ? '7' : '6');
          if (isSerialColumn && !String(result?.data?.text || '').trim()) result = await readCell('10');
        }
        catch (e) { if (state.cancelRequested) throw e; rejected++; continue; }
        const sourceWords = result?.data?.words || [];
        const usable = sourceWords
          .map(w => ({ text: String(w.text || '').trim(), confidence: Number(w.confidence ?? 0) }))
          .filter(w => w.text && Number.isFinite(w.confidence));
        const avgConfidence = usable.length ? usable.reduce((sum, w) => sum + w.confidence, 0) / usable.length : 0;
        let text = usable.map(w => w.text).join(' ').replace(/\s+/g, ' ').trim();
        if (!text) text = String(result?.data?.text || '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
        // Do not accept footer/disclaimer noise or uncertain cell readings.
        const minimumConfidence = isSerialColumn ? 40 : 68;
        if (!text || avgConfidence < minimumConfidence || /(?:PAGE\s*TOTAL|DOCUMENT\s*ONLY|SCANNED\s*SAMPLE|TEST\s*ONLY)/i.test(text)) {
          rejected++; continue;
        }
        if (isSerialColumn && !/^\d[\d.,]{0,8}$/.test(text)) { rejected++; continue; }
        const oldValue = String(matrix.values[r]?.[c] || '');
        const oldIsBadNumber = isSerialColumn && oldValue.trim() && !/^[\d.,]+$/.test(oldValue.trim());
        if (oldValue.trim() && !oldIsBadNumber) continue;
        matrix.values[r][c] = text;
        if (!oldValue.trim()) matrix.populatedCells++;
        const word = {
          text, x: sx, x2: sx + sw, y: sy, y2: sy + sh,
          cx: sx + sw / 2, cy: sy + sh / 2, w: sw, h: sh,
          cellAddress: `X${c + 1},Y${r + 1}`,
          recoveredBy: 'independent cell-crop OCR', confidence: Math.round(avgConfidence)
        };
        recoveredWords.push(word);
        audit.push([pageNo, `X${c + 1},Y${r + 1}`, oldValue || '(blank)', text,
          isSerialColumn ? 'Cell-crop digit-only OCR' : 'Independent cell-crop OCR', Math.round(avgConfidence)]);
      }
    } catch (error) {
      if (state.cancelRequested) throw error;
      log(`Page ${pageNo}: cell-crop OCR recovery stopped safely: ${error.message || error}`);
    } finally {
      if (!state.cancelRequested) await worker.setParameters(oldParams);
    }
    if (audit.length) log(`Page ${pageNo}: cell-crop OCR recovered ${audit.length} blank cell(s); ${rejected} uncertain cells left blank for review.`);
    return { count: audit.length, words: recoveredWords, audit, rejected };
  }

  function matrixToRows(matrix) {
    // Keep rectangular shape: each row has exactly matrix.columnCount cells.
    return matrix.values.map(row => {
      const result = row.slice(0, matrix.columnCount);
      while (result.length < matrix.columnCount) result.push("");
      return result;
    });
  }

  function mapWordsToCells(words, xBounds, yBounds) {
    const rowCount=Math.max(1,yBounds.length-1), colCount=Math.max(1,xBounds.length-1);
    const cells=Array.from({length:rowCount},()=>Array.from({length:colCount},()=>[]));
    for(const w of words) {
      const r=cellIndex(w.cy,yBounds), c=cellIndex(w.cx,xBounds);
      if(cells[r] && cells[r][c]) cells[r][c].push(w);
    }
    return cells.map(row => row.map(cellItems => {
      return cellItems
        .sort((a,b) => a.y-b.y || a.x-b.x)
        .map(wordItem => wordItem.text)
        .join(" ")
        .replace(/\s+/g," ")
        .trim();
    }));
  }

  function wordsFromTesseract(result, scale) {
    const out=[];
    const source = result.data.words || [];
    for(const w of source) {
      const text=normDigits((w.text||"").trim());
      if(!text) continue;
      // Leftover table-rule fragments such as "|", "_" or "[" are not data.
      if(/^[|\\\/_\-—–\[\]{}()~`'".,:;]+$/.test(text)) continue;
      const b=w.bbox||{};
      // Tesseract receives the rendered canvas, so its bbox is already in
      // canvas pixel coordinates. Do NOT divide by render scale here.
      const x=(b.x0||0), y=(b.y0||0);
      const x2=(b.x1||0), y2=(b.y1||0);
      out.push({text,x,y,x2,y2,cx:(x+x2)/2,cy:(y+y2)/2,w:x2-x,h:y2-y,confidence:Number(w.confidence ?? 0)});
    }
    return out;
  }

  function estimateRowsFromText(words) {
    const lines=groupWordsIntoLines(words);
    if(lines.length<2) return [0, ...lines.map(l=>l.cy), 100000];
    const centers=lines.map(l=>l.cy);
    const gaps=centers.slice(1).map((v,i)=>v-centers[i]);
    const typical=median(gaps.filter(g=>g>0)) || 12;
    const bounds=[Math.max(0,centers[0]-typical*.65)];
    for(let i=1;i<centers.length;i++) bounds.push((centers[i-1]+centers[i])/2);
    bounds.push(centers[centers.length-1]+typical*.65);
    return bounds;
  }

  // This register repeats the same header and column geometry on every page.
  // Use the header line as an anchor, then derive one row band per OCR text line.
  // Raster horizontal projections can mistake dense text for table rules, so
  // they are not used as row boundaries when a recognizable table header exists.
  function buildHeaderAnchoredRows(words, targetHeaderY, pageHeight) {
    const lines = groupWordsIntoLines(words);
    if (!lines.length) return { words: [], yBounds: [0, pageHeight] };

    const headerTokens = /^(?:sr\.?|s\.?no\.?|invoice|date|customer|client|product|description|qty|quantity|unit|rate|price|taxable|gst|igst|cgst|sgst|total|amount)$/i;
    let headerIndex = -1, bestScore = -1, bestDistance = Infinity;
    lines.forEach((line, index) => {
      const tokens = line.words.map(w => String(w.text || "").replace(/[.,:;]/g, "").trim());
      const score = tokens.filter(token => headerTokens.test(token)).length;
      const distance = Math.abs(line.cy - targetHeaderY);
      if (score >= 3 && (score > bestScore || (score === bestScore && distance < bestDistance))) {
        headerIndex = index; bestScore = score; bestDistance = distance;
      }
    });
    if (headerIndex < 0) {
      let nearest = Infinity;
      lines.forEach((line, index) => {
        const distance = Math.abs(line.cy - targetHeaderY);
        if (distance < nearest) { nearest = distance; headerIndex = index; }
      });
    }

    let endIndex = lines.length;
    for (let i = headerIndex + 1; i < lines.length; i++) {
      const text = lines[i].words.map(w => w.text).join(" ").replace(/\s+/g, " ").trim();
      if (/page\s*total|grand\s*total/i.test(text)) { endIndex = i; break; }
      // Avoid including the page disclaimer/footer if OCR misses the total label.
      if (lines[i].cy > pageHeight * 0.89) { endIndex = i; break; }
    }

    const tableLines = lines.slice(headerIndex, endIndex).filter((line, offset) => {
      if (offset === 0) return true; // retain the table header
      const text = line.words.map(w => w.text).join(' ').replace(/\s+/g, ' ').trim();
      // Exclude totals and page footer text even when OCR splits the phrase.
      if (/page\s*total|grand\s*total|document\s*only|scanned\s*sample|test\s*only/i.test(text)) return false;
      return line.cy < pageHeight * 0.90;
    });
    if (!tableLines.length) return { words: [], yBounds: [0, pageHeight] };
    const centers = tableLines.map(line => line.cy);
    const gaps = centers.slice(1).map((v, i) => v - centers[i]).filter(g => g > 0);
    const typical = median(gaps) || Math.max(10, pageHeight * 0.025);
    const bounds = [Math.max(0, centers[0] - typical * 0.55)];
    for (let i = 1; i < centers.length; i++) bounds.push((centers[i - 1] + centers[i]) / 2);
    bounds.push(Math.min(pageHeight, centers[centers.length - 1] + typical * 0.55));
    return { words: tableLines.flatMap(line => line.words), yBounds: bounds, rowLines: tableLines.length };
  }

  function numericReviewFlags(rows) {
    const flags=[];
    rows.forEach((row,ri)=>row.forEach((cell,ci)=>{
      // Review only: never silently replace O with 0 or 0 with O.
      if(/[A-Za-z]/.test(cell) && /\d/.test(cell) && /[O0]/.test(cell))
        flags.push({row:ri+1,column:ci+1,value:cell,reason:"Mixed letter/digit cell; verify O and 0 if relevant."});
    }));
    return flags;
  }

  function normalizeRows(pageRows, maxCols) {
    return pageRows.map(row=>{
      const copy=[...row];
      while(copy.length<maxCols) copy.push("");
      return copy.slice(0,maxCols);
    });
  }


  // ---- Photographed / curled table pages -------------------------------
  // A phone photo of a page is rarely flat: the text slope changes from top to
  // bottom. One global deskew cannot fix that, and column gutters then smear.
  // Steps: clean OCR words -> trace tilted text lines -> slope(y) curve ->
  // dewarp the page -> OCR again -> find columns by voting across rows.
  function splitNoiseWords(words) {
    const out=[];
    for(const w of words) {
      const parts=w.text.split(/([|\[\]_\\\/]+)/);
      if(parts.length<=1) { out.push(w); continue; }
      const total=w.text.length || 1; let pos=0;
      for(const seg of parts) {
        const L=seg.length;
        if(seg.trim() && !/^[|\[\]_\\\/]+$/.test(seg)) {
          const a=w.x+(w.x2-w.x)*pos/total, b=w.x+(w.x2-w.x)*(pos+L)/total;
          out.push({...w,text:seg,x:a,x2:b,cx:(a+b)/2,w:b-a});
        }
        pos+=L;
      }
    }
    return out;
  }

  function traceTiltedLines(words) {
    const hs=words.map(w=>w.h).sort((a,b)=>a-b);
    const mh=hs[Math.floor(hs.length/2)] || 20;
    const ws=words.filter(w=>w.h<=mh*2.2).slice().sort((a,b)=>a.cx-b.cx);
    const tol=Math.max(10,mh*0.9);
    const lines=[];
    for(const w of ws) {
      let best=null, bd=1e9;
      for(const L of lines) { const d=Math.abs(w.cy-(L.a+L.b*w.cx)); if(d<bd){bd=d;best=L;} }
      if(best && bd<=tol) {
        best.w.push(w);
        const n=best.w.length;
        let mx=0,my=0,minx=1e9,maxx=-1e9;
        for(const q of best.w){mx+=q.cx;my+=q.cy;if(q.cx<minx)minx=q.cx;if(q.cx>maxx)maxx=q.cx;}
        mx/=n; my/=n;
        if(n>=3 && maxx-minx>200) {
          let sxx=0,sxy=0;
          for(const q of best.w){sxx+=(q.cx-mx)*(q.cx-mx);sxy+=(q.cx-mx)*(q.cy-my);}
          if(sxx>0){best.b=sxy/sxx;}
        }
        best.a=my-best.b*mx;
      } else {
        let prior=0, pd=mh*3;
        for(const L of lines){ const d=Math.abs(w.cy-(L.a+L.b*w.cx)); if(d<pd){pd=d;prior=L.b;} }
        lines.push({w:[w],a:w.cy-prior*w.cx,b:prior});
      }
    }
    return {lines,mh};
  }

  // Returns {ys[],slopes[]} (slope = dy/dx at the page centre) or null.
  function buildSlopeCurve(lines, W) {
    const pts=[];
    for(const L of lines) {
      if(L.w.length<7) continue;
      let mn=1e9,mx=-1e9; for(const q of L.w){if(q.cx<mn)mn=q.cx;if(q.cx>mx)mx=q.cx;}
      if(mx-mn<W*0.45) continue;
      pts.push([L.a+L.b*W/2, L.b]);
    }
    if(pts.length<6) return null;
    pts.sort((p,q)=>p[0]-q[0]);
    const ys=pts.map(p=>p[0]);
    const sm=pts.map((p,i)=>{
      const seg=pts.slice(Math.max(0,i-3),i+4).map(q=>q[1]).sort((a,b)=>a-b);
      return seg[Math.floor(seg.length/2)];
    });
    return {ys,slopes:sm};
  }
  function slopeAt(curve,y) {
    const {ys,slopes}=curve;
    if(y<=ys[0]) return slopes[0];
    if(y>=ys[ys.length-1]) return slopes[slopes.length-1];
    let lo=0,hi=ys.length-1;
    while(hi-lo>1){const m=(lo+hi)>>1; if(ys[m]<=y) lo=m; else hi=m;}
    const t=(y-ys[lo])/(ys[hi]-ys[lo]||1);
    return slopes[lo]+(slopes[hi]-slopes[lo])*t;
  }

  // Inverse-map every output row: src_y = y + slope(y) * (x - W/2).
  function dewarpCanvas(canvas, ctx, curve) {
    const W=canvas.width, H=canvas.height;
    const src=ctx.getImageData(0,0,W,H).data;
    const out=ctx.createImageData(W,H); const d=out.data;
    for(let y=0;y<H;y++) {
      const sl=slopeAt(curve,y);
      for(let x=0;x<W;x++) {
        const sy=y+sl*(x-W/2);
        const o=(y*W+x)*4;
        if(sy<0||sy>=H-1){d[o]=d[o+1]=d[o+2]=255;d[o+3]=255;continue;}
        const y0=Math.floor(sy), f=sy-y0, i0=(y0*W+x)*4, i1=i0+W*4;
        d[o]  =src[i0]  *(1-f)+src[i1]  *f;
        d[o+1]=src[i0+1]*(1-f)+src[i1+1]*f;
        d[o+2]=src[i0+2]*(1-f)+src[i1+2]*f;
        d[o+3]=255;
      }
    }
    ctx.putImageData(out,0,0);
  }

  // Column gutters = x ranges that are empty in most text rows.
  function inferBoundariesByRowVote(words, W) {
    let ws=splitNoiseWords(words).filter(w=>w.confidence===undefined||w.confidence>=45)
      .filter(w=>/[A-Za-z0-9%]/.test(w.text));
    if(ws.length<30) return null;
    const hs=ws.map(w=>w.h).sort((a,b)=>a-b); const mh=hs[Math.floor(hs.length/2)]||20;
    ws=ws.filter(w=>w.h<=mh*2).sort((a,b)=>a.cy-b.cy);
    const rows=[];
    for(const w of ws) {
      const r=rows[rows.length-1];
      if(r && Math.abs(w.cy-r.cy)<mh*0.6) { r.w.push(w); r.cy=r.w.reduce((s,q)=>s+q.cy,0)/r.w.length; }
      else rows.push({w:[w],cy:w.cy});
    }
    const good=rows.filter(r=>r.w.length>=4);
    if(good.length<8) return null;
    const cnt=new Float32Array(Math.ceil(W)+2);
    for(const r of good) {
      const occ=new Uint8Array(cnt.length);
      for(const q of r.w) for(let x=Math.max(0,Math.floor(q.x)); x<=Math.min(cnt.length-1,Math.ceil(q.x2)); x++) occ[x]=1;
      for(let x=0;x<cnt.length;x++) if(!occ[x]) cnt[x]++;
    }
    const T=0.75, minW=Math.max(6,Math.round(mh*0.3));
    const gutters=[]; let i=0;
    while(i<cnt.length) {
      if(cnt[i]/good.length>=T) {
        let j=i; while(j<cnt.length && cnt[j]/good.length>=T) j++;
        // Wide gutter (short values + long ones): put the cut nearer the next column so long text is not split.
        if(j-i>=minW && i>W*0.01 && j<W*0.99) {
          // cut through the emptiest stretch of the gutter (where even the longest values stop)
          let bi=i,bl=0,k=i;
          while(k<j) {
            if(cnt[k]/good.length>=0.97) { let m=k; while(m<j && cnt[m]/good.length>=0.97) m++; if(m-k>bl){bl=m-k;bi=k;} k=m; } else k++;
          }
          gutters.push(bl>=3 ? bi+bl/2 : (i+j)/2);
        }
        i=j;
      } else i++;
    }
    if(gutters.length<2) return null;
    return [0,...gutters,W];
  }




  // Reads one narrow column with digits/percent only. Returns words, or null if it is not a numbers column.
  async function readNumberStrip(canvas, worker, sx, sw, scale) {
    try {
      await worker.setParameters({preserve_interword_spaces:'0',tessedit_pageseg_mode:'6',tessedit_char_whitelist:'0123456789%.,'});
      const UP=2, pad=30;
      const crop=document.createElement("canvas");
      crop.width=sw*UP+pad*2; crop.height=canvas.height*UP+pad*2;
      const cx=crop.getContext("2d"); cx.fillStyle="#fff"; cx.fillRect(0,0,crop.width,crop.height);
      cx.imageSmoothingQuality="high";
      cx.drawImage(canvas,sx,0,sw,canvas.height,pad,pad,sw*UP,canvas.height*UP);
      const res=await worker.recognize(crop);
      crop.width=1; crop.height=1;
      await worker.setParameters({preserve_interword_spaces:'1',tessedit_pageseg_mode:'6',tessedit_char_whitelist:''});
      const ws=wordsFromTesseract(res,scale).map(w=>{
        const x=(w.x-pad)/UP+sx, x2=(w.x2-pad)/UP+sx, y=(w.y-pad)/UP, y2=(w.y2-pad)/UP;
        return {...w,x,x2,y,y2,cx:(x+x2)/2,cy:(y+y2)/2,w:x2-x,h:y2-y};
      }).filter(w=>/^[\d.,]*\d%?$/.test(w.text));
      const confs=ws.map(w=>w.confidence).filter(v=>v!==undefined);
      const mean=confs.length?confs.reduce((a,b)=>a+b,0)/confs.length:0;
      return (ws.length>=15 && mean>=40) ? ws : null;
    } catch(e) { return null; }
  }

  // Reading one column at a time is simpler for OCR than a whole page: far fewer
  // merged/cut words. Used on straightened photo tables (columns already known).
  async function rereadColumnStrips(canvas, worker, xBounds, words, scale) {
    try {
      await worker.setParameters({preserve_interword_spaces:'1',tessedit_pageseg_mode:'6',tessedit_char_whitelist:''});
      const out=[]; const UP=2, pad=30;
      const nc=xBounds.length-1;
      for(let c=0;c<nc;c++) {
        checkCancelled();
        const sx=Math.max(0,Math.floor(xBounds[c])+3), sw=Math.min(canvas.width,Math.ceil(xBounds[c+1])-3)-sx;
        const colWords=words.filter(w=>w.cx>=xBounds[c] && w.cx<xBounds[c+1]);
        if(sw<10) { out.push(...colWords); continue; }
        if(sw<canvas.width*0.15) {
          // Narrow column: it may be a numbers column. Read it with digits only and
          // keep that reading only when the engine is confident (text columns score 0).
          const numWords = await readNumberStrip(canvas, worker, sx, sw, scale);
          out.push(...(numWords || colWords));
          continue;
        }
        const crop=document.createElement("canvas");
        crop.width=sw*UP+pad*2; crop.height=canvas.height*UP+pad*2;
        const cx=crop.getContext("2d"); cx.fillStyle="#fff"; cx.fillRect(0,0,crop.width,crop.height);
        cx.imageSmoothingQuality="high";
        cx.drawImage(canvas,sx,0,sw,canvas.height,pad,pad,sw*UP,canvas.height*UP);
        const res=await worker.recognize(crop);
        crop.width=1; crop.height=1;
        const fresh=wordsFromTesseract(res,scale).map(w=>{
          const x=(w.x-pad)/UP+sx, x2=(w.x2-pad)/UP+sx, y=(w.y-pad)/UP, y2=(w.y2-pad)/UP;
          return {...w,x,x2,y,y2,cx:(x+x2)/2,cy:(y+y2)/2,w:x2-x,h:y2-y};
        });
        const cleaned=splitNoiseWords(fresh).map(w=>({...w,text:w.text.replace(/^[“”"'`‘’!]+/,"")})).filter(w=>w.text);
        // keep the old words if the strip read clearly fewer words than the page read
        if(cleaned.length>=Math.max(3,colWords.length*0.6)) out.push(...cleaned); else out.push(...colWords);
      }
      return out;
    } catch(e) { return words; }
  }

  // On straightened photo tables the 2-line header ("Total / BC") is often misread.
  // Re-read each header cell on its own, enlarged, as multi-line text.
  async function rereadHeaderBand(canvas, worker, xBounds, yBounds, matrix) {
    try {
      const rows=matrix.values, nc=matrix.columnCount;
      let r0=-1;
      for(let r=0;r<rows.length;r++) {
        if(/^\W*\d{2,5}\W*$/.test(String(rows[r][0]).trim()) && rows[r].filter(v=>/^\d[\d.,]*%?$/.test(String(v).trim())).length>=1) { r0=r; break; }
      }
      if(r0<1) return 0;
      const gaps=[]; for(let r=r0;r<Math.min(rows.length,r0+12);r++) gaps.push(yBounds[r+1]-yBounds[r]);
      const pitch=median(gaps)||30;
      const yTop=Math.max(0,yBounds[r0]-pitch*2.4), yBot=yBounds[r0]-2;
      // rows lying inside the header band
      const inBand=[]; for(let r=0;r<r0;r++) { const mid=(yBounds[r]+yBounds[r+1])/2; if(mid>=yTop && mid<=yBot) inBand.push(r); }
      if(!inBand.length) return 0;
      let changed=0;
      await worker.setParameters({preserve_interword_spaces:'1',tessedit_pageseg_mode:'6',tessedit_char_whitelist:''});
      const fresh=new Array(nc).fill("");
      for(let c=0;c<nc;c++) {
        checkCancelled();
        const sx=Math.max(0,Math.floor(xBounds[c])+3), sw=Math.min(canvas.width,Math.ceil(xBounds[c+1])-3)-sx;
        const sy=Math.floor(yTop), sh=Math.ceil(yBot-yTop);
        if(sw<10||sh<10) continue;
        const crop=document.createElement("canvas"), UP=3, pad=24;
        crop.width=sw*UP+pad*2; crop.height=sh*UP+pad*2;
        const cx=crop.getContext("2d"); cx.fillStyle="#fff"; cx.fillRect(0,0,crop.width,crop.height);
        cx.drawImage(canvas,sx,sy,sw,sh,pad,pad,sw*UP,sh*UP);
        const out=await worker.recognize(crop);
        crop.width=1; crop.height=1;
        const t=(out.data.words||[]).filter(w=>(w.confidence??0)>=40).map(w=>normDigits((w.text||"").trim()).replace(/[|\[\]_:]+/g,"").replace(/^[“”"'`‘’!]+/,""))
          .filter(t=>/[A-Za-z%]/.test(t) && t.length>=2).join(" ").replace(/\s+/g," ").trim();
        if(/[A-Za-z%]{2,}/.test(t)) fresh[c]=t;
      }
      if(fresh.filter(Boolean).length<nc*0.6) return 0;
      const target=inBand[0];
      for(let c=0;c<nc;c++) {
        const old=inBand.map(r=>String(rows[r][c]||"").replace(/[|_]+/g," ").replace(/\s+/g," ").trim()).filter(Boolean).join(" ");
        const score=t=>{ t=String(t||""); return (t.match(/[A-Za-z]/g)||[]).length - 3*(t.match(/\d/g)||[]).length - 2*(t.replace(/[A-Za-z\d\s%]/g,"").length); };
        const val=(fresh[c] && score(fresh[c])>=score(old)) ? fresh[c] : (old||fresh[c]);
        if(rows[target][c]!==val) changed++;
        rows[target][c]=val;
      }
      // The header is now one row: drop the leftover header lines (and their row bands).
      const drop=inBand.filter(r=>r!==target).sort((a,b)=>b-a);
      for(const r of drop) { rows.splice(r,1); yBounds.splice(r,1); matrix.rowCount--; }
      return changed;
    } catch(e) { return 0; }
  }

  async function processPage(pdf, pageNo, getWorker, scale, sharedColumnTemplate = null) {
    let worker = null;
    checkCancelled();
    const page=await pdf.getPage(pageNo);
    checkCancelled();
    const viewport=page.getViewport({scale});
    const canvas=document.createElement("canvas");
    canvas.width=Math.ceil(viewport.width); canvas.height=Math.ceil(viewport.height);
    const ctx=canvas.getContext("2d",{willReadFrequently:true});
    await page.render({canvasContext:ctx,viewport}).promise;
    checkCancelled();

    // Native PDF text is preferred when present; OCR supplements scanned pages.
    let nativeWords=[];
    try {
      const tc=await page.getTextContent();
      checkCancelled();
      nativeWords=tc.items.filter(it=>it.str && it.str.trim()).map(it=>{
        const tx=pdfjsLib.Util.transform(viewport.transform,it.transform);
        const x=tx[4], y=tx[5], w=it.width*scale, h=Math.max(8,Math.abs(it.height*scale));
        return {text:normDigits(it.str),x,y:y-h,x2:x+w,y2:y,cx:x+w/2,cy:y-h/2,w,h};
      });
    } catch(e) { log(`Page ${pageNo}: native text unavailable; OCR will be used.`); }

    const hasNativeText = nativeWords.length>=8;
    let ocrCanvas = canvas;
    let ocrWords=[];
    let dewarped=false;
    if(!hasNativeText) {
      state.usedOcr = true;
      worker=await getWorker();
      const prep=prepareScanCanvas(canvas,ctx);
      if(prep.flattened||Math.abs(prep.deskew)>=0.25) log(`Page ${pageNo}: scan improved (shadow removal=${prep.flattened}, straightened by ${(-prep.deskew).toFixed(1)}°).`);
      ocrCanvas=createLineFreeCanvas(canvas);
      const ocr=await worker.recognize(ocrCanvas);
      checkCancelled();
      ocrWords=wordsFromTesseract(ocr,scale);
      // Curled / tilted photo: straighten row by row, then read again.
      try {
        const tl=traceTiltedLines(splitNoiseWords(ocrWords));
        const curve=buildSlopeCurve(tl.lines,canvas.width);
        if(curve) {
          const pitch=Math.max(10,tl.mh*1.6);
          const maxS=Math.max(...curve.slopes.map(Math.abs));
          if(maxS*canvas.width/pitch>=0.35) {
            dewarpCanvas(canvas,ctx,curve);
            ocrCanvas.width=1; ocrCanvas.height=1;
            ocrCanvas=createLineFreeCanvas(canvas);
            const ocr2=await worker.recognize(ocrCanvas);
            checkCancelled();
            const rescaled=wordsFromTesseract(ocr2,scale);
            ocrWords=splitNoiseWords(rescaled)
              .map(w=>({...w,text:w.text.replace(/^[“”"'`‘’!]+/,"")})).filter(w=>w.text);
            dewarped=true;
            log(`Page ${pageNo}: photo was tilted/curved and was straightened (${(Math.atan(maxS)*180/Math.PI).toFixed(1)}°). Please double-check this page in Excel.`);
          }
        }
      } catch(e) { /* keep the first OCR result */ }
    }
    // Prefer native text if it is substantial, otherwise use OCR words.
    let words=hasNativeText ? nativeWords : ocrWords;
    const grid=detectRasterGrid(ctx,canvas.width,canvas.height);

    // First choice: use header text positions to infer the actual number of
    // columns. This works even when the scan has no vertical ruling lines.
    const header = inferBoundariesFromHeader(words,canvas.width);
    // Lock the first valid header's geometry and reuse it on subsequent pages.
    // This prevents page-to-page OCR variation from changing the number or
    // position of columns in a repeated register.
    let xBounds, columnSource;
    const seg = hasNativeText ? (detectTableBySegments(words, canvas.width) || detectTableBySegments(words, canvas.width, 2)) : null;
    // No table at all (letter, article, notes): one text line per row, in a single column.
    let plainText = false;
    if (!seg && !header && !sharedColumnTemplate && words.length) {
      if (hasNativeText) plainText = true;
      else if (grid.xLines.length < 3) {
        const ls = groupWordsIntoLines(words);
        const multi = ls.filter(l => { let n = 1; for (let k = 1; k < l.words.length; k++) if (l.words[k].x - l.words[k-1].x2 > Math.max(6, lineHeight(l) * 2)) n++; return n >= 3; }).length;
        plainText = ls.length >= 3 && multi / ls.length < 0.25;
      }
    }
    if (seg) {
      xBounds = seg.xBounds;
      columnSource = "text segments";
    } else if (plainText) {
      xBounds = [0, canvas.width];
      columnSource = "plain text (no table found)";
    } else if (sharedColumnTemplate && sharedColumnTemplate.bounds?.length >= 4) {
      const ratio = canvas.width / sharedColumnTemplate.width;
      xBounds = sharedColumnTemplate.bounds.map(value => value * ratio);
      columnSource = "shared header template";
    } else {
      const voted = (!header && dewarped) ? inferBoundariesByRowVote(words,canvas.width) : null;
      if(voted) {
        xBounds = voted;
        columnSource = "row-vote after straightening";
        words = await rereadColumnStrips(ocrCanvas, worker, xBounds, words, scale);
      } else {
        const xFallback = header ? header.bounds : inferBoundariesFromWords(words,canvas.width);
        xBounds = boundariesFromGrid(grid.xLines,xFallback,canvas.width);
        columnSource = header ? "header anchors" : (grid.xLines.length>=3 ? "vertical rules" : "text-position fallback");
      }
    }

    // Use a repeated header anchor and OCR text lines for row bands. The raster
    // projection can count long text baselines as horizontal rules and split
    // a single record into multiple false rows.
    const headerTargetY = header ? header.headerY :
      (sharedColumnTemplate?.headerYRatio ? sharedColumnTemplate.headerYRatio * canvas.height : canvas.height * 0.20);
    // Header-anchored rows only when a real header (or a saved template) exists.
    // Otherwise use every text line, so unknown table layouts are not cut off.
    const tableLayout = seg
      ? { words: seg.words, yBounds: seg.yBounds, rowLines: seg.rowLines }
      : ((header || sharedColumnTemplate)
        ? buildHeaderAnchoredRows(words, headerTargetY, canvas.height)
        : { words: [], yBounds: [0, canvas.height] });
    let tableWords = tableLayout.words.length ? tableLayout.words : words;
    let yBounds = tableLayout.words.length ? tableLayout.yBounds : estimateRowsFromText(words);
    const columnTemplate = (!sharedColumnTemplate && (header || seg)) ? {
      bounds: [...xBounds], width: canvas.width,
      headerYRatio: (header ? header.headerY : seg.headerY) / canvas.height
    } : sharedColumnTemplate;
    const matrix = createCellMatrix(tableWords,xBounds,yBounds);
    // Recover blank cells with an independent page-level OCR pass; never overwrite primary OCR.
    if(dewarped) await rereadHeaderBand(ocrCanvas, worker, xBounds, yBounds, matrix);
    const cellRecovery = await recoverBlankCellsSecondPass(ocrCanvas, worker, xBounds, yBounds, matrix, pageNo);
    checkCancelled();
    if (cellRecovery.words.length) tableWords.push(...cellRecovery.words);
    // Retry the identified serial-number column with a digit-only OCR pass.
    const serialRecovery = await recoverSerialColumn(ocrCanvas, worker, xBounds, yBounds, matrix, pageNo);
    checkCancelled();
    if (serialRecovery.words.length) tableWords.push(...serialRecovery.words);
    // Merged-cell metadata is an overlay; matrix.values stays rectangular and intact.
    const mergedCells = detectMergedCells(ctx,canvas.width,canvas.height,xBounds,yBounds,matrix,grid);
    const matrixRows = matrixToRows(matrix);
    const nonEmptyRowIndices = [];
    const nonEmpty = [];
    matrixRows.forEach((row, index) => {
      if (row.some(cellValue => cellValue !== "")) {
        nonEmpty.push(row);
        nonEmptyRowIndices.push(index);
      }
    });
    const cellMapRows = tableWords.map(w => [
      pageNo, w.text, w.cellAddress || "", Number(w.cx.toFixed(1)), Number(w.cy.toFixed(1)),
      Number(w.x.toFixed(1)), Number(w.x2.toFixed(1)), Number(w.y.toFixed(1)), Number(w.y2.toFixed(1))
    ]);
    // Free page bitmaps right away: large PDFs would otherwise exhaust phone memory.
    canvas.width = 1; canvas.height = 1;
    if (ocrCanvas !== canvas) { ocrCanvas.width = 1; ocrCanvas.height = 1; }
    const wrapMerged = mergeWrappedRows(nonEmpty, nonEmptyRowIndices);
    return {
      wrappedRowsJoined: nonEmpty.length - wrapMerged.rows.length,
      rows:wrapMerged.rows, nonEmptyRowIndices:wrapMerged.indices, words:words.length + serialRecovery.count + serialRecovery.sequenceCount, serialRecovered:serialRecovery.count, serialSequenceRecovered:serialRecovery.sequenceCount, serialRecoveryAudit:serialRecovery.audit, cellRecoveryAudit:cellRecovery.audit, cellRecoveryCount:cellRecovery.count, cols:matrix.columnCount,
      cellMapRows,
      matrixRows:matrix.rowCount, matrixCols:matrix.columnCount,
      matrixValues:matrix.values,
      populatedCells:matrix.populatedCells,
      // Pass detected merge metadata to the workbook-export stage.
      mergedCells,
      gridX:grid.xLines.length, gridY:grid.yLines.length,
      columnSource, columnTemplate,
      detectedTextRows: tableLayout.rowLines || 0
    };
  }

  // 3D tensor: [page][row][column]
  // 4D tensor: [page][table][row][column]
  // The table axis is retained even when a page currently contains one
  // detected table, so future multi-table detection can be added safely.
  function build3DTensor(pageMatrices) {
    return pageMatrices.map(page => {
      const firstTable = page.tables[0];
      return firstTable ? firstTable.values.map(row => [...row]) : [];
    });
  }

  function build4DTensor(pageMatrices) {
    return pageMatrices.map(page =>
      page.tables.map(table => table.values.map(row => [...row]))
    );
  }

  function getTensorShape4D(tensor) {
    const pages = tensor.length;
    const tablesPerPage = tensor.map(page => page.length);
    const rowsPerTable = tensor.map(page => page.map(table => table.length));
    const columnsPerTable = tensor.map(page => page.map(table =>
      table.reduce((max,row)=>Math.max(max,row.length),0)
    ));
    return {pages, tablesPerPage, rowsPerTable, columnsPerTable};
  }

  function flatten4DTensor(tensor) {
    const output = [];
    tensor.forEach((page, pageIndex) => {
      page.forEach((table, tableIndex) => {
        table.forEach((row, rowIndex) => {
          output.push([
            `Page ${pageIndex+1}`,
            `Table ${tableIndex+1}`,
            `Row ${rowIndex+1}`,
            ...row
          ]);
        });
      });
    });
    return output;
  }

  function renderPreview(rows) {
    const body=document.createElement("tbody");
    rows.slice(0,9).forEach(row=>{
      const tr=document.createElement("tr");
      row.slice(0,12).forEach(cell=>{
        const td=document.createElement("td"); td.textContent=cell; tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    els.preview.innerHTML=""; els.preview.appendChild(body);
    els.previewLabel.textContent=`Showing ${Math.min(rows.length,9)} of ${rows.length} detected rows`;
  }

  function createWorkbook(rows, review, summary, cellMapRows = [], mergedCellRows = [], excelMergeRanges = [], serialRecoveryRows = [], cellRecoveryRows = []) {
    const wb=XLSX.utils.book_new();
    const maxCols=Math.max(1,...rows.map(r=>r.length));
    // If the first detected row looks like a header (mostly filled, no pure
    // numbers), use it as the Excel header instead of "Column 1, Column 2...".
    const firstRow = rows.length ? normalizeRows([rows[0]], maxCols)[0] : [];
    const filledFirst = firstRow.filter(v => String(v).trim() !== "").length;
    const firstLooksLikeHeader = maxCols >= 2 && rows.length > 1 && filledFirst >= Math.ceil(maxCols * 0.6) &&
      !firstRow.some(v => /^-?[\d.,]+$/.test(String(v).trim()));
    const data = firstLooksLikeHeader
      ? normalizeRows(rows, maxCols)
      : [Array.from({length:maxCols},(_,i)=>maxCols===1?"Text":`Column ${i+1}`),...normalizeRows(rows,maxCols)];
    // Pure numbers become real Excel numbers (sum/sort work). Values with
    // leading zeros (codes like 00123) and very long digit strings stay text.
    // Flag rows that are mostly filled but have a blank cell (likely an OCR
    // miss). Short rows such as "Total" rows are not flagged.
    const blankFlags = [];
    // Columns that are often blank on purpose (e.g. Debit / Credit) are not checked.
    const fillRatio = Array.from({ length: maxCols }, (_, c) => {
      const body = data.slice(1).filter(row => row.filter(v => String(v == null ? "" : v).trim() !== "").length >= Math.ceil(maxCols * 0.6));
      return body.length ? body.filter(row => String(row[c] == null ? "" : row[c]).trim() !== "").length / body.length : 0;
    });
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const filled = row.filter(v => String(v == null ? "" : v).trim() !== "").length;
      if (filled >= Math.ceil(maxCols * 0.6) && filled < maxCols) {
        const missing = [];
        row.forEach((v, c) => { if (String(v == null ? "" : v).trim() === "" && fillRatio[c] >= 0.9) missing.push(String(data[0][c])); });
        if (missing.length) blankFlags.push({ row: r + 1, missing });
      }
    }
    // Serial number column: flag a number that does not continue +1 from the
    // previous one (e.g. OCR read 11 as 1). Value is never changed.
    const textInNumberFlags = [];
    {
      for (let c = 0; c < maxCols; c++) {
        const vals = data.slice(1).map(r => String(r[c] == null ? "" : r[c]).trim()).filter(Boolean);
        if (vals.length < 3 || vals.filter(v => /^-?[\d.,]+$/.test(v)).length / vals.length < 0.7) continue;
        for (let r = 1; r < data.length; r++) {
          const v = String(data[r][c] == null ? "" : data[r][c]).trim();
          if (v && !/^-?[\d.,]+$/.test(v)) textInNumberFlags.push({ row: r + 1, col: String(data[0][c]), value: v });
        }
      }
    }
    const seqFlags = [];
    if (/^(sr|s\.?\s*no|serial|sl)/i.test(String(data[0][0] || "").trim())) {
      const serials = [];
      for (let r = 1; r < data.length; r++) {
        const raw = String(data[r][0] == null ? "" : data[r][0]).trim();
        if (/^\d+$/.test(raw)) serials.push({ row: r + 1, raw, n: Number(raw) });
      }
      let prev = null;
      for (let k = 0; k < serials.length; k++) {
        const cur = serials[k], next = serials[k + 1];
        if (prev !== null && cur.n !== prev + 1) {
          // One bad reading (next number continues the sequence): flag only this row.
          if (next && next.n === prev + 2) {
            // Both neighbours agree (prev, prev+2), so this is an OCR misread:
            // correct it and keep a visible note.
            seqFlags.push({ row: cur.row, value: cur.raw, expected: prev + 1, corrected: true });
            data[cur.row - 1][0] = String(prev + 1);
            prev = prev + 1;
            continue;
          }
          seqFlags.push({ row: cur.row, value: cur.raw, expected: prev + 1 });
        }
        prev = cur.n;
      }
    }
    state.suspect = blankFlags.reduce((a, f) => a + f.missing.length, 0) + textInNumberFlags.length;
    state.cellsTotal = Math.max(1, (data.length - 1) * maxCols);
    if (blankFlags.length || seqFlags.length || textInNumberFlags.length) {
      data[0] = [...data[0], "Check"];
      for (let r = 1; r < data.length; r++) {
        const f = blankFlags.find(x => x.row === r + 1);
        const q = seqFlags.find(x => x.row === r + 1);
        const notes = [];
        textInNumberFlags.filter(x => x.row === r + 1).forEach(x => notes.push("Not a number: " + x.col + " = " + x.value));
        if (f) notes.push("Blank: " + f.missing.join(", "));
        if (q) notes.push(q.corrected
          ? "Serial corrected " + q.value + " -> " + q.expected + " (sequence)"
          : "Serial " + q.value + " (expected " + q.expected + ")");
        data[r] = [...data[r], notes.join("; ")];
      }
    }
    const outCols = data[0].length;
    const toNumberIfSafe = v => {
      if (typeof v !== "string") return v;
      const t = v.trim().replace(/^(-?\d{1,3})((?:,\d{3})+)(\.\d+)?$/, (m, a, b, c) => a + b.replace(/,/g, "") + (c || ""));
      if (/^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(t)) return Number(t);
      return v;
    };
    for (let r = 1; r < data.length; r++) data[r] = data[r].map(toNumberIfSafe);
    const ws=XLSX.utils.aoa_to_sheet(data);
    ws["!cols"]=Array.from({length:outCols},()=>({wch:18}));
    ws["!freeze"]={xSplit:0,ySplit:1};
    ws["!autofilter"]={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:data.length-1,c:outCols-1}})};
    // Apply only verified, non-overlapping merge ranges to the actual data sheet.
    if (excelMergeRanges.length) {
      const accepted = [];
      for (const candidate of excelMergeRanges) {
        const overlaps = accepted.some(existing =>
          !(candidate.e.r < existing.s.r || candidate.s.r > existing.e.r ||
            candidate.e.c < existing.s.c || candidate.s.c > existing.e.c)
        );
        if (!overlaps) accepted.push(candidate);
      }
      if (accepted.length) ws["!merges"] = accepted;
    }
    XLSX.utils.book_append_sheet(wb,ws,"PDF Data");

    const reviewRows=[["Row","Column","Extracted value","Reason"],...review.map(x=>[x.row,x.column,x.value,x.reason]),
      ...blankFlags.flatMap(f=>f.missing.map(m=>[f.row,m,"","Blank cell in a filled row; check source PDF"])),
      ...textInNumberFlags.map(x=>[x.row,x.col,x.value,"Text found in a numeric column; check source PDF"]),
      ...seqFlags.map(q=>[q.row,"Serial No.",q.value,(q.corrected ? "OCR read "+q.value+"; corrected to "+q.expected+" because the neighbouring serials confirm it"
        : "Serial number does not continue the sequence (expected "+q.expected+"); check source PDF")])];
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(reviewRows),"OCR Review");

    // Diagnostic audit: every recognized word is recorded with its (X,Y) cell.
    // This lets us see whether an empty/wrong Excel cell came from OCR or mapping.
    // The audit sheet is capped so very large PDFs still export quickly.
    const cellMap = [["Page","OCR text","Cell address (X,Y)","X center (px)","Y center (px)","X left","X right","Y top","Y bottom"], ...cellMapRows.slice(0, 5000)];
    const cellMapSheet = XLSX.utils.aoa_to_sheet(cellMap);
    cellMapSheet["!cols"] = [{wch:9},{wch:28},{wch:20},{wch:14},{wch:14},{wch:12},{wch:12},{wch:12},{wch:12}];
    cellMapSheet["!autofilter"] = {ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:cellMap.length-1,c:8}})};
    cellMapSheet["!freeze"] = {xSplit:0,ySplit:1};
    XLSX.utils.book_append_sheet(wb,cellMapSheet,"Cell Map");

    const mergedRows = [["Page","Merge ID","Start X","End X","Start Y","End Y","Colspan","Rowspan","Anchor Cell (X,Y)","Text","Detection evidence"], ...mergedCellRows];
    const mergedSheet = XLSX.utils.aoa_to_sheet(mergedRows);
    mergedSheet["!cols"] = [{wch:9},{wch:12},{wch:10},{wch:10},{wch:10},{wch:10},{wch:10},{wch:10},{wch:20},{wch:36},{wch:54}];
    if (mergedRows.length > 1) {
      mergedSheet["!autofilter"] = {ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:mergedRows.length-1,c:10}})};
      mergedSheet["!freeze"] = {xSplit:0,ySplit:1};
    }
    XLSX.utils.book_append_sheet(wb,mergedSheet,"Merged Cells");

    const serialRecoverySheet = XLSX.utils.aoa_to_sheet([
      ["Page","Matrix Row","Column","Original value","Recovered value","Recovery method"],
      ...serialRecoveryRows
    ]);
    serialRecoverySheet["!cols"] = [{wch:9},{wch:12},{wch:10},{wch:18},{wch:18},{wch:36}];
    if (serialRecoveryRows.length) {
      serialRecoverySheet["!autofilter"] = {ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:serialRecoveryRows.length,c:5}})};
      serialRecoverySheet["!freeze"] = {xSplit:0,ySplit:1};
    }
    XLSX.utils.book_append_sheet(wb,serialRecoverySheet,"Serial Recovery");

    const cellRecoverySheet = XLSX.utils.aoa_to_sheet([
      ['Page','Cell address (X,Y)','Original value','Recovered value','Recovery method','Average confidence'],
      ...cellRecoveryRows
    ]);
    cellRecoverySheet['!cols'] = [{wch:9},{wch:20},{wch:22},{wch:34},{wch:32},{wch:20}];
    if (cellRecoveryRows.length) {
      cellRecoverySheet['!autofilter'] = {ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:cellRecoveryRows.length,c:5}})};
      cellRecoverySheet['!freeze'] = {xSplit:0,ySplit:1};
    }
    XLSX.utils.book_append_sheet(wb,cellRecoverySheet,'Cell Recovery');

    const summaryRows=[["Metric","Value"],...Object.entries(summary)];
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(summaryRows),"OCR Summary");
    return wb;
  }

  async function runConversion() {
    if(!state.file || state.busy) return;
    if(!window.pdfjsLib || !window.Tesseract || !window.XLSX) {
      alert("A required library did not load. Check internet connection and reload this page."); return;
    }
    state.busy=true; state.cancelRequested=false; state.activeWorker=null; state.pdfLoadingTask=null;
    // Rejects the moment Cancel is pressed. Page work is raced against it, because a
    // terminated OCR worker never answers and would otherwise leave the app waiting forever.
    const cancelSignal = new Promise((_, reject) => {
      state.cancelReject = () => {
        const e = new Error("TASK_CANCELLED"); e.code = "TASK_CANCELLED"; reject(e);
      };
    });
    cancelSignal.catch(() => {});
    els.start.disabled=true; cancelButton.style.display="inline-block"; cancelButton.disabled=false; cancelButton.textContent="Cancel Processing";
    els.download.disabled=true;
    state.usedOcr=false; state.warnAck=false; hideQualityWarning();
    resetResults();
    try {
      status("Opening PDF…"); log("Loading PDF document.");
      const bytes=await state.file.arrayBuffer();
      checkCancelled();
      state.pdfLoadingTask=pdfjsLib.getDocument({data:bytes});
      const pdf=await Promise.race([state.pdfLoadingTask.promise, cancelSignal]);
      checkCancelled();
      state.pages=pdf.numPages;
      log(`PDF opened: ${pdf.numPages} page(s).`);
      // OCR worker is created lazily: text-based PDFs never need it, so they
      // skip the slow Tesseract download/startup completely.
      const getWorker=async()=>{
        checkCancelled();
        if(state.activeWorker) return state.activeWorker;
        status("Scanned page found. Starting OCR…");
        const w=await Tesseract.createWorker(els.lang.value, 1, {
          logger:m=>{
            if(m.status==="recognizing text") {
              const pct=Math.round((m.progress||0)*100);
              els.status.textContent=`OCR recognition running… ${pct}%`;
            }
          }
        });
        state.activeWorker=w;
        checkCancelled();
        await w.setParameters({
          preserve_interword_spaces:"1",
          tessedit_pageseg_mode:"6"
        });
        checkCancelled();
        return w;
      };
      const allRows=[];
      const pageMatrices=[];
      const cellMapRows=[];
      const mergedCellRows=[];
      const excelMergeRanges=[];
      const serialRecoveryRows=[];
      const cellRecoveryRows=[];
      let totalCellRecovered=0;
      let totalWords=0, maxCols=0, totalSerialRecovered=0, totalSerialSequenceRecovered=0;
      const scale=Number(els.scale.value);
      let sharedColumnTemplate = null;
      for(let p=1;p<=pdf.numPages;p++) {
        checkCancelled();
        status(`Processing page ${p} of ${pdf.numPages}…`);
        log(`Page ${p}: rendering and detecting grid/cells.`);
        const pagePromise=processPage(pdf,p,getWorker,scale,sharedColumnTemplate);
        pagePromise.catch(()=>{}); // an abandoned page must not raise errors after Cancel
        const result=await Promise.race([pagePromise, cancelSignal]);
        checkCancelled();
        if (!sharedColumnTemplate && result.columnTemplate) sharedColumnTemplate = result.columnTemplate;
        totalWords+=result.words; maxCols=Math.max(maxCols,result.cols);
        totalSerialRecovered += result.serialRecovered || 0;
        totalSerialSequenceRecovered += result.serialSequenceRecovered || 0;
        if (result.serialRecoveryAudit?.length) serialRecoveryRows.push(...result.serialRecoveryAudit);
        if (result.cellRecoveryAudit?.length) cellRecoveryRows.push(...result.cellRecoveryAudit);
        totalCellRecovered += result.cellRecoveryCount || 0;
        // Preserve word-to-cell assignments for a transparent audit trail.
        // processPage attaches the address to each word while building its matrix.
        // The detailed rows are returned separately below in a follow-up-safe shape.
        if (result.cellMapRows) cellMapRows.push(...result.cellMapRows);
        const pageOutputStart = allRows.length;
        const isRepeatedRegisterHeader = row => {
          const text = row.map(v => String(v || '')).join(' ').toLowerCase();
          return /\bsr\b/.test(text) && /invoice/.test(text) && /date/.test(text) && /customer/.test(text);
        };
        // Keep the first page's header once in PDF Data; repeated page headers
        // remain in per-page matrix tensors for traceability but are not records.
        const rowKey = r => r.map(v => String(v || '').toLowerCase().replace(/[^\p{L}\p{N}]/gu, '')).join('|');
        const firstRowKey = allRows.length ? rowKey(allRows[0]) : null;
        // A later page's header may be read slightly differently (e.g. two headers in
        // one cell). Treat a row as a repeated header when most of its words
        // appear in the first row and it does not start with a number.
        const tokenSet = r => new Set(r.join(' ').toLowerCase().split(/[^\p{L}\p{N}]+/u).filter(Boolean));
        const firstTokens = allRows.length ? tokenSet(allRows[0]) : null;
        const looksLikeFirstRow = row => {
          if (!firstTokens) return false;
          const t = [...tokenSet(row)];
          if (t.length < 3 || /^\d/.test(String(row[0] || '').trim())) return false;
          return t.filter(x => firstTokens.has(x)).length / t.length >= 0.7;
        };
        const pageRows = result.rows
          .map((row, index) => ({ row: [...row], matrixIndex: result.nonEmptyRowIndices?.[index] ?? index }))
          .filter(item => p === 1 || result.cols < 2 || !(isRepeatedRegisterHeader(item.row) || (firstRowKey && rowKey(item.row) === firstRowKey) || looksLikeFirstRow(item.row)));
        const outputRows = pageRows.map(item => item.row);
        const rowIndexToOutput = new Map(
          pageRows.map((item, outputIndex) => [item.matrixIndex, outputIndex])
        );
        if (result.mergedCells) result.mergedCells.forEach((merge,index) => {
          mergedCellRows.push([
            p, index + 1, merge.startX, merge.endX, merge.startY, merge.endY,
            merge.colspan, merge.rowspan, `X${merge.anchorX},Y${merge.anchorY}`,
            merge.text, merge.evidence
          ]);

          // A matrix merge is exportable only when every covered matrix row
          // survives the existing non-empty-row flattening without a gap.
          const coveredOutputRows = [];
          for (let matrixRow = merge.startY - 1; matrixRow <= merge.endY - 1; matrixRow++) {
            if (!rowIndexToOutput.has(matrixRow)) return;
            coveredOutputRows.push(rowIndexToOutput.get(matrixRow));
          }
          if (!coveredOutputRows.length ||
              coveredOutputRows.some((value, i) => i > 0 && value !== coveredOutputRows[i - 1] + 1)) return;

          const startCol = merge.startX - 1;
          const endCol = merge.endX - 1;
          if (startCol < 0 || endCol >= result.cols || endCol <= startCol) return;

          const anchorOutputRow = coveredOutputRows[0];
          const mergedText = (merge.text || "").trim();
          if (mergedText) outputRows[anchorOutputRow][startCol] = mergedText;
          for (const outputRow of coveredOutputRows) {
            for (let col = startCol; col <= endCol; col++) {
              if (outputRow === anchorOutputRow && col === startCol) continue;
              outputRows[outputRow][col] = "";
            }
          }
          excelMergeRanges.push({
            s: { r: 1 + pageOutputStart + coveredOutputRows[0], c: startCol },
            e: { r: 1 + pageOutputStart + coveredOutputRows[coveredOutputRows.length - 1], c: endCol }
          });
        });
        allRows.push(...outputRows);
        pageMatrices.push({
          pageNumber:p,
          tables:[{
            tableNumber:1,
            values:result.matrixValues || [],
            rowCount:result.matrixRows,
            columnCount:result.matrixCols
          }]
        });
        progress(p/pdf.numPages*100,p,pdf.numPages);
        log(`Page ${p}: 2D=${result.matrixRows}x${result.matrixCols}; 3D page tensor=[page ${p}][row][column]; 4D page tensor=[page ${p}][table 1][row][column]; populated cells=${result.populatedCells}; words=${result.words}; second-pass cells recovered=${result.cellRecoveryCount || 0}; serial OCR recovered=${result.serialRecovered || 0}; serial sequence recovered=${result.serialSequenceRecovered || 0}; grid X=${result.gridX}, Y=${result.gridY}; text rows=${result.detectedTextRows}; columns=${result.columnSource}.`);
      }
      checkCancelled();
      if(state.activeWorker){ await state.activeWorker.terminate(); state.activeWorker=null; }
      // Remove page-wise "Total" rows that sit in the middle of a multi-page table.
      // The final row of the table is kept, so a real grand total is not lost.
      for (let i = allRows.length - 2; maxCols >= 3 && i > 0; i--) {
        const row = allRows[i];
        const filled = row.filter(v => String(v == null ? "" : v).trim() !== "").length;
        const text = row.join(" ");
        if (filled <= 3 && /\b(?:sub\s*)?total\b/i.test(text) && !/\d{4}-\d{2}/.test(text)) allRows.splice(i, 1);
      }
      const review=numericReviewFlags(allRows);
      const populated=allRows.reduce((n,row)=>n+row.filter(Boolean).length,0);
      const tensor3D=build3DTensor(pageMatrices);
      const tensor4D=build4DTensor(pageMatrices);
      const tensorShape=getTensorShape4D(tensor4D);
      const summary={
        "Pages processed":pdf.numPages,
        "Rows detected":allRows.length,
        "Maximum columns detected":maxCols,
        "2D representation":"Row × Column cell matrix",
        "3D representation":"Page × Row × Column tensor",
        "3D page count":tensor3D.length,
        "4D representation":"Page × Table × Row × Column tensor",
        "4D page count":tensorShape.pages,
        "Tables detected per page":JSON.stringify(tensorShape.tablesPerPage),
        "Rows per table":JSON.stringify(tensorShape.rowsPerTable),
        "Columns per table":JSON.stringify(tensorShape.columnsPerTable),
        "OCR/native words mapped":totalWords,
        "Populated cells":populated,
        "Cells recovered by independent cell-crop OCR":totalCellRecovered,
        "Serial-number cells recovered by targeted OCR":totalSerialRecovered,
        "Serial-number cells recovered by validated sequence":totalSerialSequenceRecovered,
        "Review flags":review.length,
        "Merged regions detected":mergedCellRows.length,
        "Actual Excel merge ranges applied":excelMergeRanges.length,
        "Merge safety policy":"No merge is inferred from text/header boundaries alone; raster grid evidence is required.",
        "Recognition policy":"A-Z, a-z and 0-9; uncertain O/0 values are not auto-corrected.",
        "Detector policy":"Dynamic geometry-based row, column and cell mapping; no fixed row/column count."
      };
      state.rows=allRows;
      state.pageMatrices=pageMatrices;
      state.tensor3D=tensor3D;
      state.tensor4D=tensor4D;
      state.workbook=createWorkbook(allRows,review,summary,cellMapRows,mergedCellRows,excelMergeRanges,serialRecoveryRows,cellRecoveryRows);
      renderPreview(allRows);
      setStats({pages:pdf.numPages,rows:allRows.length,cols:maxCols,cells:populated,words:totalWords,review:review.length});
      els.download.disabled=false;
      if(qualityLooksBad()){ els.download.disabled=true; showQualityWarning(); }
      log(`Quality check: doubtful cells=${state.suspect} of ${state.cellsTotal}; OCR used=${state.usedOcr}.`);
      status("Conversion finished. Review the detected cells before relying on the workbook.","COMPLETE");
      progress(100,pdf.numPages,pdf.numPages);
      log(`Completed. Rows=${allRows.length}; columns(max)=${maxCols}; populated cells=${populated}; merged regions=${mergedCellRows.length}; Excel merge ranges applied=${excelMergeRanges.length}; review flags=${review.length}.`);
      log("Recovery policy: independent cell-crop OCR fills blank cells only above confidence thresholds; uncertain cells remain blank for review. Recovered cells are audited in Cell Recovery. Serial-number recovery remains separately audited. Merge detection remains conservative when the PDF has no reliable vertical ruling-line evidence.");
    } catch(err) {
      if (state.cancelRequested || err?.code === "TASK_CANCELLED" || err?.message === "TASK_CANCELLED") {
        state.workbook=null; state.rows=[]; els.download.disabled=true;
        status("Processing cancelled. No incomplete Excel file was created.","CANCELLED");
        log("Cancelled. Partial results discarded; no Excel download is available.");
      } else {
        console.error("PDF-to-Excel conversion failure:", err);
        status("Conversion stopped due to an error.","ERROR");
        const errorMessage = err && err.message ? err.message : String(err);
        const errorStack = err && err.stack ? err.stack : "Stack trace unavailable";
        log(`ERROR: ${errorMessage}`);
        log(`ERROR LOCATION: ${errorStack}`);
        alert(`Conversion error: ${errorMessage}`);
      }
    } finally {
      if (state.activeWorker) {
        try { await state.activeWorker.terminate(); } catch (e) { /* worker already terminated */ }
      }
      state.activeWorker=null;
      if (state.pdfLoadingTask) {
        try { await state.pdfLoadingTask.destroy(); } catch (e) { /* PDF task already closed */ }
      }
      state.pdfLoadingTask=null;
      state.cancelReject=null;
      state.busy=false; state.cancelRequested=false;
      els.start.disabled=!state.file; cancelButton.disabled=true; cancelButton.textContent="Cancel Processing"; cancelButton.style.display="none";
    }
  }

  els.start.addEventListener("click",runConversion);
  // Styled export: black thin borders on every cell, bold header, frozen header
  // row, filters, sensible widths, and yellow rows for cells needing a check.
  async function writeStyledWorkbook(wb, fileName) {
    const ej = new ExcelJS.Workbook();
    ej.creator = "My PDF Tools";
    const black = { style: "thin", color: { argb: "FF000000" } };
    const border = { top: black, left: black, bottom: black, right: black };
    for (const name of wb.SheetNames) {
      const src = wb.Sheets[name];
      const aoa = XLSX.utils.sheet_to_json(src, { header: 1, defval: "", raw: true });
      const sheet = ej.addWorksheet(name.slice(0, 31), { views: [{ state: "frozen", ySplit: 1 }] });
      if (!aoa.length) continue;
      const colCount = Math.max(1, ...aoa.map(r => r.length));
      const lastHeader = String(aoa[0][colCount - 1] || "");
      const hasCheck = lastHeader === "Check";
      aoa.forEach((rowValues, ri) => {
        const row = sheet.addRow(Array.from({ length: colCount }, (_, c) => rowValues[c] === undefined ? "" : rowValues[c]));
        const flagged = hasCheck && ri > 0 && String(rowValues[colCount - 1] || "").trim() !== "";
        for (let c = 1; c <= colCount; c++) {
          const cell = row.getCell(c);
          cell.border = border;
          cell.alignment = { vertical: "middle", wrapText: true,
            horizontal: ri === 0 ? "center" : (typeof cell.value === "number" ? "right" : "left") };
          if (ri === 0) {
            cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
          } else if (flagged) {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
          }
        }
        if (ri === 0) row.height = 24;
      });
      sheet.columns = Array.from({ length: colCount }, (_, c) => {
        let max = 8;
        for (let r = 0; r < Math.min(aoa.length, 500); r++) max = Math.max(max, String(aoa[r][c] == null ? "" : aoa[r][c]).length);
        return { width: Math.min(Math.max(max + 3, 10), 40) };
      });
      sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: aoa.length, column: colCount } };
      (src["!merges"] || []).forEach(m => {
        try { sheet.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1); } catch (e) { /* skip overlapping merge */ }
      });
    }
    const buffer = await ej.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = fileName;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }

  // Quality warning: shown when a photo/scan gave many doubtful cells.
  function hideQualityWarning(){ const b=document.getElementById("engine_warnBox"); if(b) b.remove(); }
  function qualityLooksBad(){
    return state.usedOcr && state.suspect >= 5 && (state.suspect / state.cellsTotal) >= 0.01;
  }
  function showQualityWarning(){
    hideQualityWarning();
    const box=document.createElement("div");
    box.id="engine_warnBox";
    box.style.cssText="margin:12px 0;padding:14px 16px;border-radius:12px;border:1px solid #ef4444;background:rgba(239,68,68,.12);color:#fecaca;font-size:14px;line-height:1.5";
    box.innerHTML='<b style="color:#fca5a5">⚠ This file is not clear enough</b><br>The Excel would contain wrong or missing values, so the download is blocked. <b>Please use the original data (a PDF with selectable text) for a correct result.</b><div style="margin-top:10px;display:flex;gap:8px;flex-wrap:wrap"></div>';
    const row=box.lastChild;
    const mk=(t,fn,primary)=>{const x=document.createElement("button");x.type="button";x.textContent=t;x.style.cssText="padding:8px 14px;border-radius:8px;border:1px solid #ef4444;cursor:pointer;font-size:14px;"+(primary?"background:#ef4444;color:#fff":"background:transparent;color:#fecaca");x.addEventListener("click",fn);row.appendChild(x);};
    mk("Cancel",()=>{hideQualityWarning();},true);
    els.download.parentNode.insertBefore(box,els.download);
    box.scrollIntoView({block:"nearest"});
  }

  els.download.addEventListener("click",async()=>{
    if(!state.workbook) return;
    if(qualityLooksBad()){ showQualityWarning(); return; }
    const base=(state.file?.name||"PDF").replace(/\.pdf$/i,"");
    const fileName=`${base}_NewEngine.xlsx`;
    try {
      if(window.ExcelJS && ExcelJS.Workbook) await writeStyledWorkbook(state.workbook,fileName);
      else XLSX.writeFile(state.workbook,fileName);
    } catch(err) {
      console.error("Styled export failed, using plain export:",err);
      XLSX.writeFile(state.workbook,fileName);
    }
  });
})();
