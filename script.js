/* ==========================================================
   JPG to Word Converter — main script
   Tools: JPG → Word, PNG → Word, Word → PNG, Word → JPG
   Everything runs in the browser. No server needed.
   ========================================================== */
(() => {
  "use strict";

  const MAX_FILES = 20;

  // ---------- Tools ----------
  const TOOLS = {
    jpg2word: { kind: "img2word", type: "JPG", accept: ".jpg,.jpeg,image/jpeg", test: (f) => /\.jpe?g$/i.test(f.name) || f.type === "image/jpeg" },
    png2word: { kind: "img2word", type: "PNG", accept: ".png,image/png", test: (f) => /\.png$/i.test(f.name) || f.type === "image/png" },
    word2png: { kind: "word2img", type: "Word (.docx)", format: "png", accept: ".docx", test: (f) => /\.docx$/i.test(f.name) },
    word2jpg: { kind: "word2img", type: "Word (.docx)", format: "jpg", accept: ".docx", test: (f) => /\.docx$/i.test(f.name) },
  };

  // ---------- DOM ----------
  const $ = (id) => document.getElementById(id);
  const els = {
    langSelect: $("langSelect"),
    title: $("toolTitle"),
    desc: $("toolDesc"),
    step1: $("step1"),
    dzHint: $("dzHint"),
    input: $("fileInput"),
    dropzone: $("dropzone"),
    dzEmpty: $("dzEmpty"),
    grid: $("fileGrid"),
    selectBtn: $("selectBtn"),
    clearBtn: $("clearBtn"),
    convertBtn: $("convertBtn"),
    convertLabel: $("convertLabel"),
    saveAllBtn: $("saveAllBtn"),
    qualityRow: $("qualityRow"),
    quality: $("quality"),
    qualityVal: $("qualityVal"),
    stage: $("renderStage"),
    toast: $("toast"),
  };

  let currentTool = "jpg2word";
  let currentLang = "en";
  let items = [];   // input files: { id, file, card, statusEl, barEl, status, done }
  let outputs = []; // converted files: { name, blob }
  let busy = false;
  let uid = 0;

  // ==========================================================
  // LANGUAGE (website translation)
  // ==========================================================
  function t(key, vars) {
    const pack = window.I18N[currentLang] || window.I18N.en;
    let s = pack[key] != null ? pack[key] : window.I18N.en[key] != null ? window.I18N.en[key] : key;
    if (vars) s = s.replace(/\{(\w+)\}/g, (m, k) => (vars[k] != null ? vars[k] : m));
    return s;
  }

  function applyLang(lang) {
    if (!window.I18N[lang]) lang = "en";
    currentLang = lang;
    const pack = window.I18N[lang];
    document.documentElement.lang = lang;
    document.documentElement.dir = pack._dir || "ltr";
    els.langSelect.value = lang;
    document.querySelectorAll("[data-i18n]").forEach((el) => (el.textContent = t(el.dataset.i18n)));
    document.querySelectorAll("[data-i18n-html]").forEach((el) => (el.innerHTML = t(el.dataset.i18nHtml)));
    updateToolTexts();
    items.forEach(renderStatus);
    document.querySelectorAll(".fcard-save").forEach((b) => (b.textContent = t("btn_save")));
    if (busy) els.convertLabel.textContent = t("btn_converting");
    document.querySelectorAll("a[data-page]").forEach((a) => {
      a.href = a.dataset.page + (lang === "en" ? "" : "?lang=" + lang);
    });
    try { localStorage.setItem("j2w_lang", lang); } catch (e) {}
  }

  function updateToolTexts() {
    const tool = TOOLS[currentTool];
    els.title.textContent = t("title_" + currentTool);
    els.desc.textContent = t("desc_" + currentTool);
    els.step1.innerHTML = t("step1_html", { type: tool.type });
    els.dzHint.textContent = t("drop_hint", { type: tool.type });
    document.title = t("title_" + currentTool) + " | JPG to Word Converter";
  }

  els.langSelect.addEventListener("change", () => applyLang(els.langSelect.value));

  // ==========================================================
  // HELPERS
  // ==========================================================
  const toast = (msg, ms = 3500) => {
    els.toast.textContent = msg;
    els.toast.classList.add("show");
    clearTimeout(toast._t);
    toast._t = setTimeout(() => els.toast.classList.remove("show"), ms);
  };
  const baseName = (n) => n.replace(/\.[^.]+$/, "").replace(/[\\/:*?"<>|]+/g, "_");
  const escapeHtml = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  function downloadBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  function loadImage(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => resolve({ url, width: img.naturalWidth, height: img.naturalHeight });
      img.onerror = () => reject(new Error("Could not read this image"));
      img.src = url;
    });
  }

  const canvasToBlob = (canvas, type, q) => new Promise((r) => canvas.toBlob(r, type, q));

  // ==========================================================
  // TOOL SWITCHING
  // ==========================================================
  function setTool(key) {
    if (!TOOLS[key]) key = "jpg2word";
    if (busy) return toast(t("toast_wait"));
    currentTool = key;
    const tool = TOOLS[key];
    els.input.accept = tool.accept;
    els.qualityRow.classList.toggle("hidden", tool.format !== "jpg");
    updateToolTexts();
    clearAll();
    if (tool.kind === "img2word" && window.Tesseract) getWorker().catch(() => {});
  }

  // ==========================================================
  // FILES
  // ==========================================================
  function addFiles(list) {
    const tool = TOOLS[currentTool];
    let skipped = 0, tooMany = false;
    [...list].forEach((file) => {
      if (!tool.test(file)) return skipped++;
      if (items.length >= MAX_FILES) return (tooMany = true);
      const id = ++uid;
      const card = document.createElement("div");
      card.className = "fcard";
      const isImg = tool.kind === "img2word";
      card.innerHTML = `
        <button class="fcard-remove" title="×" aria-label="Remove">×</button>
        <div class="fcard-thumb">${isImg ? `<img alt="">` : `<div class="doc-icon">W</div>`}</div>
        <div class="fcard-body">
          <div class="fcard-name" title="${escapeHtml(file.name)}">${escapeHtml(file.name)}</div>
          <div class="fcard-status"></div>
          <div class="bar"><i></i></div>
        </div>`;
      if (isImg) card.querySelector("img").src = URL.createObjectURL(file);
      const item = { id, file, card, statusEl: card.querySelector(".fcard-status"), barEl: card.querySelector(".bar i"), status: { key: "st_ready" }, done: false };
      card.querySelector(".fcard-remove").addEventListener("click", (e) => {
        e.stopPropagation();
        if (busy) return;
        items = items.filter((x) => x.id !== id);
        card.remove();
        refreshUI();
      });
      els.grid.appendChild(card);
      items.push(item);
      renderStatus(item);
    });
    if (skipped) toast(t("toast_skip", { n: skipped, type: tool.type }));
    else if (tooMany) toast(t("toast_max"));
    refreshUI();
  }

  // status = { key, vars, cls, pct, extra }
  function setStatus(item, key, vars, cls, pct, extra) {
    item.status = { key, vars, cls, extra };
    if (pct != null) item.barEl.style.width = Math.round(pct) + "%";
    renderStatus(item);
  }
  function renderStatus(item) {
    const s = item.status;
    item.statusEl.textContent = t(s.key, s.vars) + (s.extra || "");
    item.statusEl.className = "fcard-status " + (s.cls || "");
  }

  function refreshUI() {
    const has = els.grid.children.length > 0;
    els.dzEmpty.classList.toggle("hidden", has);
    els.dropzone.classList.toggle("has-files", has);
    const pending = items.some((i) => !i.done);
    els.convertBtn.disabled = busy || !pending;
    els.saveAllBtn.disabled = busy || outputs.length === 0;
    els.clearBtn.disabled = busy;
  }

  function clearAll() {
    if (busy) return;
    items = [];
    outputs = [];
    els.grid.innerHTML = "";
    els.input.value = "";
    refreshUI();
  }

  els.selectBtn.addEventListener("click", () => !busy && els.input.click());
  els.clearBtn.addEventListener("click", clearAll);
  els.dropzone.addEventListener("click", (e) => {
    if (!busy && !e.target.closest(".fcard")) els.input.click();
  });
  els.dropzone.addEventListener("keydown", (e) => {
    if ((e.key === "Enter" || e.key === " ") && !busy) { e.preventDefault(); els.input.click(); }
  });
  els.input.addEventListener("change", () => {
    addFiles(els.input.files);
    els.input.value = "";
  });
  ["dragenter", "dragover"].forEach((ev) =>
    els.dropzone.addEventListener(ev, (e) => { e.preventDefault(); els.dropzone.classList.add("drag"); })
  );
  ["dragleave", "drop"].forEach((ev) =>
    els.dropzone.addEventListener(ev, (e) => { e.preventDefault(); els.dropzone.classList.remove("drag"); })
  );
  els.dropzone.addEventListener("drop", (e) => !busy && addFiles(e.dataTransfer.files));
  document.addEventListener("paste", (e) => {
    if (busy || TOOLS[currentTool].kind !== "img2word") return;
    const files = [...((e.clipboardData && e.clipboardData.files) || [])];
    if (files.length) addFiles(files);
  });
  els.quality.addEventListener("input", () => (els.qualityVal.textContent = els.quality.value + "%"));

  function addSaveButton(card, blob, name) {
    outputs.push({ name, blob });
    const btn = document.createElement("button");
    btn.className = "fcard-save";
    btn.textContent = t("btn_save");
    btn.addEventListener("click", (e) => { e.stopPropagation(); downloadBlob(blob, name); });
    card.querySelector(".fcard-body").appendChild(btn);
  }

  els.saveAllBtn.addEventListener("click", async () => {
    if (!outputs.length) return;
    if (outputs.length === 1) return downloadBlob(outputs[0].blob, outputs[0].name);
    const zip = new JSZip();
    const used = {};
    outputs.forEach(({ name, blob }) => {
      let n = name;
      if (used[name]) { const dot = name.lastIndexOf("."); n = name.slice(0, dot) + "-" + ++used[name] + name.slice(dot); }
      else used[name] = 1;
      zip.file(n, blob);
    });
    downloadBlob(await zip.generateAsync({ type: "blob" }), currentTool.replace("2", "-to-") + ".zip");
  });

  // ==========================================================
  // IMAGE → WORD (OCR with automatic language detection)
  // ==========================================================
  let ocrProgressCb = null;
  // One OCR pass that reads English + Urdu (Urdu model also reads Arabic script).
  // No language detection step, so conversion is fast.
  const OCR_LANGS = "eng+urd";
  const RTL_LANGS = ["urd"];
  let workerPromise = null;

  function getWorker() {
    if (!workerPromise) {
      workerPromise = Tesseract.createWorker(OCR_LANGS, 1, {
        logger: (m) => ocrProgressCb && ocrProgressCb(m),
      }).catch((e) => { workerPromise = null; throw e; });
    }
    return workerPromise;
  }

  // Big phone photos are scaled down first: same text, much faster OCR
  async function prepareForOcr(file, width, height) {
    const MAX = 2400;
    if (Math.max(width, height) <= MAX) return file;
    const r = MAX / Math.max(width, height);
    const bmp = await createImageBitmap(file);
    const c = document.createElement("canvas");
    c.width = Math.round(width * r);
    c.height = Math.round(height * r);
    c.getContext("2d").drawImage(bmp, 0, 0, c.width, c.height);
    return c;
  }

  // Text keeps the language it already has; Urdu/Arabic text is written right-to-left
  function textDirectionLang(text) {
    const arabic = (text.match(/[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/g) || []).length;
    const latin = (text.match(/[A-Za-z]/g) || []).length;
    return arabic > latin ? "urd" : "eng";
  }

  // Decide whether the OCR result is "real text" or just noise from a photo
  function analyseOcr(data) {
    const words = (data.words || []).filter((w) => {
      const t = (w.text || "").trim();
      return w.confidence >= 60 && t.length >= 2 && /[\p{L}\p{N}]/u.test(t);
    });
    const avgConf = words.length ? words.reduce((s, w) => s + w.confidence, 0) / words.length : 0;
    const goodChars = words.reduce((s, w) => s + w.text.length, 0);
    const hasText = words.length >= 3 && goodChars >= 10 && avgConf >= 65;
    return { hasText, wordCount: words.length, avgConf };
  }

  // Turn OCR text into clean paragraphs (keeps line breaks inside each paragraph)
  function textToParagraphs(text) {
    return text
      .replace(/\r/g, "")
      .split(/\n\s*\n/)
      .map((p) => p.split("\n").map((l) => l.replace(/\s+$/g, "")).filter((l) => l.trim().length))
      .filter((p) => p.length);
  }

  function fitSize(w, h, maxW = 600, maxH = 820) {
    const r = Math.min(maxW / w, maxH / h, 1);
    return { width: Math.round(w * r), height: Math.round(h * r) };
  }

  // Build docx children for ONE image
  function buildImageChildren(D, entry, opts) {
    const children = [];
    const rtl = RTL_LANGS.includes(entry.lang);
    const font = rtl
      ? { ascii: "Calibri", hAnsi: "Calibri", cs: "Arial", eastAsia: "Calibri" }
      : { ascii: "Calibri", hAnsi: "Calibri", cs: "Nirmala UI", eastAsia: "Microsoft YaHei" };
    if (entry.useText) {
      entry.paragraphs.forEach((lines) => {
        const runs = [];
        lines.forEach((line, i) => {
          runs.push(new D.TextRun({ text: line, break: i > 0 ? 1 : 0, font, size: 24, sizeComplexScript: 28, rightToLeft: rtl }));
        });
        children.push(new D.Paragraph({ children: runs, bidirectional: rtl, alignment: rtl ? D.AlignmentType.RIGHT : D.AlignmentType.LEFT, spacing: { after: 200 } }));
      });
    }
    if (!entry.useText || opts.keepImage) {
      const size = fitSize(entry.width, entry.height);
      children.push(
        new D.Paragraph({
          alignment: D.AlignmentType.CENTER,
          spacing: { before: entry.useText ? 240 : 0 },
          children: [new D.ImageRun({ data: entry.buffer, transformation: size })],
        })
      );
    }
    return children;
  }

  async function makeDocx(sections) {
    const D = window.DocxWriter;
    const doc = new D.Document({
      creator: "ConvertKit",
      styles: { default: { document: { run: { font: "Calibri", size: 24 } } } },
      sections: sections.map((children) => ({
        properties: { page: { margin: { top: 1000, bottom: 1000, left: 1100, right: 1100 } } },
        children,
      })),
    });
    return D.Packer.toBlob(doc);
  }


  async function convertImage(item) {
    const { file } = item;
    setStatus(item, "st_reading", null, "", 5);
    const { width, height } = await loadImage(file);
    const buffer = await file.arrayBuffer();

    ocrProgressCb = (m) => {
      if (m.status === "recognizing text") setStatus(item, "st_reading", null, "", 10 + m.progress * 85, " " + Math.round(m.progress * 100) + "%");
      else if (/loading|initializ/i.test(m.status)) setStatus(item, "st_loading", null, "", 8);
    };
    const worker = await getWorker();
    const { data } = await worker.recognize(await prepareForOcr(file, width, height));
    ocrProgressCb = null;

    const a = analyseOcr(data);
    const text = (data.text || "").trim();
    const entry = { width, height, buffer, lang: textDirectionLang(text), useText: a.hasText, paragraphs: textToParagraphs(text) };

    setStatus(item, "st_creating", null, "", 97);
    const blob = await makeDocx([buildImageChildren(window.DocxWriter, entry, { keepImage: false })]);
    if (entry.useText) setStatus(item, "st_text", { n: a.wordCount }, "ok", 100);
    else setStatus(item, "st_notext", null, "ok", 100);
    // same name as the image, only the extension changes: photo.jpg → photo.docx
    addSaveButton(item.card, blob, baseName(file.name) + ".docx");
  }

  // ==========================================================
  // WORD → PNG / JPG
  // ==========================================================
  async function convertWord(item, format) {
    const { file } = item;
    setStatus(item, "st_opening", null, "", 10);
    els.stage.innerHTML = "";
    await window.DocxPreview.renderAsync(file, els.stage, null, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      experimental: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      useBase64URL: true,
    });
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    await Promise.all([...els.stage.querySelectorAll("img")].map((img) =>
      img.complete ? null : new Promise((r) => { img.onload = img.onerror = r; })));

    const pages = [...els.stage.querySelectorAll("section.docx")];
    if (!pages.length) throw new Error("No pages found");

    const mime = format === "png" ? "image/png" : "image/jpeg";
    const quality = (parseInt(els.quality.value, 10) || 90) / 100;
    const name = baseName(file.name);
    let after = item.card;

    for (let i = 0; i < pages.length; i++) {
      setStatus(item, "st_page", { i: i + 1, n: pages.length }, "", 15 + (80 * i) / pages.length);
      const canvas = await html2canvas(pages[i], { scale: 2, backgroundColor: "#ffffff", useCORS: true, logging: false });
      const blob = await canvasToBlob(canvas, mime, format === "jpg" ? quality : undefined);
      const outName = pages.length > 1 ? `${name}-${i + 1}.${format}` : `${name}.${format}`;

      // one result card per page, placed right after the source file
      const card = document.createElement("div");
      card.className = "fcard out";
      card.innerHTML = `
        <div class="fcard-thumb"><img alt=""></div>
        <div class="fcard-body">
          <div class="fcard-name" title="${escapeHtml(outName)}">${escapeHtml(outName)}</div>
        </div>`;
      card.querySelector("img").src = URL.createObjectURL(blob);
      addSaveButton(card, blob, outName);
      after.after(card);
      after = card;
    }
    els.stage.innerHTML = "";
    setStatus(item, "st_pages", { n: pages.length }, "ok", 100);
  }

  // ==========================================================
  // CONVERT BUTTON
  // ==========================================================
  els.convertBtn.addEventListener("click", async () => {
    if (busy) return;
    const tool = TOOLS[currentTool];
    const ready = tool.kind === "img2word"
      ? window.Tesseract && window.DocxWriter
      : window.DocxPreview && window.html2canvas && window.JSZip;
    if (!ready) return toast(t("toast_lib"));

    busy = true;
    els.convertLabel.textContent = t("btn_converting");
    refreshUI();
    let ok = 0;
    for (const item of items.filter((i) => !i.done)) {
      try {
        if (tool.kind === "img2word") await convertImage(item);
        else await convertWord(item, tool.format);
        ok++;
      } catch (err) {
        console.error(err);
        setStatus(item, "st_failed", null, "err", 100, ": " + (err && err.message ? err.message : err));
      }
      item.done = true;
    }
    busy = false;
    els.convertLabel.textContent = t("btn_convert");
    refreshUI();
    if (ok) toast(t("toast_done"));
  });

  // ==========================================================
  // START
  // ==========================================================
  $("year").textContent = new Date().getFullYear();
  let startLang = new URLSearchParams(location.search).get("lang") || "";
  if (!window.I18N[startLang]) startLang = "";
  if (!startLang) { try { startLang = localStorage.getItem("j2w_lang") || ""; } catch (e) {} }
  if (!startLang) {
    const nav = (navigator.language || "en").slice(0, 2);
    startLang = window.I18N[nav] ? nav : "en";
  }
  applyLang(startLang);
  setTool(document.body.dataset.tool);
})();
