/* global PDFLib, pdfjsLib, PizZip, docxtemplater */

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

const PROFILE_KEY = "tp_saved_profile_v1";
const REMEMBER_KEYS = new Set([
  "name",
  "full_name",
  "student_name",
  "roll_no",
  "roll_number",
  "reg_no",
  "section",
  "branch",
  "department",
  "semester",
  "email",
  "phone",
  "photo",
  "signature",
]);

const state = {
  templates: [],
  selectedTemplate: null,
  values: {}, // fieldId -> string or { dataUrl, mime, name }
  baseImage: null, // HTMLImageElement or HTMLCanvasElement for preview
  baseBytes: null, // ArrayBuffer of current template file
  baseHtml: "", // Raw HTML string for kind === "html"
  docxTags: [],
};

const els = {
  statusBanner: document.getElementById("statusBanner"),
  templateCountBadge: document.getElementById("templateCountBadge"),
  templateList: document.getElementById("templateList"),
  localDocxInput: document.getElementById("localDocxInput"),
  fillForm: document.getElementById("fillForm"),
  clearProfileBtn: document.getElementById("clearProfileBtn"),
  downloadBtn: document.getElementById("downloadBtn"),
  previewTypeBadge: document.getElementById("previewTypeBadge"),
  previewCanvas: document.getElementById("previewCanvas"),
  htmlPreviewFrame: document.getElementById("htmlPreviewFrame"),
  docxPreviewBox: document.getElementById("docxPreviewBox"),
};

function showBanner(msg, type = "info") {
  els.statusBanner.textContent = msg;
  els.statusBanner.className = `alert alert-${type}`;
  els.statusBanner.classList.remove("hidden");
}

function hideBanner() {
  els.statusBanner.classList.add("hidden");
}

function loadProfile() {
  try {
    return JSON.parse(localStorage.getItem(PROFILE_KEY) || "{}");
  } catch {
    return {};
  }
}

function saveProfileField(id, value) {
  const profile = loadProfile();
  if (typeof value === "string") {
    profile[id] = value;
  } else if (value && value.dataUrl && value.dataUrl.length < 350000) {
    profile[id] = value;
  }
  try {
    localStorage.setItem(PROFILE_KEY, JSON.stringify(profile));
  } catch {
    // Ignore quota errors
  }
}

function shouldRemember(field) {
  if (typeof field.remember === "boolean") return field.remember;
  return REMEMBER_KEYS.has(field.id.toLowerCase());
}

async function createBuiltInDemoPdfBytes() {
  const pdfDoc = await PDFLib.PDFDocument.create();
  const page = pdfDoc.addPage([595.28, 841.89]); // A4
  const font = await pdfDoc.embedFont(PDFLib.StandardFonts.Helvetica);
  const bold = await pdfDoc.embedFont(PDFLib.StandardFonts.HelveticaBold);

  const { width, height } = page.getSize();
  // Outer border
  page.drawRectangle({
    x: 36,
    y: 36,
    width: width - 72,
    height: height - 72,
    borderWidth: 2,
    borderColor: PDFLib.rgb(0.15, 0.25, 0.45),
  });

  page.drawText("DEPARTMENT OF COMPUTER SCIENCE", {
    x: 110,
    y: height - 95,
    size: 18,
    font: bold,
    color: PDFLib.rgb(0.1, 0.2, 0.4),
  });

  page.drawText("PROJECT SUBMISSION COVER SHEET", {
    x: 145,
    y: height - 125,
    size: 14,
    font: bold,
    color: PDFLib.rgb(0.25, 0.35, 0.5),
  });

  // Photo box
  page.drawRectangle({
    x: width - 155,
    y: height - 295,
    width: 95,
    height: 115,
    borderWidth: 1,
    borderColor: PDFLib.rgb(0.45, 0.5, 0.6),
  });
  page.drawText("PHOTO", {
    x: width - 125,
    y: height - 242,
    size: 10,
    font,
    color: PDFLib.rgb(0.55, 0.6, 0.65),
  });

  const rows = [
    ["Student Name:", 620],
    ["Roll Number:", 570],
    ["Section / Batch:", 520],
    ["Project Title:", 460],
    ["Guide Name:", 390],
    ["Submission Date:", 340],
  ];

  for (const [label, y] of rows) {
    page.drawText(label, {
      x: 65,
      y,
      size: 12,
      font: bold,
      color: PDFLib.rgb(0.15, 0.15, 0.2),
    });
    page.drawLine({
      start: { x: 185, y: y - 4 },
      end: { x: 420, y: y - 4 },
      thickness: 1,
      color: PDFLib.rgb(0.75, 0.78, 0.85),
    });
  }

  page.drawText("Student Signature", {
    x: 75,
    y: 110,
    size: 11,
    font,
    color: PDFLib.rgb(0.3, 0.35, 0.45),
  });
  page.drawLine({
    start: { x: 65, y: 128 },
    end: { x: 215, y: 128 },
    thickness: 1,
    color: PDFLib.rgb(0.5, 0.55, 0.6),
  });

  return pdfDoc.save();
}

function getBuiltInDemoTemplate() {
  return {
    id: "demo-lab-cover",
    title: "Project Cover Sheet (Demo PDF)",
    subtitle: "Includes text fields + Photo + Signature",
    kind: "pdf",
    builtInDemo: true,
    fields: [
      { id: "name", label: "Student Name", type: "text", page: 1, x: 0.32, y: 0.245, w: 0.38, h: 0.03, fontSize: 13, remember: true },
      { id: "roll_no", label: "Roll Number", type: "text", page: 1, x: 0.32, y: 0.305, w: 0.38, h: 0.03, fontSize: 13, remember: true },
      { id: "section", label: "Section / Batch", type: "text", page: 1, x: 0.32, y: 0.364, w: 0.38, h: 0.03, fontSize: 13, remember: true },
      { id: "project_title", label: "Project Title", type: "text", page: 1, x: 0.32, y: 0.435, w: 0.55, h: 0.03, fontSize: 13, remember: false },
      { id: "guide_name", label: "Guide Name", type: "text", page: 1, x: 0.32, y: 0.518, w: 0.38, h: 0.03, fontSize: 13, remember: false },
      { id: "date", label: "Submission Date", type: "date", page: 1, x: 0.32, y: 0.578, w: 0.38, h: 0.03, fontSize: 13, remember: false },
      { id: "photo", label: "Passport Photo", type: "image", page: 1, x: 0.742, y: 0.215, w: 0.155, h: 0.132, remember: true },
      { id: "signature", label: "Signature (PNG/JPG)", type: "image", page: 1, x: 0.12, y: 0.79, w: 0.24, h: 0.055, remember: true },
    ],
  };
}

async function loadTemplatesIndex() {
  const list = [];
  try {
    const res = await fetch("templates/index.json", { cache: "no-store" });
    if (res.ok) {
      const data = await res.json();
      if (Array.isArray(data.templates)) {
        list.push(...data.templates);
      }
    }
  } catch {
    // Expected when opened via file:// without a local server
  }
  if (!list.some((t) => t.id === "demo-lab-cover")) {
    list.push(getBuiltInDemoTemplate());
  }
  state.templates = list;
  els.templateCountBadge.textContent = `${list.length} available`;
  renderTemplateList();
  if (list.length > 0) {
    selectTemplate(list[0]);
  }
}

function renderTemplateList() {
  els.templateList.innerHTML = "";
  for (const tpl of state.templates) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `template-card ${state.selectedTemplate?.id === tpl.id ? "selected" : ""}`;
    btn.innerHTML = `
      <div class="template-card-title">${escapeHtml(tpl.title)}</div>
      <div class="template-card-meta">
        <span>${escapeHtml(tpl.subtitle || `${tpl.fields?.length || 0} fields`)}</span>
        <span class="badge">${escapeHtml((tpl.kind || "pdf").toUpperCase())}</span>
      </div>
    `;
    btn.addEventListener("click", () => selectTemplate(tpl));
    els.templateList.appendChild(btn);
  }
}

async function selectTemplate(tpl) {
  hideBanner();
  state.selectedTemplate = tpl;
  renderTemplateList();

  const profile = loadProfile();
  state.values = {};
  for (const f of tpl.fields || []) {
    if (shouldRemember(f) && profile[f.id]) {
      state.values[f.id] = profile[f.id];
    } else if (f.type === "date") {
      state.values[f.id] = new Date().toISOString().slice(0, 10);
    } else {
      state.values[f.id] = f.defaultValue || "";
    }
  }

  try {
    if (tpl.builtInDemo) {
      const bytes = await createBuiltInDemoPdfBytes();
      state.baseBytes = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    } else if (tpl.localBytes) {
      state.baseBytes = tpl.localBytes;
    } else if (tpl.file) {
      const res = await fetch(`templates/${tpl.file}`);
      if (!res.ok) throw new Error(`Could not load templates/${tpl.file}`);
      state.baseBytes = await res.arrayBuffer();
    }

    if (tpl.kind === "pdf") {
      await preparePdfPreview(state.baseBytes);
    } else if (tpl.kind === "image") {
      await prepareImagePreview(state.baseBytes, tpl.mime || "image/jpeg");
    } else if (tpl.kind === "html") {
      state.baseImage = null;
      state.baseHtml = new TextDecoder().decode(state.baseBytes);
    } else if (tpl.kind === "docx") {
      state.baseImage = null;
    }

    els.downloadBtn.textContent =
      tpl.kind === "html" ? "Save / Print A4 PDF" : "Download Filled File";
    renderForm();
    renderPreview();
    els.downloadBtn.disabled = false;
  } catch (err) {
    showBanner(`Failed to load template: ${err.message}`, "error");
    els.downloadBtn.disabled = true;
  }
}

async function preparePdfPreview(arrayBuffer) {
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer.slice(0) }).promise;
  const page = await pdf.getPage(1);
  const viewport = page.getViewport({ scale: 1.6 });
  const canvas = document.createElement("canvas");
  canvas.width = viewport.width;
  canvas.height = viewport.height;
  await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
  state.baseImage = canvas;
}

async function prepareImagePreview(arrayBuffer, mime) {
  const blob = new Blob([arrayBuffer], { type: mime });
  const url = URL.createObjectURL(blob);
  const img = new Image();
  await new Promise((resolve, reject) => {
    img.onload = resolve;
    img.onerror = reject;
    img.src = url;
  });
  URL.revokeObjectURL(url);
  state.baseImage = img;
}

function renderForm() {
  const tpl = state.selectedTemplate;
  els.fillForm.innerHTML = "";

  if (!tpl || !tpl.fields?.length) {
    els.fillForm.innerHTML = `<div class="muted-note">No fields found in this template.</div>`;
    return;
  }

  for (const field of tpl.fields) {
    const wrap = document.createElement("div");
    wrap.className = "field";

    const label = document.createElement("label");
    label.htmlFor = `field_${field.id}`;
    label.innerHTML = `<span>${escapeHtml(field.label || field.id)}</span>`;
    if (shouldRemember(field)) {
      label.innerHTML += `<span class="saved-tag">Auto-saved</span>`;
    }
    wrap.appendChild(label);

    if (field.type === "image") {
      const drop = document.createElement("label");
      drop.className = "file-drop";
      const current = state.values[field.id];
      const infoSpan = document.createElement("span");
      infoSpan.className = "muted-note";
      infoSpan.textContent = current?.name ? `Selected: ${current.name}` : "Tap to choose image (JPG/PNG)";

      const thumb = document.createElement("img");
      thumb.className = `file-thumb ${current?.dataUrl ? "" : "hidden"}`;
      if (current?.dataUrl) thumb.src = current.dataUrl;

      const input = document.createElement("input");
      input.type = "file";
      input.id = `field_${field.id}`;
      input.accept = "image/png,image/jpeg,image/jpg";
      input.addEventListener("change", async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const dataUrl = await readFileAsDataUrl(file);
        const val = { dataUrl, mime: file.type || "image/png", name: file.name };
        state.values[field.id] = val;
        if (shouldRemember(field)) saveProfileField(field.id, val);
        infoSpan.textContent = `Selected: ${file.name}`;
        thumb.src = dataUrl;
        thumb.classList.remove("hidden");
        renderPreview();
      });

      drop.appendChild(infoSpan);
      drop.appendChild(thumb);
      drop.appendChild(input);
      wrap.appendChild(drop);
    } else if (field.type === "textarea") {
      const ta = document.createElement("textarea");
      ta.id = `field_${field.id}`;
      ta.value = state.values[field.id] || "";
      ta.placeholder = field.placeholder || `Enter ${field.label || field.id}`;
      ta.addEventListener("input", () => onTextChange(field, ta.value));
      wrap.appendChild(ta);
    } else {
      const input = document.createElement("input");
      input.type = field.type === "date" ? "date" : "text";
      input.id = `field_${field.id}`;
      input.value = state.values[field.id] || "";
      input.placeholder = field.placeholder || `Enter ${field.label || field.id}`;
      input.addEventListener("input", () => onTextChange(field, input.value));
      wrap.appendChild(input);
    }

    els.fillForm.appendChild(wrap);
  }
}

function onTextChange(field, val) {
  state.values[field.id] = val;
  if (shouldRemember(field)) {
    saveProfileField(field.id, val);
  }
  renderPreview();
}

function renderFilledHtml() {
  let html = state.baseHtml || "";
  for (const f of state.selectedTemplate?.fields || []) {
    const val = state.values[f.id];
    let replacement = "";
    if (f.type === "image") {
      replacement =
        val?.dataUrl ||
        "data:image/svg+xml;utf8," +
          encodeURIComponent(
            `<svg xmlns="http://www.w3.org/2000/svg" width="300" height="200"><rect width="100%" height="100%" fill="#f1f5f9"/><text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#64748b" font-family="sans-serif" font-size="16">${f.label || f.id}</text></svg>`
          );
    } else {
      const escaped = escapeHtml(String(val || ""));
      replacement = f.type === "textarea" ? escaped.replace(/\n/g, "<br>") : escaped;
    }
    html = html.replace(new RegExp(`\\{\\{\\s*${f.id}\\s*\\}\\}`, "g"), () => replacement);
  }
  return html;
}

async function renderPreview() {
  const tpl = state.selectedTemplate;
  if (!tpl) return;

  if (tpl.kind === "html") {
    els.previewTypeBadge.textContent = "Clean A4";
    els.previewCanvas.classList.add("hidden");
    els.docxPreviewBox.classList.add("hidden");
    els.htmlPreviewFrame.classList.remove("hidden");
    els.htmlPreviewFrame.srcdoc = renderFilledHtml();
    return;
  }

  if (tpl.kind === "docx") {
    els.previewTypeBadge.textContent = "DOCX Fields";
    els.previewCanvas.classList.add("hidden");
    els.htmlPreviewFrame.classList.add("hidden");
    els.docxPreviewBox.classList.remove("hidden");
    els.docxPreviewBox.innerHTML = (tpl.fields || [])
      .map((f) => {
        const v = state.values[f.id];
        const display =
          f.type === "image"
            ? v?.dataUrl
              ? `<img src="${v.dataUrl}" style="height:40px;border-radius:6px;vertical-align:middle;" />`
              : `<span class="muted-note">No image uploaded</span>`
            : v
            ? `<strong>${escapeHtml(v)}</strong>`
            : `<span class="muted-note">(empty)</span>`;
        return `<div style="display:flex;justify-content:space-between;align-items:center;padding:8px 0;border-bottom:1px solid #e2e8f0;gap:12px;">
          <span class="muted-note">{{${escapeHtml(f.id)}}}</span>
          <span>${display}</span>
        </div>`;
      })
      .join("");
    return;
  }

  els.previewTypeBadge.textContent = tpl.kind.toUpperCase();
  els.docxPreviewBox.classList.add("hidden");
  els.htmlPreviewFrame.classList.add("hidden");
  els.previewCanvas.classList.remove("hidden");

  const base = state.baseImage;
  if (!base) return;
  const canvas = els.previewCanvas;
  canvas.width = base.width;
  canvas.height = base.height;
  const ctx = canvas.getContext("2d");
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(base, 0, 0);

  const scaleFactor = canvas.width / 595.28; // relative to A4 points

  for (const field of tpl.fields || []) {
    if ((field.page || 1) !== 1) continue;
    const val = state.values[field.id];
    if (!val) continue;

    const x = field.x * canvas.width;
    const y = field.y * canvas.height;
    const w = (field.w || 0.3) * canvas.width;
    const h = (field.h || 0.04) * canvas.height;

    if (field.type === "image" && val.dataUrl) {
      const img = await loadImage(val.dataUrl);
      const fit = containRect(img.width, img.height, x, y, w, h);
      ctx.drawImage(img, fit.x, fit.y, fit.w, fit.h);
    } else if (typeof val === "string" && val.trim()) {
      const fontSize = (field.fontSize || 13) * scaleFactor;
      ctx.font = `600 ${fontSize}px Helvetica, Arial, sans-serif`;
      ctx.fillStyle = field.color || "#0f172a";
      ctx.textBaseline = "top";
      ctx.fillText(val, x, y, w);
    }
  }
}

async function generateAndDownload() {
  const tpl = state.selectedTemplate;
  if (!tpl) return;

  els.downloadBtn.disabled = true;
  els.downloadBtn.textContent = "Generating...";
  try {
    const roll = String(state.values.roll_no || state.values.roll_number || state.values.name || "filled")
      .trim()
      .replace(/[^a-zA-Z0-9_-]+/g, "_");
    const baseName = (tpl.id || "document").replace(/[^a-zA-Z0-9_-]+/g, "_");

    if (tpl.kind === "html") {
      els.htmlPreviewFrame.contentWindow.focus();
      els.htmlPreviewFrame.contentWindow.print();
      showBanner("Print dialog opened — choose 'Save as PDF' to download your A4 PDF.", "success");
    } else if (tpl.kind === "docx") {
      const blob = await buildFilledDocx(state.baseBytes, tpl.fields, state.values);
      triggerDownload(blob, `${baseName}_${roll}.docx`);
      showBanner("File downloaded! Check your Downloads folder.", "success");
    } else {
      const bytes = await buildFilledPdf(tpl, state.baseBytes, state.values);
      triggerDownload(new Blob([bytes], { type: "application/pdf" }), `${baseName}_${roll}.pdf`);
      showBanner("File downloaded! Check your Downloads folder.", "success");
    }
  } catch (err) {
    showBanner(`Could not generate file: ${err.message}`, "error");
  } finally {
    els.downloadBtn.disabled = false;
    els.downloadBtn.textContent =
      tpl.kind === "html" ? "Save / Print A4 PDF" : "Download Filled File";
  }
}

async function buildFilledPdf(tpl, baseBytes, values) {
  let pdfDoc;
  if (tpl.kind === "pdf") {
    pdfDoc = await PDFLib.PDFDocument.load(baseBytes.slice(0));
  } else {
    pdfDoc = await PDFLib.PDFDocument.create();
    const img =
      tpl.mime === "image/png"
        ? await pdfDoc.embedPng(baseBytes)
        : await pdfDoc.embedJpg(baseBytes);
    const page = pdfDoc.addPage([img.width, img.height]);
    page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
  }

  const font = await pdfDoc.embedFont(PDFLib.StandardFonts.HelveticaBold);
  const pages = pdfDoc.getPages();

  for (const field of tpl.fields || []) {
    const page = pages[(field.page || 1) - 1] || pages[0];
    const { width, height } = page.getSize();
    const val = values[field.id];
    if (!val) continue;

    if (field.type === "image" && val.dataUrl) {
      const imgBytes = dataUrlToUint8Array(val.dataUrl);
      const embedded = val.mime.includes("png")
        ? await pdfDoc.embedPng(imgBytes)
        : await pdfDoc.embedJpg(imgBytes);
      const boxW = (field.w || 0.2) * width;
      const boxH = (field.h || 0.2) * height;
      const boxX = field.x * width;
      const boxY = height * (1 - field.y - (field.h || 0.2));
      const fit = containRect(embedded.width, embedded.height, boxX, boxY, boxW, boxH);
      page.drawImage(embedded, { x: fit.x, y: fit.y, width: fit.w, height: fit.h });
    } else if (typeof val === "string" && val.trim()) {
      const fontSize = field.fontSize || 13;
      const x = field.x * width;
      const y = height * (1 - field.y) - fontSize;
      page.drawText(val, {
        x,
        y,
        size: fontSize,
        font,
        color: hexToPdfRgb(field.color || "#0f172a"),
        maxWidth: (field.w || 0.4) * width,
      });
    }
  }

  return pdfDoc.save();
}

async function buildFilledDocx(baseBytes, fields, values) {
  const zip = new PizZip(baseBytes.slice(0));
  const textData = {};
  for (const f of fields || []) {
    if (f.type !== "image") {
      textData[f.id] = values[f.id] || "";
    }
  }

  const doc = new docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: "{{", end: "}}" },
  });
  doc.render(textData);

  const outZip = doc.getZip();

  // Replace placeholder images whose Alt Text (descr or title) matches {{field_id}}
  const docXmlFile = outZip.file("word/document.xml");
  const relsXmlFile = outZip.file("word/_rels/document.xml.rels");
  if (docXmlFile && relsXmlFile) {
    const parser = new DOMParser();
    const docDom = parser.parseFromString(docXmlFile.asText(), "application/xml");
    const relsDom = parser.parseFromString(relsXmlFile.asText(), "application/xml");
    const rels = Array.from(relsDom.getElementsByTagName("Relationship"));

    const docPrs = Array.from(docDom.getElementsByTagName("wp:docPr"));
    for (const f of fields || []) {
      if (f.type !== "image") continue;
      const val = values[f.id];
      if (!val?.dataUrl) continue;

      const tag = `{{${f.id}}}`;
      const matchPr = docPrs.find(
        (el) => el.getAttribute("descr") === tag || el.getAttribute("title") === tag
      );
      if (!matchPr) continue;

      const drawing = matchPr.closest("w\\:drawing, drawing") || matchPr.parentElement?.parentElement;
      const blip = drawing?.getElementsByTagName("a:blip")?.[0];
      const rId = blip?.getAttribute("r:embed");
      if (!rId) continue;

      const rel = rels.find((r) => r.getAttribute("Id") === rId);
      const target = rel?.getAttribute("Target");
      if (!target) continue;

      const mediaPath = target.startsWith("/") ? target.slice(1) : `word/${target}`;
      outZip.file(mediaPath, dataUrlToUint8Array(val.dataUrl));
    }
  }

  return outZip.generate({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

function extractDocxFields(arrayBuffer) {
  const zip = new PizZip(arrayBuffer.slice(0));
  const found = new Map();
  const xmlFiles = Object.keys(zip.files).filter(
    (name) => name.startsWith("word/") && name.endsWith(".xml")
  );

  for (const name of xmlFiles) {
    const xmlText = zip.file(name).asText();
    // Strip XML tags inside {{...}} runs to reliably discover text tags
    const plain = xmlText.replace(/<[^>]+>/g, "");
    const matches = plain.match(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g) || [];
    for (const m of matches) {
      const id = m.replace(/[\{\}\s]/g, "");
      if (!found.has(id)) {
        found.set(id, {
          id,
          label: toTitleCase(id),
          type: id.includes("date") ? "date" : "text",
          remember: REMEMBER_KEYS.has(id.toLowerCase()),
        });
      }
    }

    // Check Alt Text on images for {{photo}} / {{signature}}
    const altMatches = xmlText.match(/(?:descr|title)="\{\{\s*([a-zA-Z0-9_]+)\s*\}\}"/g) || [];
    for (const m of altMatches) {
      const id = m.match(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/)?.[1];
      if (id) {
        found.set(id, {
          id,
          label: toTitleCase(id),
          type: "image",
          remember: REMEMBER_KEYS.has(id.toLowerCase()),
        });
      }
    }
  }
  return Array.from(found.values());
}

// Local .docx upload handler
els.localDocxInput.addEventListener("change", async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  const bytes = await file.arrayBuffer();
  const fields = extractDocxFields(bytes);
  if (!fields.length) {
    showBanner("No {{tags}} found in that .docx file.", "error");
    return;
  }
  const tpl = {
    id: file.name.replace(/\.docx$/i, ""),
    title: file.name,
    subtitle: `${fields.length} auto-detected tags`,
    kind: "docx",
    localBytes: bytes,
    fields,
  };
  state.templates.unshift(tpl);
  els.templateCountBadge.textContent = `${state.templates.length} available`;
  selectTemplate(tpl);
  showBanner(`Loaded "${file.name}" with ${fields.length} fields.`, "success");
});

els.clearProfileBtn.addEventListener("click", () => {
  localStorage.removeItem(PROFILE_KEY);
  if (state.selectedTemplate) {
    selectTemplate(state.selectedTemplate);
  }
  showBanner("Saved device profile cleared.", "info");
});

els.downloadBtn.addEventListener("click", generateAndDownload);

// Helpers
function toTitleCase(str) {
  return str.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase());
}

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  })[c]);
}

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = reject;
    r.readAsDataURL(file);
  });
}

function loadImage(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = reject;
    img.src = src;
  });
}

function containRect(srcW, srcH, boxX, boxY, boxW, boxH) {
  const ratio = Math.min(boxW / srcW, boxH / srcH);
  const w = srcW * ratio;
  const h = srcH * ratio;
  return {
    x: boxX + (boxW - w) / 2,
    y: boxY + (boxH - h) / 2,
    w,
    h,
  };
}

function dataUrlToUint8Array(dataUrl) {
  const base64 = dataUrl.split(",")[1];
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function hexToPdfRgb(hex) {
  const clean = hex.replace("#", "");
  const r = parseInt(clean.slice(0, 2), 16) / 255 || 0;
  const g = parseInt(clean.slice(2, 4), 16) / 255 || 0;
  const b = parseInt(clean.slice(4, 6), 16) / 255 || 0;
  return PDFLib.rgb(r, g, b);
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

loadTemplatesIndex();
