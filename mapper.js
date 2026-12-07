/* global pdfjsLib, PizZip */

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

const mapperState = {
  kind: "pdf",
  mime: "application/pdf",
  rawBuffer: null,
  generatedHtml: "",
  pageWidth: 0,
  pageHeight: 0,
  fields: [],
  activeIndex: -1,
  drawing: null, // { startX, startY, curX, curY }
};

const mEls = {
  banner: document.getElementById("mapperBanner"),
  pageInfoBadge: document.getElementById("pageInfoBadge"),
  templateUpload: document.getElementById("templateUpload"),
  mapperStage: document.getElementById("mapperStage"),
  mapperCanvas: document.getElementById("mapperCanvas"),
  boxOverlay: document.getElementById("boxOverlay"),
  tplId: document.getElementById("tplId"),
  tplFileName: document.getElementById("tplFileName"),
  tplTitle: document.getElementById("tplTitle"),
  deleteFieldBtn: document.getElementById("deleteFieldBtn"),
  noSelectionNote: document.getElementById("noSelectionNote"),
  fieldEditorForm: document.getElementById("fieldEditorForm"),
  fId: document.getElementById("fId"),
  fLabel: document.getElementById("fLabel"),
  fType: document.getElementById("fType"),
  fFontSize: document.getElementById("fFontSize"),
  fDefaultValue: document.getElementById("fDefaultValue"),
  fRemember: document.getElementById("fRemember"),
  fieldsCount: document.getElementById("fieldsCount"),
  fieldsList: document.getElementById("fieldsList"),
  copyJsonBtn: document.getElementById("copyJsonBtn"),
  downloadJsonBtn: document.getElementById("downloadJsonBtn"),
  jsonOutput: document.getElementById("jsonOutput"),
  geminiApiKey: document.getElementById("geminiApiKey"),
  geminiSavedBadge: document.getElementById("geminiSavedBadge"),
  aiDetectBtn: document.getElementById("aiDetectBtn"),
  aiRebuildBtn: document.getElementById("aiRebuildBtn"),
  institutionLogoInput: document.getElementById("institutionLogoInput"),
  logoStatusText: document.getElementById("logoStatusText"),
  htmlPreviewFrame: document.getElementById("htmlPreviewFrame"),
  ghRepo: document.getElementById("ghRepo"),
  ghToken: document.getElementById("ghToken"),
  ghSavedBadge: document.getElementById("ghSavedBadge"),
  publishGithubBtn: document.getElementById("publishGithubBtn"),
  refreshPublishedBtn: document.getElementById("refreshPublishedBtn"),
  publishedList: document.getElementById("publishedList"),
};

const GEMINI_KEY_STORAGE = "tp_gemini_api_key";
const GH_REPO_STORAGE = "tp_gh_repo";
const GH_TOKEN_STORAGE = "tp_gh_token";
const LOGO_STORAGE = "tp_institution_logo";

function updateLogoStatus() {
  const hasLogo = Boolean(localStorage.getItem(LOGO_STORAGE));
  if (mEls.logoStatusText) {
    mEls.logoStatusText.textContent = hasLogo
      ? "College Logo Saved ✓ (will bake into A4 headers)"
      : "Optional: Save College Logo PNG/JPG (baked into A4 header)";
  }
}
updateLogoStatus();

if (mEls.institutionLogoInput) {
  mEls.institutionLogoInput.addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        localStorage.setItem(LOGO_STORAGE, String(reader.result));
        updateLogoStatus();
        showMapperBanner("College logo saved! It will be baked into A4 templates.", "success");
      } catch {
        showMapperBanner("Logo image too large to save locally (use under 300KB).", "error");
      }
    };
    reader.readAsDataURL(file);
  });
}

function syncSavedBadges() {
  mEls.geminiSavedBadge.classList.toggle("hidden", !mEls.geminiApiKey.value.trim());
  mEls.ghSavedBadge.classList.toggle(
    "hidden",
    !(mEls.ghRepo.value.trim() && mEls.ghToken.value.trim())
  );
}

if (mEls.geminiApiKey) {
  mEls.geminiApiKey.value = localStorage.getItem(GEMINI_KEY_STORAGE) || "";
  mEls.geminiApiKey.addEventListener("input", () => {
    localStorage.setItem(GEMINI_KEY_STORAGE, mEls.geminiApiKey.value.trim());
    syncSavedBadges();
  });
}

if (mEls.ghRepo && mEls.ghToken) {
  mEls.ghRepo.value = localStorage.getItem(GH_REPO_STORAGE) || "";
  mEls.ghToken.value = localStorage.getItem(GH_TOKEN_STORAGE) || "";
  mEls.ghRepo.addEventListener("input", () => {
    localStorage.setItem(GH_REPO_STORAGE, mEls.ghRepo.value.trim());
    syncSavedBadges();
  });
  mEls.ghToken.addEventListener("input", () => {
    localStorage.setItem(GH_TOKEN_STORAGE, mEls.ghToken.value.trim());
    syncSavedBadges();
  });
}
syncSavedBadges();

function showMapperBanner(msg, type = "info") {
  mEls.banner.textContent = msg;
  mEls.banner.className = `alert alert-${type}`;
  mEls.banner.classList.remove("hidden");
}

mEls.templateUpload.addEventListener("change", async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;

  mEls.tplFileName.value = file.name;
  const cleanId = file.name
    .replace(/\.[^.]+$/, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  mEls.tplId.value = cleanId;
  mEls.tplTitle.value = cleanId.replace(/-/g, " ").replace(/\b\w/g, (c) => c.toUpperCase());

  const buffer = await file.arrayBuffer();
  mapperState.rawBuffer = buffer;
  mapperState.generatedHtml = "";
  mapperState.fields = [];
  mapperState.activeIndex = -1;
  mEls.htmlPreviewFrame.classList.add("hidden");
  mEls.mapperCanvas.classList.remove("hidden");
  mEls.boxOverlay.classList.remove("hidden");

  if (/\.docx$/i.test(file.name)) {
    mapperState.kind = "docx";
    mapperState.mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    mapperState.pageWidth = 0;
    mapperState.pageHeight = 0;
    mEls.mapperCanvas.getContext("2d").clearRect(0, 0, mEls.mapperCanvas.width, mEls.mapperCanvas.height);
    mapperState.fields = extractDocxFieldsForMapper(buffer);
    mapperState.activeIndex = mapperState.fields.length ? 0 : -1;
    mEls.aiDetectBtn.disabled = true;
    mEls.aiRebuildBtn.disabled = true;
    mEls.pageInfoBadge.textContent = `DOCX (${mapperState.fields.length} tags)`;
    renderAll();
    showMapperBanner(
      `DOCX loaded with ${mapperState.fields.length} auto-detected {{tags}}! Click 'Publish Directly to Class Portal'.`,
      "success"
    );
    return;
  }

  if (file.type === "application/pdf" || /\.pdf$/i.test(file.name)) {
    mapperState.kind = "pdf";
    mapperState.mime = "application/pdf";
    const pdf = await pdfjsLib.getDocument({ data: buffer.slice(0) }).promise;
    const page = await pdf.getPage(1);
    const viewport = page.getViewport({ scale: 1.5 });
    mEls.mapperCanvas.width = viewport.width;
    mEls.mapperCanvas.height = viewport.height;
    await page.render({ canvasContext: mEls.mapperCanvas.getContext("2d"), viewport }).promise;
    mEls.pageInfoBadge.textContent = `PDF (${pdf.numPages}p)`;
  } else {
    mapperState.kind = "image";
    mapperState.mime = file.type || "image/jpeg";
    const blob = new Blob([buffer], { type: mapperState.mime });
    const url = URL.createObjectURL(blob);
    const img = new Image();
    await new Promise((resolve, reject) => {
      img.onload = resolve;
      img.onerror = reject;
      img.src = url;
    });
    URL.revokeObjectURL(url);
    mEls.mapperCanvas.width = img.width;
    mEls.mapperCanvas.height = img.height;
    mEls.mapperCanvas.getContext("2d").drawImage(img, 0, 0);
    mEls.pageInfoBadge.textContent = `${img.width}×${img.height}`;
  }

  mapperState.pageWidth = mEls.mapperCanvas.width;
  mapperState.pageHeight = mEls.mapperCanvas.height;
  mEls.aiDetectBtn.disabled = false;
  mEls.aiRebuildBtn.disabled = false;
  renderAll();
  showMapperBanner("Template loaded! Choose 'Auto-Detect Boxes' or 'Rebuild Clean A4 (AI)'.", "success");
});

function getRelativePoint(clientX, clientY) {
  const rect = mEls.mapperStage.getBoundingClientRect();
  return {
    x: Math.max(0, Math.min(1, (clientX - rect.left) / rect.width)),
    y: Math.max(0, Math.min(1, (clientY - rect.top) / rect.height)),
  };
}

mEls.mapperStage.addEventListener("pointerdown", (e) => {
  if (!mapperState.pageWidth) return;
  if (e.target.closest(".field-box")) return;
  e.preventDefault();
  mEls.mapperStage.setPointerCapture(e.pointerId);
  const pt = getRelativePoint(e.clientX, e.clientY);
  mapperState.drawing = { startX: pt.x, startY: pt.y, curX: pt.x, curY: pt.y };
});

mEls.mapperStage.addEventListener("pointermove", (e) => {
  if (!mapperState.drawing) return;
  const pt = getRelativePoint(e.clientX, e.clientY);
  mapperState.drawing.curX = pt.x;
  mapperState.drawing.curY = pt.y;
  renderBoxes();
});

mEls.mapperStage.addEventListener("pointerup", () => {
  if (!mapperState.drawing) return;
  const d = mapperState.drawing;
  mapperState.drawing = null;

  const x = Math.min(d.startX, d.curX);
  const y = Math.min(d.startY, d.curY);
  const w = Math.abs(d.curX - d.startX);
  const h = Math.abs(d.curY - d.startY);

  if (w < 0.02 || h < 0.015) {
    renderBoxes();
    return;
  }

  const idx = mapperState.fields.length + 1;
  mapperState.fields.push({
    id: `field_${idx}`,
    label: `Field ${idx}`,
    type: h > 0.08 ? "image" : "text",
    page: 1,
    x: round4(x),
    y: round4(y),
    w: round4(w),
    h: round4(h),
    fontSize: 13,
    remember: true,
  });
  mapperState.activeIndex = mapperState.fields.length - 1;
  renderAll();
});

function renderAll() {
  renderBoxes();
  renderFieldEditor();
  renderFieldsList();
  renderJsonOutput();
}

function renderBoxes() {
  mEls.boxOverlay.innerHTML = "";
  mapperState.fields.forEach((f, idx) => {
    const box = document.createElement("div");
    box.className = `field-box ${idx === mapperState.activeIndex ? "active" : ""}`;
    box.style.left = `${f.x * 100}%`;
    box.style.top = `${f.y * 100}%`;
    box.style.width = `${f.w * 100}%`;
    box.style.height = `${f.h * 100}%`;
    box.innerHTML = `<span class="field-box-tag">${f.id} (${f.type})</span>`;
    box.addEventListener("click", (ev) => {
      ev.stopPropagation();
      mapperState.activeIndex = idx;
      renderAll();
    });
    mEls.boxOverlay.appendChild(box);
  });

  if (mapperState.drawing) {
    const d = mapperState.drawing;
    const preview = document.createElement("div");
    preview.className = "field-box active";
    preview.style.left = `${Math.min(d.startX, d.curX) * 100}%`;
    preview.style.top = `${Math.min(d.startY, d.curY) * 100}%`;
    preview.style.width = `${Math.abs(d.curX - d.startX) * 100}%`;
    preview.style.height = `${Math.abs(d.curY - d.startY) * 100}%`;
    mEls.boxOverlay.appendChild(preview);
  }
}

function renderFieldEditor() {
  const f = mapperState.fields[mapperState.activeIndex];
  if (!f) {
    mEls.noSelectionNote.classList.remove("hidden");
    mEls.fieldEditorForm.classList.add("hidden");
    mEls.deleteFieldBtn.classList.add("hidden");
    return;
  }
  mEls.noSelectionNote.classList.add("hidden");
  mEls.fieldEditorForm.classList.remove("hidden");
  mEls.deleteFieldBtn.classList.remove("hidden");

  mEls.fId.value = f.id;
  mEls.fLabel.value = f.label;
  mEls.fType.value = f.type;
  mEls.fFontSize.value = f.fontSize || 13;
  mEls.fDefaultValue.value = f.defaultValue || "";
  mEls.fRemember.checked = !!f.remember;
}

function renderFieldsList() {
  mEls.fieldsCount.textContent = mapperState.fields.length;
  mEls.fieldsList.innerHTML = "";
  mapperState.fields.forEach((f, idx) => {
    const row = document.createElement("div");
    row.className = `field-row-item ${idx === mapperState.activeIndex ? "active" : ""}`;
    row.innerHTML = `
      <div>
        <strong>${f.label}</strong>
        <div class="muted-note"><code>${f.id}</code> · ${f.type}</div>
      </div>
      <span class="badge">${f.type}</span>
    `;
    row.addEventListener("click", () => {
      mapperState.activeIndex = idx;
      renderAll();
    });
    mEls.fieldsList.appendChild(row);
  });

  const hasFields = mapperState.fields.length > 0;
  mEls.copyJsonBtn.disabled = !hasFields;
  mEls.downloadJsonBtn.disabled = !hasFields;
  mEls.publishGithubBtn.disabled = !(hasFields && mapperState.rawBuffer);
}

function buildConfigObject() {
  return {
    id: mEls.tplId.value.trim() || "template",
    title: mEls.tplTitle.value.trim() || "Untitled Template",
    subtitle: `${mapperState.fields.length} fields`,
    kind: mapperState.kind,
    mime: mapperState.mime,
    file: mEls.tplFileName.value.trim() || "template.pdf",
    fields: mapperState.fields,
  };
}

function renderJsonOutput() {
  if (!mapperState.fields.length) {
    mEls.jsonOutput.value = "";
    return;
  }
  mEls.jsonOutput.value = JSON.stringify(buildConfigObject(), null, 2);
}

// Editor bindings
[mEls.fId, mEls.fLabel, mEls.fType, mEls.fFontSize, mEls.fDefaultValue, mEls.fRemember].forEach((el) => {
  el.addEventListener("input", () => {
    const f = mapperState.fields[mapperState.activeIndex];
    if (!f) return;
    const oldId = f.id;
    const newId = mEls.fId.value.trim().replace(/\s+/g, "_") || f.id;
    f.id = newId;
    f.label = mEls.fLabel.value;
    f.type = mEls.fType.value;
    f.fontSize = Number(mEls.fFontSize.value) || 13;
    f.defaultValue = mEls.fDefaultValue.value;
    f.remember = mEls.fRemember.checked;

    if (mapperState.kind === "html" && oldId !== newId && mapperState.generatedHtml) {
      mapperState.generatedHtml = mapperState.generatedHtml.replace(
        new RegExp(`\\{\\{\\s*${oldId.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*\\}\\}`, "g"),
        `{{${newId}}}`
      );
      mapperState.rawBuffer = new TextEncoder().encode(mapperState.generatedHtml).buffer;
      mEls.htmlPreviewFrame.srcdoc = mapperState.generatedHtml;
    }

    renderBoxes();
    renderFieldsList();
    renderJsonOutput();
  });
});

[mEls.tplId, mEls.tplTitle, mEls.tplFileName].forEach((el) => {
  el.addEventListener("input", renderJsonOutput);
});

mEls.deleteFieldBtn.addEventListener("click", () => {
  if (mapperState.activeIndex < 0) return;
  mapperState.fields.splice(mapperState.activeIndex, 1);
  mapperState.activeIndex = mapperState.fields.length ? 0 : -1;
  renderAll();
});

mEls.copyJsonBtn.addEventListener("click", async () => {
  await navigator.clipboard.writeText(mEls.jsonOutput.value);
  showMapperBanner("Copied JSON config! Paste it into templates/index.json.", "success");
});

mEls.downloadJsonBtn.addEventListener("click", () => {
  const blob = new Blob([mEls.jsonOutput.value], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${mEls.tplId.value.trim() || "template"}.config.json`;
  a.click();
  URL.revokeObjectURL(url);
});

mEls.aiDetectBtn.addEventListener("click", async () => {
  const apiKey = mEls.geminiApiKey.value.trim();
  if (!apiKey) {
    showMapperBanner("Paste your Gemini API key first.", "error");
    return;
  }
  if (!mapperState.pageWidth) {
    showMapperBanner("Upload a PDF or JPG template first.", "error");
    return;
  }

  mEls.aiDetectBtn.disabled = true;
  mEls.aiDetectBtn.textContent = "Detecting...";
  showMapperBanner("Analyzing template with Gemini Vision...", "info");

  try {
    const base64Jpeg = getScaledJpegBase64(mEls.mapperCanvas, 1600);
    const prompt = `Inspect this document template image. It may either have BLANK lines/boxes OR be a FILLED SAMPLE document with example student details, project title, batch number, or sample photos.
Detect every variable/editable region that a new student/batch would need to replace with their own details (e.g. Batch number, Topic/Project Title, Student Names, Roll Numbers, Aim, Materials, Tools, Procedure, or sample Photos/Images).
Return a JSON object with a "fields" array. Each item must have:
- "id": snake_case identifier (e.g. "batch", "topic_title", "student_1_name", "student_1_roll", "photo_1")
- "label": human-readable form label
- "type": one of "text", "date", "textarea", "image"
- "box_2d": [ymin, xmin, ymax, xmax] in 0..1000 normalized coordinates pointing to the exact blank area or sample value/image area
- "fontSize": integer (10 to 16 for text)
- "remember": boolean (true for personal details like name, roll_no, section, photo, signature; false for project-specific fields like topic_title, aim, procedure, date)`;

    const res = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                { text: prompt },
                { inline_data: { mime_type: "image/jpeg", data: base64Jpeg } },
              ],
            },
          ],
          generationConfig: {
            responseMimeType: "application/json",
          },
        }),
      }
    );

    if (!res.ok) {
      const errText = await res.text();
      throw new Error(`Gemini API ${res.status}: ${errText.slice(0, 180)}`);
    }

    const data = await res.json();
    const rawJson = data?.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!rawJson) throw new Error("Empty response from Gemini.");

    const parsed = safeParseJson(rawJson);
    const detected = Array.isArray(parsed.fields) ? parsed.fields : [];
    if (!detected.length) {
      throw new Error("No fillable fields were detected.");
    }

    mapperState.fields = detected
      .filter((f) => Array.isArray(f.box_2d) && f.box_2d.length === 4)
      .map((f, idx) => {
        const [ymin, xmin, ymax, xmax] = f.box_2d;
        return {
          id: String(f.id || `field_${idx + 1}`).replace(/\s+/g, "_"),
          label: String(f.label || f.id || `Field ${idx + 1}`),
          type: ["text", "date", "textarea", "image"].includes(f.type) ? f.type : "text",
          page: 1,
          x: round4(Math.max(0, xmin / 1000)),
          y: round4(Math.max(0, ymin / 1000)),
          w: round4(Math.max(0.03, (xmax - xmin) / 1000)),
          h: round4(Math.max(0.02, (ymax - ymin) / 1000)),
          fontSize: Number(f.fontSize) || 13,
          remember: Boolean(f.remember),
        };
      });

    mapperState.activeIndex = mapperState.fields.length ? 0 : -1;
    renderAll();
    showMapperBanner(
      `AI detected ${mapperState.fields.length} fields! Tap any box to tweak, then Copy JSON.`,
      "success"
    );
  } catch (err) {
    showMapperBanner(`AI detection failed: ${err.message}`, "error");
  } finally {
    mEls.aiDetectBtn.disabled = false;
    mEls.aiDetectBtn.textContent = "Auto-Detect Boxes";
  }
});

mEls.aiRebuildBtn.addEventListener("click", async () => {
  const apiKey = mEls.geminiApiKey.value.trim();
  if (!apiKey) {
    showMapperBanner("Paste your Gemini API key first.", "error");
    return;
  }
  if (!mapperState.pageWidth) {
    showMapperBanner("Upload a PDF or JPG template first.", "error");
    return;
  }

  mEls.aiRebuildBtn.disabled = true;
  mEls.aiRebuildBtn.textContent = "Rebuilding A4...";
  showMapperBanner("Converting photo/PDF into a clean A4 template with Gemini 3.5 Flash-Lite...", "info");

  try {
    const base64Jpeg = getScaledJpegBase64(mEls.mapperCanvas, 1600);
    const savedLogo = localStorage.getItem(LOGO_STORAGE);
    const prompt = `Recreate this document/poster image as a clean, print-ready A4 HTML+CSS template (ignoring any camera tilt, glare, fingers, or background).

IMPORTANT RULES:
1. ALL DETAILS AS EDITABLE PLACEHOLDERS: Make BOTH header/institutional details (e.g. institution_name, institution_logo, affiliation, department, academic_year, subject) AND student/project details (e.g. batch, topic_title, student_1_name, student_1_roll, aim, materials_required, tools_required, procedure, photo_1, etc.) into {{snake_case}} placeholders!
2. LOGO: If a college logo/emblem is at the top, use <img src="{{institution_logo}}" alt="Logo" style="height:64px;width:auto;display:block;margin:0 auto 6px;" />.
3. OTHER PHOTOS: For student/project photo boxes, use <img src="{{photo_1}}" alt="Photo 1" style="width:100%;height:150px;object-fit:cover;border:1px solid #94a3b8;border-radius:4px;" />.
4. Include @page { size: A4; margin: 10mm; } and clean print CSS so it fits neatly on 1 A4 page.

Output ONLY these three delimited sections (no markdown code fences):

<<<TITLE>>>
Short project/template title
<<<END_TITLE>>>

<<<HTML>>>
<!DOCTYPE html>
...complete self-contained A4 HTML+CSS document...
<<<END_HTML>>>

<<<FIELDS>>>
[
  {"id": "institution_name", "label": "Institution Name", "type": "text", "sampleValue": "Gokaraju Rangaraju Institute of Engineering and Technology", "prefill": true, "remember": false},
  {"id": "batch", "label": "Batch", "type": "text", "sampleValue": "Batch -15", "prefill": false, "remember": true}
]
<<<END_FIELDS>>>
(Rules for each field:
- "type": "text" | "date" | "textarea" | "image"
- "sampleValue": exact text seen in the image (without "e.g."), or "" for images
- "prefill": true ONLY for obvious shared header fields (institution_logo, institution_name, affiliation, department, academic_year, subject); false for all student/batch/project fields
- "remember": true for personal/batch fields like batch, student_name, roll_no, section; false for everything else)`;

    const res = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                { text: prompt },
                { inline_data: { mime_type: "image/jpeg", data: base64Jpeg } },
              ],
            },
          ],
          generationConfig: { maxOutputTokens: 8192 },
        }),
      }
    );

    if (!res.ok) {
      const errText = await res.text();
      throw new Error(`Gemini API ${res.status}: ${errText.slice(0, 180)}`);
    }

    const data = await res.json();
    const rawText = data?.candidates?.[0]?.content?.parts?.[0]?.text || "";
    if (!rawText) throw new Error("Empty response from Gemini.");

    const titleMatch = rawText.match(/<<<TITLE>>>([\s\S]*?)<<<END_TITLE>>>/);
    const htmlMatch =
      rawText.match(/<<<HTML>>>([\s\S]*?)<<<END_HTML>>>/) ||
      rawText.match(/(<!DOCTYPE html[\s\S]*?<\/html>)/i) ||
      rawText.match(/(<html[\s\S]*?<\/html>)/i);
    const fieldsMatch = rawText.match(/<<<FIELDS>>>([\s\S]*?)<<<END_FIELDS>>>/);

    if (!htmlMatch) {
      throw new Error("Could not find HTML document in Gemini response.");
    }

    const parsedTitle = titleMatch ? titleMatch[1].trim() : "";
    let parsedHtml = htmlMatch[1].replace(/^```html\s*/i, "").replace(/```$/i, "").trim();

    const fallbackCrest =
      "data:image/svg+xml;utf8," +
      encodeURIComponent(
        `<svg xmlns="http://www.w3.org/2000/svg" width="80" height="80" viewBox="0 0 80 80"><circle cx="40" cy="40" r="36" fill="#fef3c7" stroke="#7c2d12" stroke-width="3"/><circle cx="40" cy="40" r="28" fill="none" stroke="#7c2d12" stroke-width="1.5" stroke-dasharray="3 2"/><text x="40" y="44" text-anchor="middle" font-family="serif" font-weight="bold" font-size="14" fill="#7c2d12">LOGO</text></svg>`
      );
    const defaultLogoData = savedLogo || fallbackCrest;

    let parsedFields = [];
    if (fieldsMatch) {
      try {
        const candidate = safeParseJson(fieldsMatch[1]);
        if (Array.isArray(candidate)) parsedFields = candidate;
      } catch {
        // Fallback below will extract fields directly from {{tags}} in parsedHtml
      }
    }

    // Ensure every {{tag}} in HTML exists in parsedFields (also acts as full fallback)
    const fieldMap = new Map();
    const headerRegex = /^(institution_name|institution_logo|college_name|college_logo|affiliation|department|academic_year|subject|lab_title)$/i;
    for (const f of parsedFields) {
      const id = String(f.id || "").trim().replace(/\s+/g, "_");
      if (!id || fieldMap.has(id)) continue;
      const isLogo = /logo/i.test(id) && f.type === "image";
      const isPrefill = typeof f.prefill === "boolean" ? f.prefill : headerRegex.test(id);
      const sample = f.type === "image" ? "" : String(f.sampleValue || f.defaultValue || f.placeholder || "");
      fieldMap.set(id, {
        id,
        label: String(f.label || id.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase())),
        type: ["text", "date", "textarea", "image"].includes(f.type) ? f.type : "text",
        sampleValue: sample,
        placeholder: sample ? `e.g. ${sample.slice(0, 45)}` : "",
        defaultValue: isLogo ? defaultLogoData : isPrefill ? sample : "",
        remember: Boolean(f.remember),
      });
    }

    const tagMatches = parsedHtml.match(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g) || [];
    for (const m of tagMatches) {
      const id = m.replace(/[\{\}\s]/g, "");
      if (!fieldMap.has(id)) {
        const isImg = new RegExp(`src=["']\\s*\\{\\{\\s*${id}\\s*\\}\\}\\s*["']`, "i").test(parsedHtml);
        const isLong = /aim|material|tool|procedure|abstract|description/i.test(id);
        fieldMap.set(id, {
          id,
          label: id.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase()),
          type: isImg ? "image" : id.includes("date") ? "date" : isLong ? "textarea" : "text",
          sampleValue: "",
          placeholder: "",
          defaultValue: isImg && /logo/i.test(id) ? defaultLogoData : "",
          remember: /name|roll|batch|section|branch|sem/i.test(id),
        });
      }
    }

    const finalFields = Array.from(fieldMap.values());
    if (!finalFields.length) {
      throw new Error("No {{placeholder}} fields were generated.");
    }

    mapperState.kind = "html";
    mapperState.mime = "text/html";
    mapperState.generatedHtml = parsedHtml;
    mapperState.rawBuffer = new TextEncoder().encode(parsedHtml).buffer;

    const cleanId = (mEls.tplId.value.trim() || "clean-a4-template").replace(/[^a-z0-9-_]+/gi, "-");
    mEls.tplId.value = cleanId;
    mEls.tplFileName.value = `${cleanId}.html`;
    if (parsedTitle) mEls.tplTitle.value = parsedTitle;

    mapperState.fields = finalFields;
    mapperState.activeIndex = mapperState.fields.length ? 0 : -1;

    // Show clean HTML preview in iframe
    mEls.mapperCanvas.classList.add("hidden");
    mEls.boxOverlay.classList.add("hidden");
    mEls.htmlPreviewFrame.classList.remove("hidden");
    mEls.htmlPreviewFrame.srcdoc = parsedHtml;
    mEls.pageInfoBadge.textContent = `Clean A4 (${mapperState.fields.length} fields)`;

    renderAll();
    showMapperBanner(
      `Rebuilt clean A4 template with ${mapperState.fields.length} fields! Review preview and click 'Publish Directly to Class Portal'.`,
      "success"
    );
  } catch (err) {
    showMapperBanner(`Rebuild failed: ${err.message}`, "error");
  } finally {
    mEls.aiRebuildBtn.disabled = false;
    mEls.aiRebuildBtn.textContent = "Rebuild Clean A4 (AI)";
  }
});

function round4(n) {
  return Math.round(n * 10000) / 10000;
}

function getScaledJpegBase64(sourceCanvas, maxSide = 1600) {
  const w = sourceCanvas.width;
  const h = sourceCanvas.height;
  const scale = Math.min(1, maxSide / Math.max(w, h));
  if (scale >= 1) {
    return sourceCanvas.toDataURL("image/jpeg", 0.88).split(",")[1];
  }
  const tmp = document.createElement("canvas");
  tmp.width = Math.round(w * scale);
  tmp.height = Math.round(h * scale);
  tmp.getContext("2d").drawImage(sourceCanvas, 0, 0, tmp.width, tmp.height);
  return tmp.toDataURL("image/jpeg", 0.88).split(",")[1];
}

function safeParseJson(rawText) {
  let cleaned = String(rawText || "")
    .replace(/^```(?:json)?\s*/i, "")
    .replace(/```\s*$/i, "")
    .trim();
  // Remove trailing commas before } or ]
  cleaned = cleaned.replace(/,\s*([}\]])/g, "$1");
  try {
    return JSON.parse(cleaned);
  } catch {
    const arrMatch = cleaned.match(/\[[\s\S]*\]/);
    const objMatch = cleaned.match(/\{[\s\S]*\}/);
    const snippet = arrMatch && (!objMatch || arrMatch.index < objMatch.index) ? arrMatch[0] : objMatch?.[0];
    if (!snippet) throw new Error("Invalid JSON returned by AI.");
    return JSON.parse(snippet.replace(/,\s*([}\]])/g, "$1"));
  }
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function extractDocxFieldsForMapper(arrayBuffer) {
  const zip = new PizZip(arrayBuffer.slice(0));
  const rememberKeys = new Set([
    "name", "full_name", "student_name", "roll_no", "roll_number",
    "reg_no", "section", "branch", "department", "semester", "email",
    "phone", "photo", "signature",
  ]);
  const found = new Map();
  const xmlFiles = Object.keys(zip.files).filter(
    (name) => name.startsWith("word/") && name.endsWith(".xml")
  );
  for (const name of xmlFiles) {
    const xmlText = zip.file(name).asText();
    const plain = xmlText.replace(/<[^>]+>/g, "");
    const matches = plain.match(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g) || [];
    for (const m of matches) {
      const id = m.replace(/[\{\}\s]/g, "");
      if (!found.has(id)) {
        found.set(id, {
          id,
          label: id.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase()),
          type: id.includes("date") ? "date" : "text",
          remember: rememberKeys.has(id.toLowerCase()),
        });
      }
    }
    const altMatches = xmlText.match(/(?:descr|title)="\{\{\s*([a-zA-Z0-9_]+)\s*\}\}"/g) || [];
    for (const m of altMatches) {
      const id = m.match(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/)?.[1];
      if (id) {
        found.set(id, {
          id,
          label: id.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase()),
          type: "image",
          remember: rememberKeys.has(id.toLowerCase()),
        });
      }
    }
  }
  return Array.from(found.values());
}

async function githubGetFile(repo, path, token) {
  const res = await fetch(`https://api.github.com/repos/${repo}/contents/${path}`, {
    headers: { Authorization: `Bearer ${token}`, Accept: "application/vnd.github+json" },
  });
  if (res.status === 404) return null;
  if (!res.ok) {
    const t = await res.text();
    throw new Error(`GitHub GET ${path}: ${res.status} ${t.slice(0, 140)}`);
  }
  return res.json();
}

async function githubPutFile(repo, path, base64Content, message, token, sha) {
  const body = { message, content: base64Content };
  if (sha) body.sha = sha;
  const res = await fetch(`https://api.github.com/repos/${repo}/contents/${path}`, {
    method: "PUT",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/vnd.github+json",
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const t = await res.text();
    throw new Error(`GitHub PUT ${path}: ${res.status} ${t.slice(0, 140)}`);
  }
  return res.json();
}

mEls.publishGithubBtn.addEventListener("click", async () => {
  const repo = mEls.ghRepo.value
    .trim()
    .replace(/^https?:\/\/github\.com\//i, "")
    .replace(/\.git$/i, "")
    .replace(/^\/+|\/+$/g, "");
  const token = mEls.ghToken.value
    .trim()
    .replace(/^Bearer\s+/i, "")
    .replace(/^["']|["']$/g, "")
    .trim();
  if (!repo || !repo.includes("/") || !token) {
    showMapperBanner("Enter GitHub repo as username/repo-name and your token.", "error");
    return;
  }
  if (!mapperState.rawBuffer || !mapperState.fields.length) {
    showMapperBanner("Upload a template and detect/add fields first.", "error");
    return;
  }

  mEls.publishGithubBtn.disabled = true;
  mEls.publishGithubBtn.textContent = "Publishing...";
  showMapperBanner("Uploading template and updating class portal...", "info");

  try {
    const config = buildConfigObject();
    const filePath = `templates/${config.file}`;

    // 1. Upload the template file (.pdf / .jpg / .docx)
    const existingFile = await githubGetFile(repo, filePath, token);
    await githubPutFile(
      repo,
      filePath,
      arrayBufferToBase64(mapperState.rawBuffer),
      `Add template ${config.file}`,
      token,
      existingFile?.sha
    );

    // 2. Update templates/index.json
    const indexFile = await githubGetFile(repo, "templates/index.json", token);
    let indexData = { templates: [] };
    if (indexFile?.content) {
      try {
        const decoded = decodeURIComponent(escape(atob(indexFile.content.replace(/\n/g, ""))));
        const parsed = JSON.parse(decoded);
        if (parsed && Array.isArray(parsed.templates)) {
          indexData = parsed;
        }
      } catch {
        indexData = { templates: [] };
      }
    }

    indexData.templates = indexData.templates.filter(
      (t) => t.id !== config.id && t.id !== "demo-lab-cover"
    );
    indexData.templates.unshift(config);

    const updatedJson = JSON.stringify(indexData, null, 2);
    const updatedBase64 = btoa(unescape(encodeURIComponent(updatedJson)));

    await githubPutFile(
      repo,
      "templates/index.json",
      updatedBase64,
      `Publish template ${config.title}`,
      token,
      indexFile?.sha
    );

    showMapperBanner(
      `Published "${config.title}"! All 65 students will see it once your site finishes redeploying (~20s).`,
      "success"
    );
    refreshPublishedTemplates();
  } catch (err) {
    showMapperBanner(`Publish failed: ${err.message}`, "error");
  } finally {
    mEls.publishGithubBtn.disabled = false;
    mEls.publishGithubBtn.textContent = "Publish Directly to Class Portal";
  }
});

function getGithubCreds() {
  const repo = (mEls.ghRepo?.value || "")
    .trim()
    .replace(/^https?:\/\/github\.com\//i, "")
    .replace(/\.git$/i, "")
    .replace(/^\/+|\/+$/g, "");
  const token = (mEls.ghToken?.value || "")
    .trim()
    .replace(/^Bearer\s+/i, "")
    .replace(/^["']|["']$/g, "")
    .trim();
  return { repo, token };
}

async function githubDeleteFile(repo, path, message, token, sha) {
  const res = await fetch(`https://api.github.com/repos/${repo}/contents/${path}`, {
    method: "DELETE",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/vnd.github+json",
      "Content-Type": "application/json",
    },
    body: JSON.stringify({ message, sha }),
  });
  if (!res.ok && res.status !== 404) {
    const t = await res.text();
    throw new Error(`GitHub DELETE ${path}: ${res.status} ${t.slice(0, 120)}`);
  }
}

async function refreshPublishedTemplates() {
  const { repo, token } = getGithubCreds();
  if (!repo || !repo.includes("/") || !token) {
    mEls.publishedList.innerHTML = `<div class="muted-note">Save your GitHub repo &amp; token above, then click Refresh.</div>`;
    return;
  }
  mEls.publishedList.innerHTML = `<div class="muted-note">Loading published templates...</div>`;
  try {
    const indexFile = await githubGetFile(repo, "templates/index.json", token);
    let list = [];
    if (indexFile?.content) {
      const decoded = decodeURIComponent(escape(atob(indexFile.content.replace(/\n/g, ""))));
      const parsed = JSON.parse(decoded);
      if (Array.isArray(parsed.templates)) list = parsed.templates;
    }
    if (!list.length) {
      mEls.publishedList.innerHTML = `<div class="muted-note">No templates published yet.</div>`;
      return;
    }
    mEls.publishedList.innerHTML = "";
    for (const tpl of list) {
      const row = document.createElement("div");
      row.className = "field-row-item";
      row.innerHTML = `
        <div>
          <strong>${tpl.title || tpl.id}</strong>
          <div class="muted-note"><code>${tpl.file || tpl.id}</code> · ${(tpl.kind || "").toUpperCase()}</div>
        </div>
        <button type="button" class="btn btn-danger btn-sm">Delete</button>
      `;
      row.querySelector("button").addEventListener("click", () => deletePublishedTemplate(tpl));
      mEls.publishedList.appendChild(row);
    }
  } catch (err) {
    mEls.publishedList.innerHTML = `<div class="muted-note">Could not load list: ${err.message}</div>`;
  }
}

async function deletePublishedTemplate(tpl) {
  const { repo, token } = getGithubCreds();
  if (!repo || !token) return;
  showMapperBanner(`Removing "${tpl.title || tpl.id}"...`, "info");
  try {
    const indexFile = await githubGetFile(repo, "templates/index.json", token);
    let indexData = { templates: [] };
    if (indexFile?.content) {
      const decoded = decodeURIComponent(escape(atob(indexFile.content.replace(/\n/g, ""))));
      indexData = JSON.parse(decoded);
    }
    indexData.templates = (indexData.templates || []).filter((t) => t.id !== tpl.id);
    const updatedBase64 = btoa(unescape(encodeURIComponent(JSON.stringify(indexData, null, 2))));
    await githubPutFile(
      repo,
      "templates/index.json",
      updatedBase64,
      `Remove template ${tpl.id}`,
      token,
      indexFile?.sha
    );

    if (tpl.file) {
      const existing = await githubGetFile(repo, `templates/${tpl.file}`, token);
      if (existing?.sha) {
        await githubDeleteFile(
          repo,
          `templates/${tpl.file}`,
          `Delete template file ${tpl.file}`,
          token,
          existing.sha
        );
      }
    }

    showMapperBanner(`Removed "${tpl.title || tpl.id}". Live site updates in ~20s.`, "success");
    refreshPublishedTemplates();
  } catch (err) {
    showMapperBanner(`Delete failed: ${err.message}`, "error");
  }
}

if (mEls.refreshPublishedBtn) {
  mEls.refreshPublishedBtn.addEventListener("click", refreshPublishedTemplates);
}
if (mEls.ghRepo?.value.trim() && mEls.ghToken?.value.trim()) {
  refreshPublishedTemplates();
}
