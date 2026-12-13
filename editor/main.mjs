import { computeSlideScale, normalizeFileType, renderOfficeDocument } from "./office-html.mjs";

// Pre-warm the OOXML renderer bundle immediately so first document paint avoids bundle parse latency.
const rendererBundleReady = import("./office.esm.mjs").catch(() => null);

const statusEl = document.getElementById("status");
const badgeEl = document.getElementById("file-badge");
const sizeEl = document.getElementById("file-size");
const readonlyEl = document.getElementById("readonly-label");
const viewportEl = document.getElementById("viewport");
const shadowHostEl = document.getElementById("preview-host");
const shadowRoot = shadowHostEl.attachShadow({ mode: "open" });

let lastVersion = -1;
let renderSeq = 0;

function localeLanguage() {
  const loc = String(window.orca?.locale || navigator.language || "").toLowerCase();
  if (loc.startsWith("zh")) return "zh";
  if (loc.startsWith("ja")) return "ja";
  return "en";
}

function copy(en, zh, ja) {
  const lang = localeLanguage();
  if (lang === "zh") return zh;
  if (lang === "ja") return ja;
  return en;
}

function applyToolbarLocale() {
  if (readonlyEl) {
    readonlyEl.textContent = copy("Read-only preview", "只读预览", "読み取り専用プレビュー");
  }
}

function formatBytes(byteLength) {
  if (!Number.isFinite(byteLength) || byteLength < 0) return "";
  if (byteLength < 1024) return `${byteLength} B`;
  if (byteLength < 1024 * 1024) return `${(byteLength / 1024).toFixed(1)} KB`;
  return `${(byteLength / (1024 * 1024)).toFixed(2)} MB`;
}

function setStatus(kind, text) {
  statusEl.dataset.state = kind;
  statusEl.textContent = text;
  statusEl.hidden = kind === "ready";
  viewportEl.hidden = kind !== "ready";
}

function formatSlideCount(slideCount) {
  if (!Number.isInteger(slideCount) || slideCount <= 0) return "";
  return copy(
    slideCount === 1 ? "1 slide" : `${slideCount} slides`,
    `${slideCount} 页`,
    `スライド ${slideCount} 枚`,
  );
}

function updateMeta(fileType, byteLength, slideCount = 0) {
  const cleaned =
    typeof fileType === "string" && fileType.trim()
      ? fileType.trim().replace(/^\.+/, "").toUpperCase()
      : "OFFICE";
  badgeEl.textContent = cleaned;
  const parts = [];
  if (typeof byteLength === "number") {
    const formattedBytes = formatBytes(byteLength);
    if (formattedBytes) parts.push(formattedBytes);
  }
  const formattedSlides = formatSlideCount(slideCount);
  if (formattedSlides) parts.push(formattedSlides);
  sizeEl.textContent = parts.join(" · ");
}

function fitSlidesToViewport() {
  const items = shadowRoot.querySelectorAll(".pptx-slide-item");
  if (items.length === 0) return;
  const viewportWidth = viewportEl.clientWidth;
  if (!viewportWidth) return;
  const availableWidth = Math.max(120, viewportWidth - 32);

  for (const item of items) {
    const baseWidth = Number(item.dataset.baseWidth) || 960;
    const baseHeight = Number(item.dataset.baseHeight) || 540;
    const scale = computeSlideScale(baseWidth, availableWidth);
    const stage = item.querySelector(".pptx-slide-stage");
    const slide = item.querySelector(".pptx-preview-slide-wrapper");
    if (stage) {
      stage.style.width = `${Math.round(baseWidth * scale)}px`;
      stage.style.height = `${Math.round(baseHeight * scale)}px`;
    }
    if (slide) {
      slide.style.transform = scale < 1 ? `scale(${scale})` : "";
    }
  }
}

if (typeof ResizeObserver === "function") {
  const resizeObserver = new ResizeObserver(() => {
    fitSlidesToViewport();
  });
  resizeObserver.observe(viewportEl);
}

function mountResult(result) {
  shadowRoot.textContent = "";
  const style = document.createElement("style");
  style.textContent = result.css;
  const surface = document.createElement("div");
  surface.className = "office-surface";

  if (result.container) {
    while (result.container.firstChild) {
      surface.appendChild(result.container.firstChild);
    }
  } else {
    surface.innerHTML = result.bodyHtml;
  }

  shadowRoot.appendChild(style);
  shadowRoot.appendChild(surface);
}

async function handleDocument(doc) {
  if (!doc || typeof doc !== "object") return;
  if (typeof doc.version === "number" && doc.version === lastVersion) return;
  lastVersion = typeof doc.version === "number" ? doc.version : lastVersion + 1;

  const seq = ++renderSeq;
  const content = doc.content;

  if (!content || content.kind !== "bytes" || !(content.bytes instanceof ArrayBuffer)) {
    updateMeta(doc.fileType, 0);
    setStatus(
      "error",
      copy(
        "Orca did not provide binary content for this file.",
        "Orca 未提供该文件的二进制内容。",
        "このファイルの中身を Orca から受け取れませんでした。",
      ),
    );
    return;
  }

  updateMeta(doc.fileType, content.bytes.byteLength);

  if (!normalizeFileType(doc.fileType)) {
    setStatus(
      "error",
      copy(
        `Unsupported Office format (${doc.fileType || "unknown"}). Supported: .docx, .docm, .xlsx, .xlsm, .pptx, .pptm.`,
        `不支持的 Office 格式（${doc.fileType || "未知"}）。支持：.docx、.docm、.xlsx、.xlsm、.pptx、.pptm。`,
        `対応していない Office 形式です（${doc.fileType || "不明"}）。対応形式：.docx、.docm、.xlsx、.xlsm、.pptx、.pptm`,
      ),
    );
    return;
  }

  const loadingTimer = setTimeout(() => {
    if (seq === renderSeq && statusEl.dataset.state !== "ready") {
      setStatus("loading", copy("Rendering preview…", "正在渲染预览…", "プレビューを作成しています…"));
    }
  }, 150);

  try {
    await rendererBundleReady;
    const result = await renderOfficeDocument({
      fileType: doc.fileType,
      bytes: content.bytes,
    });
    clearTimeout(loadingTimer);
    if (seq !== renderSeq) return;
    mountResult(result);
    updateMeta(doc.fileType, content.bytes.byteLength, result.slideCount || 0);
    setStatus("ready", "");
    viewportEl.scrollTop = 0;
    viewportEl.scrollLeft = 0;
    fitSlidesToViewport();
    requestAnimationFrame(() => fitSlidesToViewport());
  } catch (error) {
    clearTimeout(loadingTimer);
    if (seq !== renderSeq) return;
    const message = error instanceof Error ? error.message : String(error);
    setStatus("error", message || copy("Unable to preview this Office document.", "无法预览此 Office 文档。", "この Office 文書はプレビューできません。"));
  }
}

async function start() {
  applyToolbarLocale();
  const api = window.orca;
  if (!api || !api.document) {
    setStatus(
      "error",
      copy(
        "Orca custom editor API is unavailable in this frame.",
        "当前窗口未提供 Orca 自定义编辑器 API。",
        "この画面では Orca のカスタムエディター API を使えません。",
      ),
    );
    return;
  }

  setStatus("loading", copy("Loading document…", "正在加载文档…", "文書を読み込んでいます…"));
  await rendererBundleReady;
  api.document.onDidChange((doc) => {
    void handleDocument(doc);
  });
  api.document.get().then(
    (doc) => handleDocument(doc),
    (error) => {
      const message = error instanceof Error ? error.message : String(error);
      setStatus("error", message || copy("Failed to load document from Orca.", "从 Orca 加载文档失败。", "Orca から文書を読み込めませんでした。"));
    },
  );
}

void start();
