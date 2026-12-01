import { normalizeFileType, renderOfficeDocument } from "./office-html.mjs";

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

function isZhLocale() {
  const loc = String(window.orca?.locale || navigator.language || "").toLowerCase();
  return loc.startsWith("zh");
}

function copy(en, zh) {
  return isZhLocale() ? zh : en;
}

function applyToolbarLocale() {
  if (readonlyEl) {
    readonlyEl.textContent = copy("Read-only preview", "只读预览");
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

function updateMeta(fileType, byteLength) {
  const cleaned =
    typeof fileType === "string" && fileType.trim()
      ? fileType.trim().replace(/^\.+/, "").toUpperCase()
      : "OFFICE";
  badgeEl.textContent = cleaned;
  sizeEl.textContent = typeof byteLength === "number" ? formatBytes(byteLength) : "";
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
    setStatus("error", copy("Orca did not provide binary content for this file.", "Orca 未提供该文件的二进制内容。"));
    return;
  }

  updateMeta(doc.fileType, content.bytes.byteLength);

  if (!normalizeFileType(doc.fileType)) {
    setStatus(
      "error",
      copy(
        `Unsupported Office format (${doc.fileType || "unknown"}). Supported: .docx, .docm, .xlsx, .xlsm, .pptx, .pptm.`,
        `不支持的 Office 格式（${doc.fileType || "未知"}）。支持：.docx、.docm、.xlsx、.xlsm、.pptx、.pptm。`,
      ),
    );
    return;
  }

  const loadingTimer = setTimeout(() => {
    if (seq === renderSeq && statusEl.dataset.state !== "ready") {
      setStatus("loading", copy("Rendering preview…", "正在渲染预览…"));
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
    setStatus("ready", "");
  } catch (error) {
    clearTimeout(loadingTimer);
    if (seq !== renderSeq) return;
    const message = error instanceof Error ? error.message : String(error);
    setStatus("error", message || copy("Unable to preview this Office document.", "无法预览此 Office 文档。"));
  }
}

async function start() {
  applyToolbarLocale();
  const api = window.orca;
  if (!api || !api.document) {
    setStatus("error", copy("Orca custom editor API is unavailable in this frame.", "当前窗口未提供 Orca 自定义编辑器 API。"));
    return;
  }

  setStatus("loading", copy("Loading document…", "正在加载文档…"));
  await rendererBundleReady;
  api.document.onDidChange((doc) => {
    void handleDocument(doc);
  });
  api.document.get().then(
    (doc) => handleDocument(doc),
    (error) => {
      const message = error instanceof Error ? error.message : String(error);
      setStatus("error", message || copy("Failed to load document from Orca.", "从 Orca 加载文档失败。"));
    },
  );
}

void start();
