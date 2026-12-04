/**
 * Converts an Office Open XML container (docx / docm / xlsx / xlsm / pptx / pptm)
 * into sanitized markup and styles for Orca's isolated custom editor frame.
 *
 * Orca's isolated guest CSP sets `frame-src 'none'`, so previews render directly inside
 * a Shadow Root in the editor document rather than a nested iframe.
 */

import { xlsxBodyHtml, escapeHtml } from "./xlsx-html.mjs";

export { xlsxBodyHtml, escapeHtml };

/** One document that renders far past this stops the tab instead of the app. */
export const MAX_DOCUMENT_CHARACTERS = 48 * 1024 * 1024;

const EXTENSION_KIND_MAP = Object.freeze({
  docx: "docx",
  docm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
  pptx: "pptx",
  pptm: "pptx",
});

/**
 * Normalize an Orca `fileType` (or extension such as `.docx` / `DOCX`) into a renderer kind.
 * @param {unknown} fileType
 * @returns {'docx' | 'xlsx' | 'pptx' | null}
 */
export function normalizeFileType(fileType) {
  if (typeof fileType !== "string") return null;
  const cleaned = fileType.trim().replace(/^\.+/, "").toLowerCase();
  return EXTENSION_KIND_MAP[cleaned] ?? null;
}

/**
 * Convert ArrayBuffer / TypedArray into a Uint8Array and verify it is non-empty.
 * @param {unknown} input
 * @returns {Uint8Array}
 */
export function toUint8Array(input) {
  if (input instanceof Uint8Array) {
    if (input.byteLength === 0) throw new Error("This Office file is empty.");
    return input;
  }
  if (input instanceof ArrayBuffer) {
    if (input.byteLength === 0) throw new Error("This Office file is empty.");
    return new Uint8Array(input);
  }
  if (ArrayBuffer.isView(input)) {
    if (input.byteLength === 0) throw new Error("This Office file is empty.");
    return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  }
  throw new Error("Expected binary bytes for this Office document.");
}

export const PAGE_CSS = `
  :host {
    display: block;
    color-scheme: light;
    background: transparent;
    color: #1c1c1e;
    font-family: -apple-system, "SF Pro Text", "Helvetica Neue", "PingFang SC",
      "Hiragino Sans GB", "Microsoft YaHei", sans-serif;
    font-size: 14px;
    line-height: 1.5;
    min-height: 100%;
    box-sizing: border-box;
  }
  .office-surface {
    min-height: 100%;
    background: transparent;
    overflow-x: auto;
  }
  .office-page {
    box-sizing: border-box;
    max-width: 960px;
    margin: 0 auto;
    padding: 24px 28px 40px;
    background: #ffffff;
    min-height: 100%;
  }
  .office-meta { color: var(--op-muted, #6b6b70); font-size: 12px; margin: 0 0 16px; }
  .office-note { color: var(--op-muted, #6b6b70); font-size: 13px; }
  table { border-collapse: collapse; }
`;

export const DOCX_CSS = `
  .docx-wrapper { background: transparent !important; padding: 16px !important; }
  .docx-wrapper > section.docx {
    box-shadow: none !important;
    overflow: visible !important;
    margin: 0 auto 20px !important;
    padding: 24px 28px !important;
    min-height: 0 !important;
    width: auto !important;
    max-width: 960px;
    background: #ffffff;
    border: 1px solid #e3e3e8;
    border-radius: 8px;
  }
  .docx-wrapper > section.docx > article { font-size: 14px; }
  .docx table { border-collapse: collapse; }
  .docx td, .docx th { border-color: #d0d0d6; }
  img { max-width: 100%; height: auto; }
`;

export const XLSX_CSS = `
  .office-page { max-width: none; padding: 16px; background: transparent; }
  .sheet { margin: 0 0 28px; }
  .sheet > h2 {
    font-size: 13px;
    font-weight: 600;
    color: #3a3a3c;
    margin: 0 0 8px;
    padding: 4px 8px;
    background: #f4f4f6;
    border: 1px solid #e3e3e8;
    border-radius: 6px 6px 0 0;
    position: sticky;
    top: 0;
    z-index: 1;
  }
  .sheet-scroll {
    overflow-x: auto;
    border: 1px solid #e3e3e8;
    border-top: none;
    border-radius: 0 0 6px 6px;
    background: #ffffff;
  }
  .sheet table { width: auto; font-size: 12px; white-space: nowrap; }
  .sheet td, .sheet th { border: 1px solid #e3e3e8; padding: 3px 7px; vertical-align: top; }
  .sheet tr:first-child td { background: #fafafc; font-weight: 600; }
  .sheet-empty {
    color: #6b6b70;
    font-size: 13px;
    padding: 10px 12px;
    background: #ffffff;
    border: 1px solid #e3e3e8;
    border-top: none;
    border-radius: 0 0 6px 6px;
  }
`;

export const PPTX_CSS = `
  .office-page { max-width: none; padding: 16px; background: transparent; }
  .pptx-preview-wrapper {
    background: transparent !important;
    width: 100% !important;
    height: auto !important;
    overflow: visible !important;
    margin: 0 auto !important;
    padding: 16px 16px 32px !important;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 20px;
    box-sizing: border-box;
  }
  .pptx-slide-item {
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 6px;
    max-width: 100%;
  }
  .pptx-slide-stage {
    position: relative;
    overflow: hidden;
    border-radius: 4px;
    box-shadow: var(--op-slide-shadow, 0 2px 8px rgba(0, 0, 0, 0.14));
    background: #ffffff;
  }
  .pptx-preview-slide-wrapper {
    margin: 0 !important;
    transform-origin: 0 0;
  }
  .pptx-slide-caption {
    color: var(--op-muted, #6b6b70);
    font-size: 11px;
    line-height: 1.4;
    user-select: none;
  }
  img { max-width: 100%; }
`;

function detachedContainer() {
  if (typeof document === "undefined") {
    throw new Error("DOM rendering is only available in a browser environment.");
  }
  return document.createElement("div");
}

/** Strip dangerous elements/attributes before mounting rendered Office DOM. */
export function sanitizeRenderedTree(root) {
  const blockedTags = ["script", "iframe", "object", "embed", "form"];
  for (const tag of blockedTags) {
    for (const node of Array.from(root.querySelectorAll(tag))) {
      node.remove();
    }
  }
  for (const element of Array.from(root.querySelectorAll("*"))) {
    for (const attr of Array.from(element.attributes)) {
      const name = attr.name.toLowerCase();
      const value = attr.value.trim().toLowerCase();
      if (name.startsWith("on")) {
        element.removeAttribute(attr.name);
      } else if (
        (name === "href" || name === "src" || name === "xlink:href") &&
        value.startsWith("javascript:")
      ) {
        element.removeAttribute(attr.name);
      }
    }
  }
}

/** Replaces every `blob:` image URL with a data URL so images remain valid after cleanup. */
async function inlineBlobImages(host) {
  const images = Array.from(host.querySelectorAll("img"));
  await Promise.all(
    images.map(async (image) => {
      const source = image.getAttribute("src") ?? "";
      if (!source.startsWith("blob:")) return;
      try {
        const response = await fetch(source);
        const blob = await response.blob();
        image.setAttribute("src", await blobToDataUrl(blob));
      } catch {
        image.removeAttribute("src");
      }
    }),
  );
}

function blobToDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result ?? ""));
    reader.onerror = () => reject(reader.error ?? new Error("Failed to read blob"));
    reader.readAsDataURL(blob);
  });
}

function enforceMarkupLimit(html) {
  if (html.length > MAX_DOCUMENT_CHARACTERS) {
    const megabytes = Math.round(html.length / (1024 * 1024));
    throw new Error(
      `This document is too large to preview (${megabytes} MB of rendered markup).`,
    );
  }
}

/** Verify the buffer is a readable ZIP archive (OOXML container). */
async function assertZipContainer(bytes) {
  const { JSZip } = await import("./office.esm.mjs");
  try {
    return await JSZip.loadAsync(bytes);
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error);
    throw new Error(`This Office file is corrupted or not a valid OOXML package (${detail}).`);
  }
}

/** Word (.docx / .docm): render into a detached DOM container. */
export async function renderDocxContainer(bytes) {
  await assertZipContainer(bytes);
  const { renderDocx: renderAsync } = await import("./office.esm.mjs");
  const host = detachedContainer();
  const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  await renderAsync(data, host, undefined, {
    className: "docx",
    inWrapper: true,
    ignoreWidth: true,
    ignoreHeight: true,
    ignoreFonts: false,
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    experimental: true,
    useBase64URL: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: false,
    renderAltChunks: false,
  });
  await inlineBlobImages(host);
  sanitizeRenderedTree(host);
  enforceMarkupLimit(host.innerHTML);
  return host;
}

/**
 * Generators such as pptxgenjs list parts in `[Content_Types].xml` that the package does not
 * contain. Drop overrides pointing at missing parts so `pptx-preview` does not abort blank.
 */
export async function dropMissingContentTypeOverrides(JSZip, bytes, existingArchive = null) {
  const archive = existingArchive ?? (await JSZip.loadAsync(bytes));
  const contentTypes = archive.file("[Content_Types].xml");
  if (!contentTypes) return bytes;
  const xml = await contentTypes.async("string");
  const missing = new Set();
  for (const match of xml.matchAll(
    /<Override\b[^>]*\bPartName="([^"]+)"[^>]*\/?>/g,
  )) {
    const part = match[1].replace(/^\//, "");
    if (!archive.file(part)) missing.add(match[0]);
  }
  if (missing.size === 0) return bytes;
  let repaired = xml;
  for (const override of missing) repaired = repaired.replace(override, "");
  archive.file("[Content_Types].xml", repaired);
  return archive.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

function renderedAnything(host) {
  if (host.querySelector("img, canvas, svg") || host.textContent?.trim()) return true;
  return (host.innerHTML.match(/<div[^>]*slide/gi) ?? []).length > 0;
}

/**
 * Compute a downscale factor (`<= 1`) so a rendered slide fits the available viewport width
 * without upscaling raster canvas charts.
 * @param {number} baseWidth
 * @param {number} availableWidth
 * @returns {number}
 */
export function computeSlideScale(baseWidth, availableWidth) {
  if (!Number.isFinite(baseWidth) || baseWidth <= 0) return 1;
  if (!Number.isFinite(availableWidth) || availableWidth <= 0) return 1;
  return Math.min(1, availableWidth / baseWidth);
}

/**
 * Unwrap pptx-preview's fixed-size scrollbox and wrap each slide in a scalable stage + caption.
 * @param {HTMLElement} host
 * @returns {number} Total rendered slides
 */
export function preparePptxSlides(host) {
  const wrapper = host.querySelector(".pptx-preview-wrapper");
  if (wrapper) {
    wrapper.style.removeProperty("width");
    wrapper.style.removeProperty("height");
    wrapper.style.removeProperty("overflow");
    wrapper.style.removeProperty("overflow-y");
    wrapper.style.removeProperty("overflow-x");
    wrapper.style.removeProperty("background");
  }
  const slides = Array.from(host.querySelectorAll(".pptx-preview-slide-wrapper"));
  const total = slides.length;
  const doc = host.ownerDocument;
  slides.forEach((slide, index) => {
    const baseWidth = Number.parseFloat(slide.style.width) || 960;
    const baseHeight = Number.parseFloat(slide.style.height) || 540;
    const parent = slide.parentNode;
    if (!parent || !doc) return;

    const item = doc.createElement("section");
    item.className = "pptx-slide-item";
    item.dataset.slideIndex = String(index);
    item.dataset.baseWidth = String(baseWidth);
    item.dataset.baseHeight = String(baseHeight);

    const stage = doc.createElement("div");
    stage.className = "pptx-slide-stage";
    stage.style.width = `${baseWidth}px`;
    stage.style.height = `${baseHeight}px`;

    const caption = doc.createElement("div");
    caption.className = "pptx-slide-caption";
    caption.textContent = `${index + 1} / ${total}`;

    parent.insertBefore(item, slide);
    slide.style.margin = "0";
    stage.appendChild(slide);
    item.appendChild(stage);
    item.appendChild(caption);
  });
  return total;
}

/** PowerPoint (.pptx / .pptm): render into a detached DOM container (preserving canvas charts). */
export async function renderPptxContainer(bytes) {
  const archive = await assertZipContainer(bytes);
  const { createPptxPreviewer: init, JSZip } = await import("./office.esm.mjs");
  const repaired = await dropMissingContentTypeOverrides(JSZip, bytes, archive);
  const host = detachedContainer();
  // Omit `height` so pptx-preview renders all slides in a vertical flow instead of a 540px inner scrollbox.
  const previewer = init(host, { width: 960 });
  const data = repaired.buffer.slice(
    repaired.byteOffset,
    repaired.byteOffset + repaired.byteLength,
  );
  await previewer.preview(data);
  await inlineBlobImages(host);
  sanitizeRenderedTree(host);
  preparePptxSlides(host);
  if (!renderedAnything(host)) {
    throw new Error("This presentation could not be read.");
  }
  enforceMarkupLimit(host.innerHTML);
  return host;
}

/**
 * Dispatch an Office bytes payload by `fileType` and return `{ kind, css, bodyHtml, container?, slideCount? }`.
 * For `xlsx`/`xlsm`, works in both browsers and plain Node.js.
 * For `docx`/`docm` and `pptx`/`pptm`, also returns the sanitized DOM `container` so canvas elements
 * (such as PowerPoint charts) can be mounted live without losing bitmaps.
 *
 * @param {{ fileType: unknown, bytes: ArrayBuffer | Uint8Array, parseXml?: (text: string) => any }} input
 * @returns {Promise<{ kind: 'docx' | 'xlsx' | 'pptx', css: string, bodyHtml: string, container?: HTMLElement, slideCount?: number }>}
 */
export async function renderOfficeDocument(input) {
  const kind = normalizeFileType(input?.fileType);
  if (!kind) {
    const label = typeof input?.fileType === "string" && input.fileType.trim()
      ? `.${input.fileType.trim().replace(/^\.+/, "")}`
      : "unknown";
    throw new Error(
      `Unsupported Office file type (${label}). Supported formats: .docx, .docm, .xlsx, .xlsm, .pptx, .pptm.`,
    );
  }
  const bytes = toUint8Array(input.bytes);

  if (kind === "xlsx") {
    try {
      const bodyHtml = await xlsxBodyHtml(bytes, { parseXml: input.parseXml });
      enforceMarkupLimit(bodyHtml);
      return { kind, css: `${PAGE_CSS}\n${XLSX_CSS}`, bodyHtml };
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`Failed to read spreadsheet: ${message}`);
    }
  }

  if (kind === "docx") {
    const container = await renderDocxContainer(bytes);
    return {
      kind,
      css: `${PAGE_CSS}\n${DOCX_CSS}`,
      bodyHtml: container.innerHTML,
      container,
    };
  }

  const container = await renderPptxContainer(bytes);
  const slideCount = container.querySelectorAll(".pptx-slide-item").length;
  return {
    kind,
    css: `${PAGE_CSS}\n${PPTX_CSS}`,
    bodyHtml: container.innerHTML,
    container,
    slideCount,
  };
}
