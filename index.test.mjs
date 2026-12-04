import test from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

import { JSZip } from "./editor/office.esm.mjs";
import { columnIndex, xlsxBodyHtml } from "./editor/xlsx-html.mjs";
import {
  PPTX_CSS,
  computeSlideScale,
  dropMissingContentTypeOverrides,
  normalizeFileType,
  preparePptxSlides,
  renderOfficeDocument,
} from "./editor/office-html.mjs";

const PLUGIN_DIR = path.dirname(fileURLToPath(import.meta.url));

/** Build a real minimal OOXML workbook (.xlsx/.xlsm) ZIP buffer in memory. */
async function buildSampleXlsxBytes() {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`,
  );
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="收支明细" sheetId="1" r:id="rId1"/>
    <sheet name="Empty Sheet" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`,
  );
  zip.file(
    "xl/sharedStrings.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
  <si><t>收支类型</t></si>
  <si><t>日期</t></si>
  <si><r><t>&lt;script&gt;alert("xss")&lt;/script&gt;</t></r></si>
</sst>`,
  );
  zip.file(
    "xl/styles.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="0.00%"/>
  </numFmts>
  <fonts count="2">
    <font><name val="Calibri"/></font>
    <font><b/><name val="Calibri"/></font>
  </fonts>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0"/>
    <xf numFmtId="14" fontId="1"><alignment horizontal="right"/></xf>
    <xf numFmtId="164" fontId="0"/>
  </cellXfs>
</styleSheet>`,
  );
  zip.file(
    "xl/worksheets/sheet1.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1" t="inlineStr"><is><t>完成率</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>2</v></c>
      <c r="B2" s="1"><v>45658</v></c>
      <c r="C2" s="2"><v>0.125</v></c>
      <c r="D2" t="b"><v>1</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Merged Header</t></is></c>
      <c r="B3"/>
      <c r="D3" t="b"><v>0</v></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A3:B3"/>
  </mergeCells>
</worksheet>`,
  );
  zip.file(
    "xl/worksheets/sheet2.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData/>
</worksheet>`,
  );
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

test("manifest conforms to Orca v2 customEditors schema and declares existing assets", () => {
  const manifestPath = path.join(PLUGIN_DIR, "orca-plugin.json");
  const manifest = JSON.parse(readFileSync(manifestPath, "utf8"));

  assert.equal(manifest.manifestVersion, 2);
  assert.equal(manifest.execution, "sandboxed-ui");
  assert.equal(manifest.id, "office-preview");
  assert.equal(manifest.engines?.orca, ">=1.4.248");
  assert.equal("publisher" in manifest, false);
  assert.equal("pluginApi" in manifest, false);
  assert.equal("capabilities" in manifest, false);

  assert.equal(Array.isArray(manifest.contributes?.customEditors), true);
  assert.equal(manifest.contributes.customEditors.length, 1);

  const editor = manifest.contributes.customEditors[0];
  assert.equal(editor.id, "office-preview");
  assert.equal(editor.title, "Office Preview");
  assert.deepEqual(editor.extensions, [
    ".docx",
    ".docm",
    ".xlsx",
    ".xlsm",
    ".pptx",
    ".pptm",
  ]);
  assert.equal(editor.entry, "editor/index.html");
  assert.equal(editor.priority, "default");
  assert.equal(editor.contentKind, "bytes");
  assert.equal(editor.frame, "isolated");

  for (const rel of [
    "assets/icon.png",
    "assets/cover.png",
    "editor/index.html",
    "editor/main.mjs",
    "editor/office-html.mjs",
    "editor/xlsx-html.mjs",
    "editor/office.esm.mjs",
  ]) {
    assert.equal(existsSync(path.join(PLUGIN_DIR, rel)), true, `missing ${rel}`);
  }
});

test("normalizeFileType dispatches all six Office Open XML formats and rejects others", () => {
  assert.equal(normalizeFileType("docx"), "docx");
  assert.equal(normalizeFileType(".DOCM"), "docx");
  assert.equal(normalizeFileType("xlsx"), "xlsx");
  assert.equal(normalizeFileType(".xlsm"), "xlsx");
  assert.equal(normalizeFileType("pptx"), "pptx");
  assert.equal(normalizeFileType(".PPTM"), "pptx");

  for (const unsupported of ["doc", "xls", "ppt", "pdf", "txt", "", null, undefined]) {
    assert.equal(normalizeFileType(unsupported), null);
  }
});

test("columnIndex converts Excel column letters accurately", () => {
  assert.equal(columnIndex("A1"), 0);
  assert.equal(columnIndex("Z9"), 25);
  assert.equal(columnIndex("AA1"), 26);
  assert.equal(columnIndex("AB12"), 27);
});

test("xlsxBodyHtml and renderOfficeDocument parse real OOXML workbook bytes", async () => {
  const bytes = await buildSampleXlsxBytes();
  const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);

  const html = await xlsxBodyHtml(bytes);
  assert.match(html, /<h2>收支明细<\/h2>/);
  assert.match(html, /收支类型/);
  assert.match(html, /日期/);
  assert.match(html, /完成率/);
  assert.match(html, /&lt;script&gt;alert\(&quot;xss&quot;\)&lt;\/script&gt;/);
  assert.doesNotMatch(html, /<script>/);
  assert.match(html, /2025-01-01/);
  assert.match(html, /12\.5%/);
  assert.match(html, />TRUE</);
  assert.match(html, />FALSE</);
  assert.match(html, /colspan="2"/);
  assert.match(html, /<h2>Empty Sheet<\/h2><div class="sheet-empty">This sheet is empty\.<\/div>/);

  for (const fileType of ["xlsx", "xlsm"]) {
    const rendered = await renderOfficeDocument({ fileType, bytes: arrayBuffer });
    assert.equal(rendered.kind, "xlsx");
    assert.match(rendered.css, /\.sheet/);
    assert.match(rendered.bodyHtml, /收支明细/);
  }
});

test("dropMissingContentTypeOverrides strips dangling overrides from pptx packages", async () => {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
</Types>`,
  );
  zip.file("ppt/slides/slide1.xml", "<p:sld/>");
  const original = await zip.generateAsync({ type: "uint8array" });

  const repairedBytes = await dropMissingContentTypeOverrides(JSZip, original);
  const repairedZip = await JSZip.loadAsync(repairedBytes);
  const repairedXml = await repairedZip.file("[Content_Types].xml").async("string");

  assert.match(repairedXml, /slide1\.xml/);
  assert.doesNotMatch(repairedXml, /slideMaster2\.xml/);
});

test("renderOfficeDocument handles corrupted, empty, and unsupported inputs cleanly", async () => {
  const corrupt = new Uint8Array([0x00, 0x01, 0x02, 0x03, 0xff]).buffer;

  await assert.rejects(
    () => renderOfficeDocument({ fileType: "xlsx", bytes: corrupt }),
    /Failed to read spreadsheet/,
  );

  await assert.rejects(
    () => renderOfficeDocument({ fileType: "docx", bytes: corrupt }),
    /corrupted or not a valid OOXML package/,
  );

  await assert.rejects(
    () => renderOfficeDocument({ fileType: "pptx", bytes: corrupt }),
    /corrupted or not a valid OOXML package/,
  );

  await assert.rejects(
    () => renderOfficeDocument({ fileType: "docx", bytes: new ArrayBuffer(0) }),
    /empty/i,
  );

  await assert.rejects(
    () => renderOfficeDocument({ fileType: "doc", bytes: corrupt }),
    /Unsupported Office file type/,
  );

  // Valid ZIP with missing workbook.xml
  const emptyZip = await new JSZip().generateAsync({ type: "uint8array" });
  await assert.rejects(
    () => renderOfficeDocument({ fileType: "xlsx", bytes: emptyZip }),
    /Missing part: xl\/workbook\.xml/,
  );

  // Valid ZIP with malformed workbook.xml
  const badXmlZip = new JSZip();
  badXmlZip.file("xl/workbook.xml", "<workbook><sheets></workbook>");
  const badXmlBytes = await badXmlZip.generateAsync({ type: "uint8array" });
  await assert.rejects(
    () => renderOfficeDocument({ fileType: "xlsx", bytes: badXmlBytes }),
    /Malformed XML: xl\/workbook\.xml/,
  );
});

test("computeSlideScale shrinks slides for narrow panes without upscaling wide panes", () => {
  assert.equal(computeSlideScale(960, 708), 708 / 960);
  assert.equal(computeSlideScale(960, 960), 1);
  assert.equal(computeSlideScale(960, 1440), 1);
  assert.equal(computeSlideScale(0, 700), 1);
  assert.equal(computeSlideScale(960, 0), 1);
});

test("preparePptxSlides unwraps fixed scrollbox and wraps every slide with stage and caption", () => {
  function makeNode(tagName, ownerDocument) {
    const styleMap = new Map();
    const style = new Proxy(
      {
        removeProperty(prop) {
          styleMap.delete(prop);
        },
        getPropertyValue(prop) {
          return styleMap.get(prop) ?? "";
        },
      },
      {
        get(target, prop) {
          if (prop in target) return target[prop];
          return styleMap.get(String(prop)) ?? "";
        },
        set(_target, prop, value) {
          styleMap.set(String(prop), String(value));
          return true;
        },
      },
    );
    const node = {
      tagName: tagName.toUpperCase(),
      className: "",
      dataset: {},
      textContent: "",
      style,
      parentNode: null,
      children: [],
      ownerDocument,
      appendChild(child) {
        if (child.parentNode) {
          const i = child.parentNode.children.indexOf(child);
          if (i >= 0) child.parentNode.children.splice(i, 1);
        }
        child.parentNode = this;
        this.children.push(child);
        return child;
      },
      insertBefore(newNode, refNode) {
        if (newNode.parentNode) {
          const i = newNode.parentNode.children.indexOf(newNode);
          if (i >= 0) newNode.parentNode.children.splice(i, 1);
        }
        const idx = this.children.indexOf(refNode);
        newNode.parentNode = this;
        if (idx >= 0) this.children.splice(idx, 0, newNode);
        else this.children.push(newNode);
        return newNode;
      },
      querySelector(sel) {
        return this.querySelectorAll(sel)[0] ?? null;
      },
      querySelectorAll(sel) {
        const cls = sel.startsWith(".") ? sel.slice(1) : sel;
        const hits = [];
        const walk = (el) => {
          for (const child of el.children) {
            if (child.className.split(/\s+/).includes(cls)) hits.push(child);
            walk(child);
          }
        };
        walk(this);
        return hits;
      },
    };
    return node;
  }

  const fakeDoc = { createElement: (tag) => makeNode(tag, fakeDoc) };
  const host = fakeDoc.createElement("div");
  const wrapper = fakeDoc.createElement("div");
  wrapper.className = "pptx-preview-wrapper";
  wrapper.style.width = "960px";
  wrapper.style.height = "540px";
  wrapper.style["overflow-y"] = "auto";
  wrapper.style.background = "#000";
  host.appendChild(wrapper);

  for (let i = 0; i < 3; i++) {
    const slide = fakeDoc.createElement("div");
    slide.className = `pptx-preview-slide-wrapper pptx-preview-slide-wrapper-${i}`;
    slide.style.width = "960px";
    slide.style.height = "540px";
    slide.style.margin = "0 auto 10px";
    wrapper.appendChild(slide);
  }

  const count = preparePptxSlides(host);
  assert.equal(count, 3);
  assert.equal(wrapper.style.getPropertyValue("height"), "");
  assert.equal(wrapper.style.getPropertyValue("overflow-y"), "");
  assert.equal(wrapper.style.getPropertyValue("width"), "");

  const items = host.querySelectorAll(".pptx-slide-item");
  assert.equal(items.length, 3);
  assert.equal(items[0].dataset.baseWidth, "960");
  assert.equal(items[0].dataset.baseHeight, "540");
  assert.equal(items[0].querySelector(".pptx-slide-caption").textContent, "1 / 3");
  assert.equal(items[2].querySelector(".pptx-slide-caption").textContent, "3 / 3");
  assert.equal(items[0].querySelector(".pptx-preview-slide-wrapper").style.margin, "0");

  // Guard against re-introducing pptx-preview's fixed-height inner scrollbox.
  assert.match(PPTX_CSS, /height:\s*auto\s*!important/);
  assert.match(PPTX_CSS, /overflow:\s*visible\s*!important/);
  const source = readFileSync(path.join(PLUGIN_DIR, "editor/office-html.mjs"), "utf8");
  assert.doesNotMatch(source, /init\(host,\s*\{[^}]*\bheight\s*:/);
});
