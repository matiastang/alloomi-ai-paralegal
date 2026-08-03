// Docxodus revision-rendering spike.
// Verifies, against the real working doc built by the app's own pipeline:
//   A. convertDocxToHtml with renderTrackedChanges → redline HTML (ins/del visible)
//   B. session renderBlock (the editor's render path) with default settings
//      vs trackedChanges:"render_inline" → are EXISTING revisions visible?
//   C. render_inline session mutation → save → real w:ins/w:del authored?
import { Packer } from "docx";
import JSZip from "jszip";
import { buildWorkingDoc } from "../src/contractVersions.js";
import { EVIDENCE } from "../src/contractDocument.js";

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

// 1. Build the working doc with every issue accepted → full of w:ins/w:del.
const issues = Object.keys(EVIDENCE).map((id) => ({
  id,
  status: "已采纳",
  evidence: EVIDENCE[id],
  recommendation: `【改】${id} 的建议替换文本`,
}));
const blob = await Packer.toBlob(buildWorkingDoc(issues));
const bytes = new Uint8Array(await blob.arrayBuffer());
console.log(`working doc: ${bytes.length} bytes`);

// 2. Load the .NET WASM bridge (same way src/docxodusBridge.js does).
const base = new URL("../node_modules/docxodus/dist/wasm/_framework/", import.meta.url);
const { dotnet } = await import(new URL("dotnet.js", base).href);
const { getAssemblyExports, getConfig } = await dotnet
  .withDiagnosticTracing(false)
  .create();
const config = getConfig();
const asm = await getAssemblyExports(config.mainAssemblyName);
const bridge = asm.DocxodusWasm;
console.log("WASM runtime loaded");

// --- Test A: read-only conversion with renderTrackedChanges ---------------
const htmlA = bridge.DocumentConverter.ConvertDocxToHtmlComplete(
  bytes, "T", "docx-", true, "", -1, "comment-", 0, 1.0, "page-",
  false, 0, "annot-", false, false, /* renderTrackedChanges */ true,
  /* showDeletedContent */ true, /* renderMoveOperations */ true,
  false, null, false,
);
const hasDelStyleA = /text-decoration[^;"]*(line-through)|<del|class="[^"]*del/.test(htmlA);
const hasOldTextA = htmlA.includes("除非任一方提前通知");
const hasNewTextA = htmlA.includes("【改】ISS-005");
console.log("\n=== A. convertDocxToHtml renderTrackedChanges ===");
console.log("has del/strikethrough markup:", hasDelStyleA);
console.log("deleted evidence visible:", hasOldTextA);
console.log("inserted recommendation visible:", hasNewTextA);

// --- Test B: session renderBlock (the DocxEditor render path) -------------
// Project() returns { markdown } with inline {#kind:scope:unid} anchors.
function anchorFor(handle, needle) {
  const { markdown } = JSON.parse(bridge.DocxSessionBridge.Project(handle));
  for (const line of markdown.split("\n")) {
    if (line.includes(needle)) {
      const m = line.match(/\{#([a-z]+:[a-z]+:[0-9a-f]+)\}/);
      if (m) return m[1];
    }
  }
  return null;
}

function renderBlockSample(settingsJson, label) {
  const handle = bridge.DocxSessionBridge.OpenSession(bytes, settingsJson);
  // ISS-005's block carries its revision; in accept mode only the inserted
  // text is visible, so search for either side of the change.
  const anchor =
    anchorFor(handle, "【改】ISS\\-005") ?? anchorFor(handle, "自动续展");
  if (!anchor) {
    console.log(`\n=== B. ${label}: ISS-005 anchor not found`);
    bridge.DocxSessionBridge.CloseSession(handle);
    return;
  }
  const html = bridge.DocxSessionBridge.RenderBlockHtml(handle, anchor, "docx-", false);
  console.log(`\n=== B. renderBlock @ ${label} (anchor ${anchor}) ===`);
  console.log("deleted evidence visible:", html.includes("除非任一方提前通知"));
  console.log("inserted recommendation visible:", html.includes("【改】ISS-005"));
  console.log("has ins/del/strike markup:",
    /<ins|<del|line-through|class="[^"]*(ins|del)/.test(html));
  bridge.DocxSessionBridge.CloseSession(handle);
}
// default editor settings (what DocxEditor.open hardcodes today)
await renderBlockSample('{"emitMarkdownPatch":false}', "accept (editor default)");
// revision-aware settings
await renderBlockSample(
  '{"emitMarkdownPatch":false,"trackedChanges":"render_inline","revisionAuthor":"法务 Owner"}',
  "render_inline",
);

// --- Test C: does a render_inline mutation write real w:ins/w:del? --------
const handleC = bridge.DocxSessionBridge.OpenSession(
  bytes,
  '{"emitMarkdownPatch":false,"trackedChanges":"render_inline","revisionAuthor":"法务 Owner"}',
);
const anchorC = anchorFor(handleC, "故障应急预案");
console.log("\n=== C. mutation under render_inline ===");
if (!anchorC) {
  console.log("no plain block found to edit");
} else {
  const edit = JSON.parse(
    bridge.DocxSessionBridge.ReplaceText(handleC, anchorC, "3.3 【人工直接编辑】乙方应建立故障应急预案。"),
  );
  console.log("replace ok:", !edit.error, edit.error ?? "");
  const saved = bridge.DocxSessionBridge.Save(handleC);
  const zip = await JSZip.loadAsync(saved);
  const xml = await zip.file("word/document.xml").async("string");
  const insMatch = xml.match(/<w:ins\b[^>]*w:author="([^"]*)"/);
  console.log("saved doc has w:ins:", Boolean(insMatch), insMatch ? `author=${insMatch[1]}` : "");
  console.log("saved doc has w:del:", /<w:del\b/.test(xml));
  console.log("人工编辑文本 inside w:ins:",
    new RegExp(`<w:ins\\b[^>]*>[\\s\\S]{0,400}人工直接编辑`).test(xml));
}
bridge.DocxSessionBridge.CloseSession(handleC);
console.log("\nspike done");
process.exit(0);
