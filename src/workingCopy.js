// Shared holder for the edited working copy.
//
// The 处理结果 (working) view is a live Docxodus editor. Two sources update
// this store:
//   1. Issue actions (采纳/编辑/驳回) rebuild the docx from the contract
//      model and reload the editor — the store resets to that baseline
//      and becomes clean.
//   2. Direct edits inside the editor are debounce-saved here so the
//      review package can ship exactly what the user sees.
//
// The export flow (reviewPackage.js) reads the latest blob for the
// 修订版 Word file, falling back to the model-built doc when the user
// never opened the working view.

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

let latestBlob = null;
let dirty = false;

// Baseline after a model rebuild: content matches issue state exactly.
export function resetWorkingCopy(blob) {
  latestBlob = blob;
  dirty = false;
}

// Mark that the user edited in the editor (cheap; runs on every commit).
export function markWorkingCopyDirty() {
  dirty = true;
}

// Latest debounced save of the live editor content. `bytes` is the
// Uint8Array returned by DocxEditor.save().
export function setWorkingCopyBytes(bytes) {
  latestBlob = new Blob([bytes], { type: DOCX_MIME });
}

export function getWorkingCopyBlob() {
  return latestBlob;
}

export function isWorkingCopyDirty() {
  return dirty;
}
