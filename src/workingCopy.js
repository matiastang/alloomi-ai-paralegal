// Shared holder for the SuperDoc-edited working copy.
//
// The 处理结果 (working) view is a live SuperDoc editor. Two sources update
// this store:
//   1. Issue actions (采纳/编辑/驳回) rebuild the docx from the contract
//      model and replace the editor content — the store resets to that
//      baseline and becomes clean.
//   2. Direct edits inside SuperDoc are debounce-exported here so the
//      review package can ship exactly what the user sees.
//
// The export flow (reviewPackage.js) reads the latest blob for the
// 修订版 Word file, falling back to the model-built doc when the user
// never opened the working view.

let latestBlob = null;
let dirty = false;

// Baseline after a model rebuild: content matches issue state exactly.
export function resetWorkingCopy(blob) {
  latestBlob = blob;
  dirty = false;
}

// Mark that the user typed in the editor (cheap; runs on every update).
export function markWorkingCopyDirty() {
  dirty = true;
}

// Latest debounced export of the live editor content.
export function setWorkingCopyBlob(blob) {
  latestBlob = blob;
}

export function getWorkingCopyBlob() {
  return latestBlob;
}

export function isWorkingCopyDirty() {
  return dirty;
}
