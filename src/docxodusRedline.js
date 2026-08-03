// Redline HTML rendering via the docxodus WASM bridge.
//
// ConvertDocxToHtmlComplete is positional — this mirrors the argument order
// from docxodus's own index.js, with renderTrackedChanges flipped on and
// fabricated CSS classes (self-contained <style>, safe to inject as a full
// HTML document, e.g. into an iframe srcdoc).
export function renderRedlineHtml(bridge, bytes, title = "修订标记") {
  return bridge.DocumentConverter.ConvertDocxToHtmlComplete(
    bytes,
    title,
    "docx-", // cssPrefix
    true, // fabricateClasses — emits a <style> block, no external CSS needed
    "", // additionalCss
    -1, // commentRenderMode: Disabled
    "comment-",
    0, // paginationMode: None (continuous)
    1.0,
    "page-",
    false, // renderAnnotations
    0, // annotationLabelMode
    "annot-",
    false, // renderFootnotesAndEndnotes
    false, // renderHeadersAndFooters
    true, // renderTrackedChanges ← the whole point: ins/del become visible
    true, // showDeletedContent (strikethrough)
    true, // renderMoveOperations
    false, // renderUnsupportedContentPlaceholders
    null, // documentLanguage
    false, // stampAnchors
  );
}
