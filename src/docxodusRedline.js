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

// Paginated variant for the 红线2 comparison view: page boxes + tracked
// changes. The output carries #pagination-staging / #pagination-container
// and must be flowed into pages with docxodus's paginateHtml().
export function renderRedlinePaginatedHtml(bridge, bytes, title = "红线") {
  return bridge.DocumentConverter.ConvertDocxToHtmlComplete(
    bytes,
    title,
    "docx-",
    true, // fabricateClasses
    "",
    -1,
    "comment-",
    1, // paginationMode: Paginated
    1.0,
    "page-",
    false,
    0,
    "annot-",
    false,
    false,
    true, // renderTrackedChanges
    true, // showDeletedContent
    true, // renderMoveOperations
    false,
    null,
    false,
  );
}

// The generated <style> block opens with bare `body { … }` / `span { … }`
// rules. Injected into the app document they would leak onto our own UI, so
// scope them to the view container. The remaining rules are already
// class-prefixed (p.docx-xxx / span.docx-xxx / page-xxx).
export function scopeDocxodusCss(html, scopeClass) {
  return html.replace(/<style>([\s\S]*?)<\/style>/, (_match, css) => {
    const scoped = css
      .replace(/body\s*\{/g, `.${scopeClass} {`)
      .replace(/span\s*\{/g, `.${scopeClass} span {`);
    return `<style>${scoped}</style>`;
  });
}

