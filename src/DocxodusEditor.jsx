// Thin React wrapper around the docxodus DocxEditor block editor.
//
// Why not DocxEditor.open()? It hardcodes the session settings to
// `{"emitMarkdownPatch":false}` — i.e. trackedChanges "accept" — so direct
// edits would be baked in silently. We replicate open()'s exact sequence
// (verified against docxodus@9.0.0 dist/editor.js) but open the session
// with trackedChanges:"render_inline" + revisionAuthor, so every edit is
// written as a real Word revision (w:del/w:ins) authored by the legal
// owner. Constructor and the refresh/mount helpers are TS-private only —
// plain methods at runtime. docxodus is pinned to 9.0.0 for this reason.
import { useEffect, useRef } from "react";
import { DocxEditor } from "docxodus";
import { loadDocxodusBridge } from "./docxodusBridge.js";

function openRevisionEditor(container, bytes, bridge, { scale, revisionAuthor, onEdit }) {
  const handle = bridge.DocxSessionBridge.OpenSession(
    bytes,
    JSON.stringify({
      emitMarkdownPatch: false,
      trackedChanges: "render_inline",
      revisionAuthor,
    }),
  );
  const opts = {
    cssPrefix: "docx-",
    fabricateClasses: false,
    editable: true,
    paginated: true,
    scale,
    headerFooter: false,
    onEdit,
  };
  const editor = new DocxEditor(container, bridge, handle, opts);
  editor.refreshAnchorMap();
  // Initial paint — same completeArgs() as DocxEditor.open (tracked changes
  // NOT rendered here: this is the editing surface, shown in final state;
  // the 修订标记 toggle renders them via renderRedlineHtml instead).
  const fullHtml = bridge.DocumentConverter.ConvertDocxToHtmlComplete(
    bytes, "Document", "docx-", false, "", -1, "comment-",
    /* paginationMode */ 1, /* paginationScale */ scale, "page-",
    false, 0, "annot-",
    /* renderFootnotesAndEndnotes */ true, /* renderHeadersAndFooters */ true,
    /* renderTrackedChanges */ false, true, true, false, null,
    /* stampAnchors */ true,
  );
  editor.mountPaginated(fullHtml);
  editor.syncRegionToBody();
  return editor;
}

export function DocxodusEditor({ bytes, scale = 1, revisionAuthor, onReady, onEdit, className }) {
  const hostRef = useRef(null);
  const editorRef = useRef(null);

  useEffect(() => {
    const host = hostRef.current;
    if (!host || !bytes) return undefined;

    let cancelled = false;
    let editor = null;

    loadDocxodusBridge()
      .then((bridge) => {
        if (cancelled) return;
        editor = openRevisionEditor(host, bytes, bridge, {
          scale,
          revisionAuthor,
          onEdit: (info) => onEdit?.(editorRef.current, info),
        });
        editorRef.current = editor;
        onReady?.(editor);
      })
      .catch((error) => {
        if (cancelled) return;
        console.error("Docxodus 编辑器加载失败", error);
        host.innerHTML = "";
        const note = document.createElement("div");
        note.className = "hf-doc-error";
        note.textContent = `合同编辑器加载失败：${
          error && error.message ? error.message : error
        }`;
        host.appendChild(note);
      });

    return () => {
      cancelled = true;
      editorRef.current = null;
      if (editor) {
        try {
          editor.close();
        } catch (error) {
          console.error("Docxodus 编辑器关闭失败", error);
        }
      }
    };
    // Mount once per bytes identity — the parent controls remounts.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [bytes, scale]);

  return <div ref={hostRef} className={className} />;
}
