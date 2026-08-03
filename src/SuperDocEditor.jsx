// Thin React wrapper around the SuperDoc core editor (no @superdoc-dev/react,
// so we control the lifecycle and stay decoupled from React version support).
//
// Lifecycle contract:
//   - Mounts once per host element; `file` must be ready before first render
//     (the parent gates on the blob being built).
//   - Later `file` changes swap content via replaceFile() — no remount, so
//     the editor surface (and its scroll position) survives issue actions.
//   - Zoom follows the workspace zoom control.
import { useEffect, useRef } from "react";
import { SuperDoc } from "superdoc";
import "superdoc/style.css";

export function SuperDocEditor({
  file,
  documentMode = "suggesting",
  user,
  zoom,
  onReady,
  onUserEdit,
  onDocumentReplaced,
  className,
}) {
  const hostRef = useRef(null);
  const superdocRef = useRef(null);
  const readyRef = useRef(false);
  const lastFileRef = useRef(file);
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;

  useEffect(() => {
    const host = hostRef.current;
    if (!host || !file) return undefined;

    const superdoc = new SuperDoc({
      selector: host,
      document: file,
      // suggesting: every direct edit becomes a tracked change authored by
      // the current user, so the exported docx stays a proper redline.
      documentMode,
      user,
      // Contained mode: SuperDoc propagates height:100% through its DOM and
      // scrolls the document internally. The default ("natural") mode grows
      // to the document's full height and expects an outer scroller, which
      // our overflow:hidden panel clips — the doc would render but never
      // scroll. Requires the host to have a definite height (flex chain
      // from .hf-document-area's grid row).
      contained: true,
      // The app owns the chrome (toolbar, panels) — SuperDoc only renders
      // the document surface.
      ui: false,
    });
    superdocRef.current = superdoc;

    superdoc.on("ready", () => {
      readyRef.current = true;
      if (zoomRef.current) superdoc.setZoom(zoomRef.current);
      onReady?.(superdoc);
    });
    superdoc.on("editor-update", () => onUserEdit?.(superdoc));
    superdoc.on("document-replaced", () => onDocumentReplaced?.(superdoc));
    superdoc.on("exception", (payload) => {
      console.error("SuperDoc exception", payload);
    });

    return () => {
      readyRef.current = false;
      superdocRef.current = null;
      superdoc.destroy();
    };
    // Mount once — document updates flow through replaceFile below.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Swap content when a rebuilt working-copy blob arrives.
  useEffect(() => {
    if (!file || file === lastFileRef.current) return;
    lastFileRef.current = file;
    const superdoc = superdocRef.current;
    if (superdoc && readyRef.current) {
      superdoc.replaceFile(file);
    }
  }, [file]);

  // Follow the workspace zoom control.
  useEffect(() => {
    const superdoc = superdocRef.current;
    if (superdoc && readyRef.current && zoom) {
      superdoc.setZoom(zoom);
    }
  }, [zoom]);

  return <div ref={hostRef} className={className} />;
}
