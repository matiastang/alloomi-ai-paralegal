// Singleton loader for the docxodus .NET WASM runtime bridge.
//
// The npm package's own initialize() keeps the runtime private, but
// DocxEditor.open() needs the raw bridge object — so we load the runtime
// ourselves exactly the way the package does (dynamic import of
// _framework/dotnet.js) and expose the two interop classes the editor
// consumes. The WASM assets are served by the docxodus-wasm vite plugin.

let bridgePromise = null;

export function loadDocxodusBridge() {
  if (!bridgePromise) {
    bridgePromise = (async () => {
      const basePath = `${import.meta.env.BASE_URL}docxodus-wasm/`;
      const { dotnet } = await import(
        /* @vite-ignore */ `${basePath}_framework/dotnet.js`
      );
      const { getAssemblyExports, getConfig } = await dotnet
        .withDiagnosticTracing(false)
        .create();
      const config = getConfig();
      const assembly = await getAssemblyExports(config.mainAssemblyName);
      return {
        DocxSessionBridge: assembly.DocxodusWasm.DocxSessionBridge,
        DocumentConverter: assembly.DocxodusWasm.DocumentConverter,
      };
    })();
  }
  return bridgePromise;
}
