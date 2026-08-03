import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// docxodus ships a .NET WASM runtime (~17MB) under dist/wasm in the npm
// package. Serve it at /docxodus-wasm/ in dev and copy it into the build
// output, so the dynamic `import("<base>/_framework/dotnet.js")` in
// src/docxodusBridge.js resolves in both modes without git-tracking the
// binary assets.
function docxodusWasmPlugin() {
  const src = path.resolve(__dirname, "node_modules/docxodus/dist/wasm");
  const MIME = {
    ".js": "text/javascript",
    ".mjs": "text/javascript",
    ".wasm": "application/wasm",
    ".json": "application/json",
    ".dat": "application/octet-stream",
    ".map": "application/json",
    ".html": "text/html",
  };
  return {
    name: "docxodus-wasm",
    configureServer(server) {
      server.middlewares.use("/docxodus-wasm", (req, res, next) => {
        const rel = decodeURIComponent((req.url || "").split("?")[0]);
        const file = path.join(src, rel);
        if (
          file.startsWith(src) &&
          fs.existsSync(file) &&
          fs.statSync(file).isFile()
        ) {
          res.setHeader(
            "Content-Type",
            MIME[path.extname(file)] || "application/octet-stream",
          );
          fs.createReadStream(file).pipe(res);
        } else {
          next();
        }
      });
    },
    writeBundle(options) {
      const dest = path.join(
        options.dir || path.resolve(__dirname, "dist/client"),
        "docxodus-wasm",
      );
      fs.cpSync(src, dest, { recursive: true });
    },
  };
}

export default defineConfig({
  base: process.env.VITE_BASE || "/",
  build: {
    outDir: "dist/client",
  },
  optimizeDeps: {
    include: ["react", "react-dom/client"],
  },
  server: {
    host: "0.0.0.0",
    allowedHosts: ["terminal.local"],
    warmup: {
      clientFiles: ["./src/main.jsx"],
    },
  },
  plugins: [
    react(),
    docxodusWasmPlugin(),
    {
      name: "site-origin",
      transformIndexHtml(html) {
        return html.replaceAll(
          "__SITE_ORIGIN__",
          process.env.VITE_SITE_ORIGIN || "__SITE_ORIGIN__",
        );
      },
    },
  ],
});
