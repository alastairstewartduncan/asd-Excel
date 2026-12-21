import { defineConfig } from "vite";
import pkg from "./package.json" with { type: "json" };

export default defineConfig({
  root: "src/renderer",
  base: "./",
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  build: {
    outDir: "../../dist/renderer",
    emptyOutDir: true,
    chunkSizeWarningLimit: 4000,
  },
});
