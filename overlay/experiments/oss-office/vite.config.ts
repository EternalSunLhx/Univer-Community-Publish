import { defineConfig } from "vite";
import { SDK_VERSION } from './src/shared/sdk-version.js';

export default defineConfig({
  server: {
    port: 5976,
    proxy: {
      "/api": { target: "http://127.0.0.1:18084" },
      "/poc": { target: "http://127.0.0.1:18084", ws: true },
    },
  },
  build: { outDir: "dist/client", emptyOutDir: true },
  plugins: [{
    name: "community-only-browser-audit",
    generateBundle() {
      const modules = Array.from(this.getModuleIds());
      const commercial = modules.filter((id) => /node_modules[\\/](?:@univerjs-pro|@univer-cli|@univerjs-labs)[\\/]/.test(id));
      if (commercial.length) this.error("The community browser build unexpectedly loads @univerjs-pro packages.");
      this.emitFile({
        type: "asset",
        fileName: "community-build-audit.json",
        source: JSON.stringify({ commercialModules: 0, moduleCount: modules.length, sdkVersion: SDK_VERSION }),
      });
    },
  }],
});
