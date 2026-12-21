// Builds the Android app's web content into dist-mobile, which Capacitor copies into the APK.
import { defineConfig, type Plugin } from "vite";
import { fileURLToPath } from "node:url";
import pkg from "./package.json" with { type: "json" };

const mobileSettings = fileURLToPath(new URL("./src/mobile/settings.ts", import.meta.url));

/** The shared AI code imports the Windows settings store; on Android it uses the phone's instead. */
function phoneSettings(): Plugin {
  return {
    name: "asd-phone-settings",
    enforce: "pre",
    resolveId(source, importer) {
      if (source === "./settings" && importer && /[\\/]src[\\/]main[\\/]ai\.ts$/.test(importer)) return mobileSettings;
      return null;
    },
  };
}

export default defineConfig({
  root: "src/mobile",
  base: "./",
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  plugins: [phoneSettings()],
  build: {
    outDir: "../../dist-mobile",
    emptyOutDir: true,
    target: "es2022",
    chunkSizeWarningLimit: 4000,
  },
});
