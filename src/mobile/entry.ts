// Android app entry point: puts the Capacitor bridge in place of Electron's, then starts the
// same spreadsheet app the Windows version runs (src/renderer/main.ts).
import { App } from "@capacitor/app";
import { mobileApi, openLaunchFile, wireOpenWith } from "./api";
import "./mobile.css";

window.api = mobileApi;
document.body.classList.add("mobile");

wireOpenWith();
await import("../renderer/main");
// A file tapped in another app (an email attachment, the Files app) opens once the app is ready.
void openLaunchFile();

App.addListener("backButton", () => {
  const asd = (window as unknown as { asd?: { handleBack?: () => boolean } }).asd;
  if (!asd?.handleBack?.()) void App.minimizeApp();
});

// Look for a newer APK on GitHub a little after start-up.
setTimeout(() => void mobileApi.checkForUpdates(false), 8000);
