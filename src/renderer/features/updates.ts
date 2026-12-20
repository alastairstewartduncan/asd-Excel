// Shows update progress from GitHub releases: a bar at the bottom of the window
// when a new version is ready (installed app) or available to download (portable).
import type { UpdateStatus } from "../../shared/types";
import { h, icon, toast } from "../ui/dom";

let manualCheck = false;

function bar(text: string, actions: HTMLElement[]) {
  document.getElementById("update-bar")?.remove();
  const el = h("div", { class: "update-bar", id: "update-bar", role: "status" },
    icon("Download", 16), h("span", {}, text), ...actions,
    h("button", { class: "icon-btn", title: "Later", onclick: () => el.remove() }, icon("X", 14)));
  document.body.append(el);
}

function onStatus(s: UpdateStatus) {
  switch (s.state) {
    case "ready":
      bar(`A.S.D Excel ${s.version} is ready.`, [h("button", { class: "btn primary", onclick: () => window.api.installUpdate() }, "Restart to update")]);
      break;
    case "portable":
      bar(`Version ${s.version} is available.`, [h("button", { class: "btn primary", onclick: () => window.api.openExternal(s.url!) }, "Download")]);
      break;
    case "downloading":
      if (manualCheck) toast(`Downloading version ${s.version}${s.progress ? ` (${Math.round(s.progress * 100)}%)` : ""}…`);
      break;
    case "none":
      if (manualCheck) toast(s.message ?? `You have the latest version (${s.version}).`, 3500);
      manualCheck = false;
      break;
    case "error":
      if (manualCheck) toast(`Couldn't check for updates: ${s.message ?? "unknown error"}`, 5000);
      manualCheck = false;
      break;
  }
}

export function initUpdates() {
  window.api.onUpdateStatus(onStatus);
}

export async function checkForUpdatesNow() {
  manualCheck = true;
  toast("Checking for updates…");
  onStatus(await window.api.checkForUpdates(true));
}
