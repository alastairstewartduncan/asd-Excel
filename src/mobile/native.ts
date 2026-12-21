// The app's own Android plugin (android/app/src/main/java/.../AsdNativePlugin.java).
import { registerPlugin } from "@capacitor/core";

export interface AsdNativePlugin {
  /** Opens Android's print screen for the page as laid out for print (it can also save a PDF). */
  print(opts: { name: string; size: string; orientation: "portrait" | "landscape" }): Promise<void>;
  /** Opens a web address in the phone's browser or the app that handles it. */
  openUrl(opts: { url: string }): Promise<void>;
  /** Reads a file another app shared with this one (a content:// or file:// address). */
  readUri(opts: { uri: string }): Promise<{ name: string; data: string }>;
}

export const AsdNative = registerPlugin<AsdNativePlugin>("AsdNative");
