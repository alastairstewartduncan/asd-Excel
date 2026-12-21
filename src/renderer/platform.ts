// Which version of the app this page is running in.

/** True in the Android phone app (window.api comes from src/mobile/api.ts). */
export const MOBILE = typeof window !== "undefined" && window.api?.platform === "android";
