import type { Api } from "../shared/types";

declare global {
  interface Window {
    api: Api;
    queryLocalFonts?: () => Promise<{ family: string; fullName: string; style: string }[]>;
  }
}

export {};
