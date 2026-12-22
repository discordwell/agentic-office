import { withSigns } from "./spaces.ts";

/** A sheet's file: its name with what no file system takes in a name made `_`, a no-break space as the folder shows it. */
export const sheetPath = (name: string): string =>
  `sheets/${withSigns(name).replace(/[<>:"|?*\\/]/gu, "_").replace(/^\./u, "_")}.md`;
