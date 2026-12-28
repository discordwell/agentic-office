// The bookmarks of a part, each read once however many drafts hold it: a long contract has thousands.
import { attr, readOfEach, type Named } from "./names.ts";

export interface BookmarkStart {
  readonly name: string | undefined;
  readonly id: string;
}

/** Where each bookmark starts, in the part's order (placesOf w:bookmarkStart): its name and its id. */
export const bookmarkStarts: (n: Named) => readonly BookmarkStart[] = readOfEach("w:bookmarkStart", (n, i) => ({ name: attr(n, i, "w", "name"), id: attr(n, i, "w", "id") ?? "" }));
/** The id of each bookmark's end, in the part's order (placesOf w:bookmarkEnd). */
export const bookmarkEnds: (n: Named) => readonly string[] = readOfEach("w:bookmarkEnd", (n, i) => attr(n, i, "w", "id") ?? "");
