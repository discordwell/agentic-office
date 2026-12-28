// The lines that a cut is asked for by where they stand, as a program knows them that shows the file itself: by Word's id of
// a paragraph or a row, or by the number of the paragraph in its part. No line has to be made for it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { mainDocumentPart, partKey } from "../opc/index.ts";
import type { CountedItem } from "../projection/index.ts";
import { attr, placesAmong, readDocument } from "../wml/index.ts";
import { paragraphAt } from "./units.ts";

/** An element that a cut is asked for, in its story. */
export interface Asked {
  readonly scope: StoryScope;
  readonly el: number;
  /** What it counts in its list, where it waits to go: a list counts it no more. */
  readonly item?: CountedItem;
}
/** `part`: the body's, where it is left out. */
export type AskedBy = { readonly part?: string | undefined } & ({ readonly para: string } | { readonly at: number });

/** What stands there, in the order of the part: none, one, or for an id that several have each of them. Null: no such part has lines. */
export function askedAt(doc: OpenDocument, by: AskedBy): Asked[] | null {
  const part = partKey(by.part ?? mainDocumentPart(doc));
  const story = readDocument(doc).stories.find((s) => partKey(s.part) === part);
  if (story === undefined || story.scope === "cmt") return null;
  const { named: n, scope } = story;
  const all = "at" in by ? [paragraphAt(n, by.at)] : placesAmong(n, ["w:p", "w:tr"]).filter((el) => attr(n, el, "w14", "paraId")?.toUpperCase() === by.para.toUpperCase());
  return all.flatMap((el) => (el < 0 ? [] : [{ scope, el }]));
}
