// A deck made ready to send: its hidden slides and boxes, its speaker's notes, its comments, and the names and places of
// those who made it out.
import type { OpenDocument } from "@agentic-office/contracts";
import { authored, DEFAULT_LIMITS, mainDocumentPart, openPackage, packageParts, relationshipsOf, savePackage } from "@agentic-office/service/core";
import type { Held } from "../check/types.ts";
import { changeDeck } from "../deck/change.ts";
import { chartBooksBare } from "./copy-charts.ts";
import { namesBare, planned, withoutStrays, type Asked, type Cleaned } from "./copy-office.ts";

/** Its slides and boxes that the show leaves out, but for the last slide that a deck has. */
async function withoutHidden(file: Uint8Array, holds: readonly Held[], slides: number, asked: Asked): Promise<Uint8Array> {
  const hidden = holds.filter((h) => h.kind === "hidden");
  const all = hidden.filter((h) => h.what === "slide").length === slides;
  const goes = hidden.filter((h) => (h.what === "slide" && !all) || h.what === "shape");
  if (goes.length === 0) return file;
  const r = await changeDeck(file, goes.map((h) => ({ remove: h.lines[0] ?? "" })), { author: asked.author ?? "ao", now: asked.now, allOrNothing: false });
  return r.ok ? r.file : file;
}

/** Without these kinds of parts that its slides and the deck itself have beside them. */
function without(doc: OpenDocument, kinds: RegExp): OpenDocument {
  const from = [mainDocumentPart(doc), ...packageParts(doc).flatMap(({ name }) => (/^\/ppt\/slides\/[^/]+\.xml$/u.test(name) ? [name] : []))];
  return planned(doc, (p) => {
    for (const part of from) for (const r of relationshipsOf(doc, part)) if (kinds.test(r.type)) p.unrelate(part, r.id);
  });
}

export async function cleanDeck(given: Uint8Array, holds: readonly Held[], slides: number, asked: Asked): Promise<Cleaned> {
  const opened = openPackage(asked.keep.has("hidden") ? given : await withoutHidden(given, holds, slides, asked), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(`the copy does not read: ${opened.refusal.detail}`);
  let { doc } = opened;
  if (!asked.keep.has("comments")) doc = without(doc, /\/(?:comments|commentAuthors|authors)$/u);
  if (!asked.keep.has("hidden")) doc = without(doc, /\/notesSlide$/u);
  if (!asked.keep.has("names")) doc = without(doc, /\/(?:changesInfo|revisionInfo)$/u);
  if (!asked.keep.has("names")) doc = authored(namesBare(doc), asked.author, asked.now);
  const { doc: last, signed } = withoutStrays(chartBooksBare(doc, asked));
  return { bytes: savePackage(last), signed };
}
