// Whether a file was written anew from an empty document, not changed: the day of making in its core properties, which
// each editor and library keeps as it changes a file, is another one, or is there where there was none.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, propertiesPart } from "../../core/index.ts";
import { kid } from "../../core/pml/xml.ts";
import { textContent } from "../../core/xml/index.ts";

const TERMS = "http://purl.org/dc/terms/";
/** Some editors keep the day of making to the second only. */
const SECOND = 1000;

function dayOf(doc: OpenDocument, name: "created" | "modified"): number | null {
  const read = partXml(doc, propertiesPart(doc, "core"));
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const el = kid(t, t.root, name, TERMS);
  const on = el === undefined ? Number.NaN : Date.parse(textContent(t, el).trim());
  return Number.isNaN(on) ? null : on;
}

const madeOn = (doc: OpenDocument): number | null => dayOf(doc, "created");

export function madeAnew(was: OpenDocument, now: OpenDocument): boolean {
  const [before, after] = [madeOn(was), madeOn(now)];
  return after !== null && (before === null || Math.abs(before - after) >= SECOND);
}

/** The day that python-pptx's own empty deck bears, and so each deck that a script starts from it. */
const EMPTY_DECK = Date.parse("2013-01-27T09:14:16Z");
/** Whether both decks bear that day, which then does not tell whether the new one was made from the old one or anew. */
export const fromOneEmpty = (was: OpenDocument, now: OpenDocument): boolean => [was, now].every((doc) => madeOn(doc) === EMPTY_DECK);

/** The day of that deck's last change, which each deck that a script starts from it bears until an editor saves it. */
const EMPTY_DECK_SAVED = Date.parse("2013-01-27T09:15:58Z");
/** Whether no editor has saved the file since a program wrote it: its last change is its making, or its program's own, or there is none. */
export function unsavedSince(doc: OpenDocument): boolean {
  const [made, changed] = [madeOn(doc), dayOf(doc, "modified")];
  return changed === null || changed === EMPTY_DECK_SAVED || (made !== null && Math.abs(changed - made) < SECOND);
}
