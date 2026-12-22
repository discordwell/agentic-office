// Whether a file was written anew from an empty document, not changed: the day of making in its core properties, which
// each editor and library keeps as it changes a file, is another one, or is there where there was none.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, propertiesPart } from "../../core/index.ts";
import { kid } from "../../core/pml/xml.ts";
import { textContent } from "../../core/xml/index.ts";

const TERMS = "http://purl.org/dc/terms/";
/** Some editors keep the day of making to the second only. */
const SECOND = 1000;

function madeOn(doc: OpenDocument): number | null {
  const read = partXml(doc, propertiesPart(doc, "core"));
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const el = kid(t, t.root, "created", TERMS);
  const on = el === undefined ? Number.NaN : Date.parse(textContent(t, el).trim());
  return Number.isNaN(on) ? null : on;
}

export function madeAnew(was: OpenDocument, now: OpenDocument): boolean {
  const [before, after] = [madeOn(was), madeOn(now)];
  return after !== null && (before === null || Math.abs(before - after) >= SECOND);
}
