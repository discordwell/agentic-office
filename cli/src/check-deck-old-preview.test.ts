// ao check on a deck made of another that keeps the small picture of the other's first slide: named with the line of
// that slide that stands nowhere in the new deck and the call that takes the picture out, and not where the slide was
// only reworded, moved on, or its picture made anew.
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const [RELS, TYPES, PICTURE] = ["/_rels/.rels", "/[Content_Types].xml", "/docProps/thumbnail.wmf"] as [PartName, PartName, PartName];

/** A deck with a slide for each title, and under the first `by`; with `picture` as the one of its first slide, or none. */
function deck(name: string, by: string, titles: readonly string[], picture: string | null): string {
  const bytes = smallDeck("Talk", titles.map((t, k) => ({ layout: "Title and Content", pieces: [titleOf(t), ...(k === 0 ? [boxOf("By", 3, by)] : [])] })));
  if (picture === null) return written(name, bytes);
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const added = (part: PartName, end: string, xml: string): { part: PartName; text: string } => {
    const read = partXml(opened.doc, part);
    if (read?.ok !== true) throw new Error(`no part ${part}`);
    return { part, text: read.xml.text.replace(end, `${xml}${end}`) };
  };
  const put = replaceParts(opened.doc, [
    added(RELS, "</Relationships>", `<Relationship Id="rIdPicture" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.wmf"/>`),
    added(TYPES, "</Types>", `<Override PartName="${PICTURE}" ContentType="image/x-wmf"/>`),
    { part: PICTURE, text: picture },
  ]);
  if (!put.ok) throw new Error(put.refusal.detail);
  return written(name, savePackage(put.doc));
}
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.includes("small picture"));

const OLD = ["Tides and moorings", "The slip", "The crane"];
const was = (): string => deck("Tides.pptx", "Wendrell Uppark, harbour master", OLD, "the old front");

it("names the picture of the old deck's first slide, with a line that is on no slide any more", async () => {
  const now = deck("Cranes.pptx", "Hesper Quarles, yard foreman", ["Cranes and winches", "The slip"], "the old front");
  expect(await said(now, was())).toEqual([
    '- the file: docProps/thumbnail.wmf, the small picture of its first slide that lists of files show, is the old deck\'s still, with "Tides and moorings" on it, which stands nowhere in this deck. Take the picture out (python-pptx: p = prs.part.package; [p.drop_rel(i) for i, r in list(p._rels.items()) if r.reltype.endswith("/thumbnail")]).',
  ]);
});

it("says nothing where the slide was reworded or stands further on, or where the picture is another or gone", async () => {
  const by = "Wendrell Uppark, harbour master";
  expect(await said(deck("Tides.pptx", `${by} until May`, ["Tides and new moorings", ...OLD.slice(1)], "the old front"), was())).toEqual([]);
  expect(await said(deck("Tides.pptx", "What is new", ["Before we start", "Tides and moorings", by], "the old front"), was())).toEqual([]);
  for (const picture of ["the new front", null]) expect(await said(deck("Cranes.pptx", "Hesper Quarles, yard foreman", ["Cranes and winches"], picture), was())).toEqual([]);
});
