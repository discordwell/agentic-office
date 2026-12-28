// The words of a chart on a slide, which stand in several places of it at once: its title, its axes' titles, the names of
// its series and categories, the labels at its points and its alt text.
import { expect, test } from "vitest";
import type { DeckEdit } from "../index.ts";
import { box } from "@agentic-office/bench/generator/pptx";
import { deckOf, title, withPart } from "../testing/deck.ts";
import { changed, reading } from "../testing/edits.ts";

const CHART = "/ppt/charts/chart1.xml";
const rich = (words: string): string => `<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></c:rich></c:tx>`;
const label = (words: string): string => `<c:dLbls><c:dLbl><c:idx val="0"/>${rich(words)}<c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>`;

/** A deck of one chart whose every text has the name "Marlow" in it. */
function boats(edit: (xml: string) => string = (xml) => xml): Uint8Array {
  const chart = { title: "Boats of Marlow", categories: ["Marlow quay", "Marlow", "Upper lock"], series: [{ name: "Marlow", values: [3, 4, 5] }, { name: "Marlow and others", values: [7, 9, 8] }] };
  const file = deckOf([{ layout: "Title Only", pieces: [title("Boats"), { kind: "chart", name: "Boats", box: box(1, 2, 8, 4), chart: 0 }] }], { charts: [chart] });
  const said = withPart(file, CHART, (xml) =>
    edit(
      xml
        .replace(/(<c:axPos val="b"\/>)/u, `$1<c:title>${rich("Quays of Marlow")}</c:title>`)
        .replace(/(<c:axPos val="l"\/>)/u, `$1<c:title>${rich("Marlow")}</c:title>`)
        .replace(/(<c:invertIfNegative val="0"\/>)/u, `$1${label("Marlow, shut")}`),
    ),
  );
  return withPart(said, "/ppt/slides/slide1.xml", (xml) => xml.replace(/(<p:graphicFrame>.*?<p:cNvPr id="\d+" name="Boats")[^>]*\/>/u, '$1 descr="Boats of Marlow"/>'));
}
const chartLines = async (file: Uint8Array) => (await reading(file)).lines.filter((l) => l.kind === "chart" || l.kind === "alt");

test("every text of a chart takes its own new words in one call, whichever others hold the old ones", async () => {
  const file = boats();
  const lines = await chartLines(file);
  const said = lines.filter((l) => l.text.includes("Marlow"));
  expect(said.map((l) => l.line.replace(/^\w+:/u, ""))).toEqual(["title", "category axis title", "value axis title", "categories", 'series "Marlow"', 'label "Marlow" 1', 'series "Marlow and others"', "alt"]);
  // A label stands under the name its series has, and is called by it.
  const other = (t: string): string => (t.startsWith("label ") ? t.replace(": Marlow", ": Lowe") : t.replaceAll("Marlow", "Lowe"));
  const edits = said.map((l): DeckEdit => ({ line: l.line, text: other(l.text) }));
  for (const some of [edits, edits.toReversed(), edits.slice(0, 5), edits.slice(4), ...edits.map((e) => [e])]) {
    const done = await changed(file, some);
    const [was, now] = [lines, await chartLines(done.file)].map((all) => all.map((l) => l.text.trim())) as [string[], string[]];
    const asked = was.map((t, k) => (some.some((e) => "line" in e && e.line === lines[k]?.line) ? other(t) : t));
    const called = now.some((t) => t.startsWith('series "Lowe":')) ? asked.map((t) => t.replace('label "Marlow"', 'label "Lowe"')) : asked;
    expect(now).toEqual(called);
    // Names and figures that change together are one change, of an edit of one of its lines.
    const lineOf = (k: number | undefined): string => said.find((l) => l.line === (some[k ?? -1] as { line: string } | undefined)?.line)?.text ?? "no edit";
    expect([done.notes, done.changes.filter((c) => c.was?.includes(lineOf(c.edit)) !== true)]).toEqual([[], []]);
  }
});

test("a chart's title changes alone where its series have no names, or its second axes have titles too", async () => {
  const unnamed = boats((xml) => xml.replaceAll(/<c:tx><c:strRef>.*?<\/c:strRef><\/c:tx>/gu, "").replace(/(.*<c:invertIfNegative val="0"\/>)/u, `$1${label("Full")}`));
  const second = `<c:valAx><c:axId val="504"/><c:delete val="0"/><c:axPos val="r"/><c:title>${rich("Crews")}</c:title><c:crossAx val="503"/></c:valAx><c:catAx><c:axId val="503"/><c:delete val="0"/><c:axPos val="t"/><c:title>${rich("Months")}</c:title><c:crossAx val="504"/></c:catAx>`;
  const axes = boats((xml) => xml.replace("</c:plotArea>", `${second}</c:plotArea>`));
  for (const file of [unnamed, axes]) {
    const lines = await chartLines(file);
    const done = await changed(file, [{ line: lines.find((l) => l.text.trim().startsWith("title:"))?.line ?? "", text: "title: Boats of Lowe" }]);
    expect((await chartLines(done.file)).map((l) => l.text)).toEqual(lines.map((l) => l.text.replace(/^( *title: ).*/u, "$1Boats of Lowe")));
  }
});
