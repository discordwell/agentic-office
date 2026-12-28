// The words of a chart on a slide, which stand in several places of it at once: its title, its axes' titles, the names of
// its series and categories, the labels at its points and its alt text.
import { expect, test } from "vitest";
import { join, type DeckEdit } from "../index.ts";
import { box } from "@agentic-office/bench/generator/pptx";
import { deckOf, title, withPart } from "../testing/deck.ts";
import { BY, changed, reading } from "../testing/edits.ts";

const CHART = "/ppt/charts/chart1.xml";
const rich = (words: string): string => `<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></c:rich></c:tx>`;
const label = (words: string): string => `<c:dLbls><c:dLbl><c:idx val="0"/>${rich(words)}<c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>`;

/** A deck of one chart whose every text has the name "Weston" in it. */
function boats(edit: (xml: string) => string = (xml) => xml): Uint8Array {
  const chart = { title: "Boats of Weston", categories: ["Weston quay", "Weston", "Upper lock"], series: [{ name: "Weston", values: [3, 4, 5] }, { name: "Weston and others", values: [7, 9, 8] }] };
  const file = deckOf([{ layout: "Title Only", pieces: [title("Boats"), { kind: "chart", name: "Boats", box: box(1, 2, 8, 4), chart: 0 }] }], { charts: [chart] });
  const said = withPart(file, CHART, (xml) =>
    edit(
      xml
        .replace(/(<c:axPos val="b"\/>)/u, `$1<c:title>${rich("Quays of Weston")}</c:title>`)
        .replace(/(<c:axPos val="l"\/>)/u, `$1<c:title>${rich("Weston")}</c:title>`)
        .replace(/(<c:invertIfNegative val="0"\/>)/u, `$1${label("Weston, shut")}`),
    ),
  );
  return withPart(said, "/ppt/slides/slide1.xml", (xml) => xml.replace(/(<p:graphicFrame>.*?<p:cNvPr id="\d+" name="Boats")[^>]*\/>/u, '$1 descr="Boats of Weston"/>'));
}
const chartLines = async (file: Uint8Array) => (await reading(file)).lines.filter((l) => l.kind === "chart" || l.kind === "alt");

test("every text of a chart takes its own new words in one call, whichever others hold the old ones", async () => {
  const file = boats();
  const lines = await chartLines(file);
  const said = lines.filter((l) => l.text.includes("Weston"));
  expect(said.map((l) => l.line.replace(/^\w+:/u, ""))).toEqual(["title", "category axis title", "value axis title", "categories", 'series "Weston"', 'label "Weston" 1', 'series "Weston and others"', "alt"]);
  // A label stands under the name its series has, and is called by it.
  const other = (t: string): string => (t.startsWith("label ") ? t.replace(": Weston", ": Lowe") : t.replaceAll("Weston", "Lowe"));
  const edits = said.map((l): DeckEdit => ({ line: l.line, text: other(l.text) }));
  for (const some of [edits, edits.toReversed(), edits.slice(0, 5), edits.slice(4), ...edits.map((e) => [e])]) {
    const done = await changed(file, some);
    const [was, now] = [lines, await chartLines(done.file)].map((all) => all.map((l) => l.text.trim())) as [string[], string[]];
    const asked = was.map((t, k) => (some.some((e) => "line" in e && e.line === lines[k]?.line) ? other(t) : t));
    const called = now.some((t) => t.startsWith('series "Lowe":')) ? asked.map((t) => t.replace('label "Weston"', 'label "Lowe"')) : asked;
    expect(now).toEqual(called);
    // Names and figures that change together are one change, of an edit of one of its lines.
    const lineOf = (k: number | undefined): string => said.find((l) => l.line === (some[k ?? -1] as { line: string } | undefined)?.line)?.text ?? "no edit";
    expect([done.notes, done.changes.filter((c) => c.was?.includes(lineOf(c.edit)) !== true)]).toEqual([[], []]);
  }
});

test("the alternative text that ao gives a chart follows its title and kind, and one that a person worded stays", async () => {
  const own = (alt: string): Uint8Array => withPart(boats(), "/ppt/slides/slide1.xml", (xml) => xml.replace('descr="Boats of Weston"', `descr="${alt}"`));
  const file = own("Column chart of Boats of Weston");
  const lines = await chartLines(file);
  const at = (begins: string): string => lines.find((l) => l.text.trim().startsWith(begins))?.line ?? "";
  const alts = async (from: Uint8Array, edits: readonly DeckEdit[]): Promise<unknown[]> => {
    const done = await changed(from, edits);
    return [(await chartLines(done.file)).find((l) => l.kind === "alt")?.text, done.changes.filter((c) => c.line?.endsWith(":alt")).map((c) => c.edit ?? c.followed)];
  };
  const title: DeckEdit = { line: at("title:"), text: "title: Boats of Lowe" };
  expect(await alts(file, [title])).toEqual(["alt: Column chart of Boats of Lowe", [true]]);
  expect(await alts(file, [{ line: at("title:"), text: "title: none" }])).toEqual(["alt: Column chart", [true]]);
  expect(await alts(file, [title, { line: at("alt:"), text: "alt: Boats at the quay" }])).toEqual(["alt: Boats at the quay", [1]]);
  expect(await alts(own("The boats of Weston"), [title])).toEqual(["alt: The boats of Weston", []]);
});

test("a name that is out of a chart and still in its alternative text is told", async () => {
  const file = boats();
  const lines = await chartLines(file);
  const alt = lines.find((l) => l.kind === "alt")?.line;
  const edits = lines.flatMap((l): DeckEdit[] => (l.kind === "alt" || !l.text.includes("Weston") ? [] : [{ line: l.line, text: l.text.startsWith("label") ? l.text.replace(": Weston", ": Lowe") : l.text.replaceAll("Weston", "Lowe") }]));
  expect((await changed(file, edits)).notes).toMatchObject([{ code: "words_left", line: alt, words: ["Weston"] }]);
  // One of the texts that still say it is not changed: it is not out of the chart.
  expect((await changed(file, edits.slice(1))).notes).toEqual([]);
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

test("other words at a point of a chart come over in a join, beside another title of the other side", async () => {
  const base = boats();
  const lines = await chartLines(base);
  const at = (begins: string): string => lines.find((l) => l.text.trim().startsWith(begins))?.line ?? "";
  const edited = async (line: string, text: string): Promise<Uint8Array> => (await changed(base, [{ line, text }])).file;
  const [label, title] = [await edited(at("label"), 'label "Weston" 1: Open in May'), await edited(at("title:"), "title: The fleet")];
  const said = async (theirs: Uint8Array, now: Uint8Array): Promise<unknown> => {
    const r = await join({ base, theirs, now }, BY);
    return r.ok ? [(await chartLines(r.file)).map((l) => l.text.trim()).filter((t) => /^(?:title|label)/u.test(t)), r.clashes.length, r.differs.length] : r.refused;
  };
  const both = [["title: The fleet", 'label "Weston" 1: Open in May'], 0, 1];
  expect([await said(label, title), await said(title, label)]).toEqual([both, both]);
  const shut = await edited(at("label"), 'label "Weston" 1: Shut in May');
  expect(await said(label, shut)).toEqual([["title: Boats of Weston", 'label "Weston" 1: Shut in May'], 1, 1]);
});

test("a name with an asterisk is another one after a call, by its line and as data, and keeps the asterisk it is given", async () => {
  const file = boats((xml) => xml.replaceAll(">Upper lock<", ">Upper lock*<"));
  const lines = await reading(file);
  const [categories, chart] = [lines.lines.find((l) => l.text.trim().startsWith("categories:")), lines.lines.find((l) => l.chart !== undefined)];
  const given = ["Weston quay", "Weston", "Lower lock*"];
  for (const edit of [{ line: categories?.line ?? "", text: `categories: ${given.join(" · ")}` }, { chart: chart?.line ?? "", categories: given }] satisfies DeckEdit[])
    expect((await reading((await changed(file, [edit])).file)).lines.find((l) => l.chart !== undefined)?.chart?.categories).toEqual(given);
});
