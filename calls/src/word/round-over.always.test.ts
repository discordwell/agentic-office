// One Word file that holds all that stands over a document's words, comments, notes, pending changes, sections with
// their headers, a list of contents, fields, links, a form and an equation: opened and saved it is the file it was,
// and each usual change writes what it says and leaves every other paragraph and part byte for byte.
import { expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { change, read } from "../index.ts";
import { BY, changed, named } from "../testing/calls.ts";
import { partsChanged } from "../testing/charts.ts";
import { laidOut, p, saved, under, written, type SaveAs } from "../testing/word-folder.ts";
import { reviewed, turned, whole } from "../testing/word-marks.ts";
import { ends, refers, sectioned } from "../testing/word-sections.ts";
import { styled, toc, TOC_STYLES } from "../testing/word-toc.ts";
import { commented, control, edited, field, link, marked, noteMark, para, partOf, run, table, tracked } from "../testing/word.ts";

const MATH = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>V = 2</m:t></m:r></m:oMath>';
const rules = (): Uint8Array =>
  sectioned(
    toc([[1, "Boats", "2"], [1, "Fees", "2"]]) +
      ends("", refers("header", "H1") + refers("footer", "F1")) +
      styled("Heading1", "Boats") +
      para(commented(1, run("Boats are booked")) + run(" by the hour.") + noteMark(1)) +
      para(run("Oars are ") + tracked("del", 5, "wiped") + tracked("ins", 6, "dried") + run(" after use.")) +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${marked("_Ref9", 9, run("Fees"))}</w:p>` +
      para(run("As ") + field("REF _Ref9 \\h", "Fees") + run(" says, see ") + link("rIdA", run("the list")) + run(".")) +
      para(run("Name: ") + control(3, run("Ada"), { title: "Name" })) +
      para(run("The tank holds ") + MATH + run(".")) +
      table([["Berth", "Fee"], ["North", "4"]]) +
      p("Ask at the desk."),
    refers("footer", "F2"),
    { H1: p("Club rules"), F1: p("Draft 4"), F2: p("Annex") },
    { styles: TOC_STYLES, comments: { 1: "By the day too?" }, footnotes: { 1: "Not on Sundays." }, links: { rIdA: "https://thrush.example/list" } },
  );
/** Each block of the body, by its XML. */
const blocks = (f: Uint8Array): string[] => whole(partOf(f)).match(/<w:tbl>.*?<\/w:tbl>|<w:p>.*?<\/w:p>|<w:p [^>]*>.*?<\/w:p>|<w:sectPr>.*?<\/w:sectPr>/gsu) ?? [];
const DOC = "/word/document.xml";

it("opened and saved with nothing typed is the file it was", async () => {
  const f = rules();
  expect(Buffer.compare((await saved(f, (l) => l)).file, f)).toBe(0);
});

/** A change's typed lines, the parts that it may write, and how many blocks of the body differ after it. */
const CHANGES: readonly (readonly [name: string, typed: Parameters<typeof saved>[1], parts: readonly string[], gone: number])[] = [
  ["a word of a line", written(["after use", "after each use"]), [DOC], 1],
  ["a new line under a heading", under("# Fees", "Fees are paid at noon."), [DOC], 0],
  ["a line taken out", (l) => l.filter((x) => !x.includes("Ask at")), [DOC], 1],
  ["a comment on a word", under("Ask at the desk.", '↳ comment on "desk": Which one?'), [DOC, "/word/comments.xml", "/word/commentsExtended.xml", "/word/commentsExtensible.xml", "/word/commentsIds.xml", "/word/styles.xml", "/[Content_Types].xml", "/word/_rels/document.xml.rels"], 1],
  ["a reply to a comment", under("By the day too?", "  ↳ reply: Yes."), [DOC, "/word/comments.xml", "/word/commentsExtended.xml", "/[Content_Types].xml", "/word/_rels/document.xml.rels"], 0],
  ["a comment taken out", (l) => l.filter((x) => !x.includes("By the day too?")), [DOC, "/word/comments.xml"], 1],
  ["a note's words", { "notes.md": written(["Sundays", "Mondays"]) }, ["/word/footnotes.xml"], 0],
  ["a header's words", { "header-footer.md": written(["Club rules", "House rules"]) }, ["/word/H1.xml"], 0],
  ["a pending change accepted", (l) => l.map((x) => x.replace("↳ pending", "↳ accept")), [DOC], 1],
  ["a pending change rejected", (l) => l.map((x) => x.replace("↳ pending", "↳ reject")), [DOC], 1],
  ["the last page turned", written(["[A4 portrait · margins 72 pt · header", "[A4 landscape · margins 72 pt · header"]), [DOC], 1],
  ["a form's field filled", written(['"Ada"', '"Bo"']), [DOC], 1],
  ["a figure in an equation", written(["V = 2", "V = 3"]), [DOC], 1],
  ["a link's address", written(["thrush.example/list", "thrush.example/fees"]), [DOC, "/word/_rels/document.xml.rels"], 1],
  ["a cell", written(["| 4 |", "| 5 |"]), [DOC], 1],
];
it("a save leaves all else as it was, whatever was changed, tracked or not", async () => {
  for (const as of [{}, { tracked: true }] satisfies SaveAs[])
    await each(CHANGES, async (_name, typed, parts, gone) => {
      const s = await saved(rules(), typed, as);
      expect(s.outcome).toBe("applied");
      const other = partsChanged(rules(), s.file).filter((x) => !parts.includes(x));
      const now = blocks(s.file);
      expect([other, blocks(rules()).filter((x) => !now.includes(x)).length]).toEqual([[], gone]);
    });
});

it("all kinds of change in one tracked save, accepted, are the same made directly, and rejected, the file as it was", async () => {
  const typed = (l: string[]) => under("# Fees", "Fees are paid at noon.")(written(["after use", "after each use"], ["V = 2", "V = 3"], ["| 4 |", "| 5 |"], ['"Ada"', '"Bo"'])(l)).filter((x) => !x.includes("Ask at"));
  const r = await reviewed(rules(), typed);
  const direct = await saved(rules(), typed);
  const text = async (f: Uint8Array) => ((await laidOut(f)).get("body.md") ?? "").replace(/\{\w+\} /gu, "");
  expect([await text(r.accepted.file), await text(r.rejected.file)]).toEqual([await text(direct.file), await text(rules())]);
  expect(await text((await saved(r.pending.file, turned("accept"))).file)).not.toContain("↳ pending");
});

it("a file whose main part calls Word's own names otherwise is read and changed like another", async () => {
  const other = edited(rules(), DOC, (xml) => xml.replace("xmlns:w=", "xmlns:ns0=").replace(/(<\/?)w:/gu, "$1ns0:").replace(/ w:(?=\w+=")/gu, " ns0:"));
  const text = async (f: Uint8Array) => ((await laidOut(f)).get("body.md") ?? "").replace(/\{\w+\} /gu, "");
  const typed = written(["after use", "after each use"], ["| 4 |", "| 5 |"]);
  for (const as of [{}, { tracked: true }]) expect(await text((await saved(other, typed, as)).file)).toBe(await text((await saved(rules(), typed, as)).file));
});

it("the calls give what they read and changed in one form", async () => {
  const f = rules();
  const r = await read(f);
  if (!r.ok || r.format !== "word") throw new Error("not read");
  const line = r.lines.find((l) => l.text.includes("Boats are booked"));
  expect(Object.keys(r).sort()).toEqual(["facts", "format", "lines", "ok"]);
  expect([line?.comments.length, r.lines.flatMap((l) => l.pending.map((x) => x.kind))]).toEqual([1, ["deletion", "insertion"]]);
  const c = await changed(f, [{ comment: await named(f, "Ask at the desk"), text: "Which one?", on: "desk" }, { find: "after use", text: "after each use" }], { tracked: true });
  expect(Object.keys(c).sort()).toEqual(["changes", "file", "format", "notes", "ok", "refused", "renamed"]);
  expect(c.changes.map((x) => [x.kind, x.edit])).toEqual([["text", 1], ["commented", 0]]);
  const no = await change(f, [{ accept: "no such change" }], BY);
  expect(no.ok ? [] : no.refused.map((x) => [x.edit, x.code])).toEqual([[0, "change_unknown"]]);
});
