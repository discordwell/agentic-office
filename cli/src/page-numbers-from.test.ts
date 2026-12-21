// A section that restarts its page numbers (the number its first page shows, w:pgNumType w:start, ECMA-376 17.6.12)
// says so on its line, "page numbers from N", and a save takes the word: written in its section properties, taken off
// where the word is. A tracked save writes it directly and says so: Word lists no change for a w:sectPrChange whose
// earlier properties differ in w:pgNumType alone, and rejecting all changes leaves the numbering as written.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const MARGINS =
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
/** A paragraph that ends the cover's section, its properties holding `more` after the page's. */
const coverEnd = (more: string): string =>
  `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>${MARGINS}${more}</w:sectPr></w:pPr></w:p>`;
const plover = (more: string): string =>
  wordFile(
    "Plover count.docx",
    `${para("Plover count, the cover.")}${coverEnd(more)}${para("Counts by the shore.")}`,
  );

/** Each w:sectPr of the main part in order, a pending change of it inside it. */
const sections = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:sectPr>[\s\S]*?<\/w:sectPr>(?!<\/w:sectPrChange>)/gu)].map(
    (m) => m[0],
  );
const lineOf = (file: string, marker: string): string =>
  bodyLines(file).find((l) => l.includes(marker)) ?? "";
const numbered = (ls: string[]): string[] =>
  ls.map((l) =>
    l.replace("] ⟦end of the document⟧", " · page numbers from 1] ⟦end of the document⟧"),
  );

it("a section that restarts its page numbers shows where from on its line", async () => {
  const file = plover('<w:pgNumType w:fmt="lowerRoman" w:start="3"/>');
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(lineOf(file, "⟦section break")).toContain("· page numbers from 3]");
  expect(lineOf(file, "⟦end of the document⟧")).not.toContain("page numbers");
});

it("page numbers from 1 on the last section's line restarts its numbers at 1", async () => {
  const file = plover("");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, numbered);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("page numbers from 1");
  const [cover, rest] = sections(file);
  expect(cover).not.toContain("pgNumType");
  expect(rest).toContain('<w:pgNumType w:start="1"/>');
  expect(lineOf(file, "⟦end of the document⟧")).toContain("· page numbers from 1]");
});

it("a tracked save writes the restart directly and says so, as Word shows and rejects no change of page numbering", async () => {
  const file = plover("");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, numbered);
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(sections(file)[1]).toContain('<w:pgNumType w:start="1"/>');
  expect(mainXml(file)).not.toContain("sectPrChange");
  expect(saved.text).not.toContain("format change");
  expect(saved.text).toContain(
    'Word cannot show or reject a change of page numbering, so it was written directly, not tracked: to take it back, take "page numbers from 1" off the section\'s line',
  );
});

it("a tracked save of margins and a restart records the margins' change alone, the restart as written in both", async () => {
  const file = plover("");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    numbered(ls).map((l) =>
      l.includes("⟦end of the document⟧") ? l.replace("margins 72 pt", "margins 54 pt") : l,
    ),
  );
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  const rest = sections(file)[1] ?? "";
  const change = /<w:sectPrChange [^>]*>[\s\S]*<\/w:sectPrChange>/u.exec(rest)?.[0] ?? "";
  expect(rest.replace(change, "")).toMatch(/w:top="1080"[^>]*\/><w:pgNumType w:start="1"\/>/u);
  expect(change).toMatch(/w:top="1440"[^>]*\/><w:pgNumType w:start="1"\/><\/w:sectPr>/u);
  expect(heldCount(saved.text)).toBe("1 tracked change (1 format change)");
  expect(saved.text).toContain("Word cannot show or reject a change of page numbering");
});

it("a tracked save that takes a restart off writes that directly too and says what to write to take it back", async () => {
  const file = plover('<w:pgNumType w:fmt="lowerRoman" w:start="3"/>');
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(" · page numbers from 3]", "]")));
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(sections(file)[0]).toContain('<w:pgNumType w:fmt="lowerRoman"/>');
  expect(mainXml(file)).not.toContain("sectPrChange");
  expect(saved.text).toContain(
    'to take it back, write "page numbers from 3" on the section\'s line again',
  );
});

it("a save without tracking says nothing of Word's page numbering", async () => {
  const file = plover("");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, numbered);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Word cannot show");
});

it("taking the word off lets the numbers go on, the numbers' format kept", async () => {
  const file = plover('<w:pgNumType w:fmt="lowerRoman" w:start="3"/>');
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(" · page numbers from 3]", "]")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(sections(file)[0]).toContain('<w:pgNumType w:fmt="lowerRoman"/>');
  expect(lineOf(file, "⟦section break")).not.toContain("page numbers");
});

it("a new break's line asking for page numbers is refused with where the words go", async () => {
  const file = plover("");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("Counts by the shore.")
        ? [l, "[page numbers from 1] ⟦section break · next page⟧", "Tallies by the dunes."]
        : [l],
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  expect(saved.text).toContain("save the break without page numbers from N");
  expect(sections(file)).toHaveLength(2);
});
