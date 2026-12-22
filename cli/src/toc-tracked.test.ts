// A tracked save that brings a table of contents to the headings, or its page numbers alone to the pages, tracks that
// as the rest: the old list struck, the new one inserted, so refusing every change gives the old list back. The receipt
// says so, and its count of the file's tracked changes, which a reply quotes, holds them.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { reviewCount } from "@agentic-office/service/ao";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { drawing, PAGE_BREAK, para, toc, withTocStyles, writtenEntries } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEADS = ["Summary", "Tides", "Costs"] as const;
const OLD = ["1 Summary⇥2", "1 Tides⇥2", "1 Costs⇥3"];

const report = (): string =>
  withTocStyles(
    wordFile(
      "Report.docx",
      [
        para("Contents"),
        toc([
          [1, "Summary", "2"],
          [1, "Tides", "2"],
          [1, "Costs", "3"],
        ]),
        PAGE_BREAK,
        ...HEADS.flatMap((h) => [para(h, "Heading1"), para(`Words of the part ${h}.`)]),
      ].join(""),
    ),
  );

/** The list's entries once every tracked change is refused: what was inserted gone, what was struck back. */
function refused(xml: string): string[] {
  const back = xml
    .replace(/<w:p>(?:(?!<\/w:p>).)*<w:rPr><w:ins [^>]*\/><\/w:rPr>(?:(?!<\/w:p>).)*<\/w:p>/gsu, "")
    .replace(/<w:ins [^>]*[^/]>.*?<\/w:ins>/gsu, "")
    .replace(/<w:del [^>]*\/>|<w:del [^>]*>|<\/w:del>/gu, "")
    .replace(/w:delText/gu, "w:t");
  return [...back.matchAll(/<w:pStyle w:val="TOC(\d)"\/>((?:(?!<\/w:p>).)*)<\/w:p>/gsu)].map(
    ([, level, runs]) =>
      `${level} ${[...(runs ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/gu)].map((t) => t[1] ?? "⇥").join("")}`,
  );
}

const pages = (summary: readonly string[]) =>
  drawing([
    ["Contents", "Summary 2", "Tides 2", "Costs 3"],
    ["Summary", ...summary],
    ["Tides", "Words of the part Tides."],
    ["Costs", "Words of the part Costs."],
  ]);

describe("a tracked save's table of contents", () => {
  it.each([
    ["page numbers alone", "Words of the part Summary.", "More words of the part Summary.", ["1 Summary⇥2", "1 Tides⇥3", "1 Costs⇥4"]],
    ["an entry and page numbers", "# Tides", "# Tides and wind", ["1 Summary⇥2", "1 Tides and wind⇥3", "1 Costs⇥4"]],
  ])("is tracked and counted: %s", async (_what, from, to, entries) => {
    const file = report();
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
    const env = to.startsWith("#")
      ? drawing([["Contents"], ["Summary", "Words of the part Summary."], ["Tides and wind", "Words of the part Tides."], ["Costs", "Words of the part Costs."]])
      : pages(["More words of the part Summary."]);
    const saved = await runAo(["save", file], env);
    expect(saved.exit, saved.text).toBe(0);
    expect(writtenEntries(file)).toEqual(entries);
    expect(refused(mainXml(file))).toEqual(OLD);
    const held = reviewCount(new Uint8Array(readFileSync(file)));
    const said = /The saved file holds (\d+) tracked changes \((\d+) insertions?, (\d+) deletions?, all by Agent\)/u.exec(saved.text);
    expect(said?.slice(1).map(Number)).toEqual([(held?.insertions ?? 0) + (held?.deletions ?? 0), held?.insertions, held?.deletions]);
    expect(held?.deletions).toBeGreaterThan(0);
    expect(saved.text).toContain("That is tracked too: the old list is struck and the new one inserted.");
  });
});
