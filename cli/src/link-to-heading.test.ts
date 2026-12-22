// A link typed as Markdown names a heading, by its words in lower case with "-" between (`[the fees](#mooring-fees)`
// for "Mooring fees"), leads to that heading: the save puts a bookmark there and the link leads to it, on a heading of
// the file or one typed in the same save. A name that fits no heading, or two, is left out and said.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { aoMade } from "./testing/lists.ts";
import { bookmark, decided, linksIn, par, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (inner: string): string => `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${inner}</w:p>`;
const moorings = (more = ""): string =>
  wordFile(
    "Moorings.docx",
    heading(run("Berths")) + par(run("Ten berths are let by the year.")) + heading(run("Mooring fees")) + par(run("Paid in May.")) + more,
  );

async function saving(file: string, edit: (ls: string[]) => string[], exit: number, ...flags: string[]): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(exit);
  return out.text;
}
const saved = (file: string, edit: (ls: string[]) => string[], ...flags: string[]): Promise<string> =>
  saving(file, edit, 0, ...flags);

/** The words of the paragraph each bookmark starts in, by its name. */
const places = (xml: string): Record<string, string> =>
  Object.fromEntries(
    (xml.match(/<w:p(?: [^>]*)?>.*?<\/w:p>/gsu) ?? []).flatMap((p) =>
      [...p.matchAll(/<w:bookmarkStart [^>]*w:name="([^"]*)"/gu)].map((m) => [m[1] ?? "", wordsOf(p)]),
    ),
  );
const SEE = "See [the fees](#mooring-fees) first.";
const LED = [["the fees", "#mooring_fees"]];

describe("a link that names a heading by its words", () => {
  it("leads to the heading, from a line changed", async () => {
    const file = moorings();
    const said = await saved(file, (ls) => ls.map((l) => l.replace("Ten berths", "[Ten berths](#mooring-fees)")));
    expect(linksIn(file)).toEqual([["Ten berths", "#mooring_fees"]]);
    expect(places(mainXml(file))).toEqual({ mooring_fees: "Mooring fees" });
    expect(said).toMatch(/body\.md line 3: bookmark "mooring_fees" put on this heading/u);
    expect(bodyLines(file).join("\n")).toContain("[Ten berths](#mooring_fees)");
    expect((await runAo(["save", file], {})).text).toMatch(/^Nothing to save/u);
  });

  it("leads to it from a new line, tracked, and says that the bookmark is not tracked", async () => {
    const file = moorings();
    const said = await saved(file, inserted("Ten berths", SEE), "--track");
    expect(linksIn(file)).toEqual(LED);
    expect(places(decided(file, "accept"))).toEqual({ mooring_fees: "Mooring fees" });
    expect(wordsOf(decided(file, "reject"))).toBe("BerthsTen berths are let by the year.Mooring feesPaid in May.");
    expect(said).toMatch(/bookmark "mooring_fees" put on this heading.*not tracked/u);
  });

  it.each([[[]], [["--track"]]])("leads to a heading typed in the same save %j", async (flags) => {
    const file = moorings();
    await saved(file, inserted("Paid in May", "# Winter storage", "Ashore from [November](#winter-storage)."), ...flags);
    expect(linksIn(file)).toEqual([["November", "#winter_storage"]]);
    expect(places(mainXml(file))).toEqual({ winter_storage: "Winter storage" });
  });

  it("leads each line of a list to its heading in a new document, and from a table's cell", async () => {
    const file = await aoMade("New.docx", [
      "- [Berths](#berths)",
      "- [Fees & deposits](#fees--deposits)",
      "# Berths",
      "| Berth | See |",
      "| North | [fees](#fees-deposits) |",
      "",
      "# Fees & deposits",
      "Paid in May.",
    ]);
    expect(linksIn(file)).toEqual([
      ["Berths", "#berths"],
      ["Fees &amp; deposits", "#fees_deposits"],
      ["fees", "#fees_deposits"],
    ]);
    expect(places(mainXml(file))).toEqual({ berths: "Berths", fees_deposits: "Fees &amp; deposits" });
  });

  it("leads to a heading whose words the save changes, by its new words, and to one it moves", async () => {
    const file = moorings();
    await saved(file, (ls) => inserted("Ten berths", SEE.replace("mooring", "yearly"))(ls.map((l) => l.replace("Mooring", "Yearly"))));
    expect(places(mainXml(file))).toEqual({ yearly_fees: "Yearly fees" });
    const other = moorings();
    await saved(other, (ls) => {
      const k = ls.findIndex((l) => l.includes("Mooring fees"));
      return [ls[k] ?? "", ...ls.slice(0, k), SEE, ...ls.slice(k + 1)];
    });
    expect(linksIn(other)).toEqual(LED);
    expect(places(mainXml(other))).toEqual({ mooring_fees: "Mooring fees" });
  });

  it("leads to a heading with a typed number, by its words with the number or without it", async () => {
    const file = moorings(heading(run("2.1 Winter storage")) + par(run("Ashore from November.")));
    await saved(file, inserted("Ten berths", "See [here](#21-winter-storage) or [there](#winter-storage)."));
    expect(new Set(linksIn(file).map(([, to]) => to)).size).toBe(1);
    expect(Object.values(places(mainXml(file)))).toEqual(["2.1 Winter storage"]);
  });

  it("uses the bookmark an earlier save put there", async () => {
    const file = moorings();
    await saved(file, inserted("Ten berths", SEE));
    await saved(file, inserted("Paid in May", "As [the fees](#mooring-fees) say."));
    expect(linksIn(file)).toEqual([...LED, ...LED]);
    expect(mainXml(file).match(/<w:bookmarkStart/gu)).toHaveLength(1);
  });

  it("takes another name where a bookmark elsewhere has it, and the bookmark where the link names that", async () => {
    const file = moorings(par(bookmark(7, "mooring_fees", run("The old list."))));
    await saved(file, inserted("Ten berths", SEE, "Or [the list](#mooring_fees)."));
    expect(linksIn(file)).toEqual([["the fees", "#mooring_fees_2"], ["the list", "#mooring_fees"]]);
    expect(places(mainXml(file))).toEqual({ mooring_fees_2: "Mooring fees", mooring_fees: "The old list." });
  });
});

describe("a link whose name", () => {
  it("fits two headings is left out, and the lines of both are said", async () => {
    const file = moorings(heading(run("Mooring fees")));
    const said = await saving(file, inserted("Ten berths", SEE), 1);
    expect(linksIn(file)).toEqual([]);
    expect(wordsOf(mainXml(file))).toContain("See the fees first.");
    expect(said).toMatch(/"mooring-fees" names 2 headings \(body\.md line 4, body\.md line 6\)/u);
  });

  it("fits none is left out", async () => {
    const file = moorings();
    const said = await saving(file, inserted("Ten berths", "See [the rates](#rates) first."), 1);
    expect(linksIn(file)).toEqual([]);
    expect(said).toMatch(/no heading has those words, and the file has no bookmark "rates"/u);
  });
});
