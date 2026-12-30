// What a save of a Word file says beside the lines it wrote: what it did that no line asked for, what the lines took that
// they did not say, and what the text now holds that the file gave nowhere.
import { appendFileSync } from "node:fs";
import { afterEach, expect, test, vi } from "vitest";
import { heard } from "@agentic-office/service/ao";
import { deck, title } from "../../calls/src/testing/decks.ts";
import { para, partOf, run } from "../../calls/src/testing/word.ts";
import { cell, file, grid, p, under, written } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { editBody, removeCopies, written as laid } from "./testing/files.ts";
import { ao, filesIn } from "./testing/kinds.ts";
import { begin, drawing, fld, toc, withTocStyles } from "./testing/toc.ts";
import { openedOn, savedOn, type Edit, type OnDisk } from "./testing/word-saved.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(() => {
  vi.restoreAllMocks();
  removeCopies();
});

const saved = async (bytes: Uint8Array, typed: Edit, ...flags: string[]): Promise<OnDisk> => savedOn(await openedOn(bytes, "Stall rules.docx", ...flags), typed);
const saying = (s: OnDisk, words: string): string[] => s.said.split("\n").filter((l) => l.includes(words));

test("what a save did that no line asked for is told, also where another line is refused", async () => {
  const rules = file(p("Stalls open at seven. Stalls shut early on fair days."), p("Bring your own awning."), grid("", cell("Goods") + cell("Cost"), cell("Rope") + cell("4.20")), p("Prices are per metre."));
  const struck = await saved(rules, (l) => under("Stalls open", '  ↳ comment on "Stalls shut early on fair days.": Every day is one now.')(under("Bring your own", '  ↳ comment on "a striped canopy": Which one?')(written([" Stalls shut early on fair days.", ""])(l))), "--track");
  expect([struck.exit, struck.said]).toEqual([1, expect.stringContaining("Not written")]);
  expect(saying(struck, 'the comment on "Stalls shut early on fair days." also takes in the kept word "seven."')).toHaveLength(1);
  const table = await saved(rules, written(["| Goods | Cost |", "| Item | Price | Stock |"], ["| Rope | 4.20 |", "| Line | 3.10 | 12 |"]));
  expect(saying(table, "the table's rows no longer fit its columns, so it was saved as a new table")).toHaveLength(1);
  const item = await saved(rules, under("Bring your own", "- 1. Bring a torch."));
  expect(saying(item, "the typed number was dropped; the document numbers the line")).toHaveLength(1);
});

test("a line made a row of a new table is told as taken out and put in, and as tracked only where it is", async () => {
  for (const flags of [[], ["--track"]]) {
    const s = await saved(file(p("Club news"), p("Meet on the green.")), written([/^(\{\w{6}\}) (Meet on the green\.)$/u, "$1 | $2 | Rendez-vous au parc. |"]), ...flags);
    const told = saying(s, "became a row of a new table");
    expect([told.length, told[0]?.includes("each tracked as such")]).toEqual([1, flags.length > 0]);
  }
});

test("a date that the file gave nowhere is named; one that it had when it was opened is not, though an earlier save took it out", async () => {
  const s = await saved(file(p("Dates below."), grid("", cell("14 May 2027") + cell("Hall"), cell("21 May 2027") + cell("Green"))), (l) => l.filter((x) => !/\||⟦table/u.test(x)));
  const again = await savedOn(s.path, under("Dates below.", "| 14 May 2027 | Hall |", "| 2 June 2027 | Barn |"));
  const named = again.said.split("\n").filter((l) => /^- body\.md line \d+: "/u.test(l)).join("\n");
  expect([named.includes("2 June 2027"), named.includes("14 May 2027")]).toEqual([true, false]);
});

test("the look that new lines take from those beside them is told in one note, and not of a line that writes its look", async () => {
  const cover = file(...["Annual report", "Parks committee", "June"].map((t) => para(run(t), { props: '<w:jc w:val="center"/>' })));
  const s = await saved(cover, under("June", "[12 pt after] The year in brief.", "[12 pt after] Three parks reopened.", "[12 pt after · centered] Budget."));
  expect(saying(s, "took look words you did not write")).toEqual([expect.stringContaining("[centered] on body.md lines 4-5")]);
});

test("with changes tracked a sentence written anew is told as struck and typed whole, and some words of one by those words", async () => {
  const [rule, now] = ["The tenant may keep one small dog in the flat, provided that it is kept on a lead in the shared hallways and is never left alone", "No animals of any kind may be brought into the building without the written consent of the landlord"];
  const s = await saved(file(p(`Rent is due by cheque. Keep the hall clean. ${rule}.`), para(run(rule.slice(0, 45)) + run(`${rule.slice(45)}.`)), p("Water the beds on Monday at noon.")), written([rule, now], [" by cheque", ""], ["Monday at noon", "Friday at dusk"]), "--track");
  const told = (line: number): string => saying(s, `- body.md line ${line}`)[0] ?? "";
  const seen = [1, 3, 5].map((_, k) => s.said.split("\n").filter((l) => /^- body\.md line \d+/u.test(l))[k] ?? told(k));
  const arrows = (l: string): number => (l.match(/→/gu) ?? []).length;
  expect(seen.map((l) => [l.includes(`typed "${now.slice(0, 20)}`), l.includes("struck"), arrows(l)])).toEqual([[true, true, 1], [true, true, 0], [false, false, expect.any(Number)]]);
  expect(arrows(seen[2] ?? "")).toBeGreaterThan(0);
  expect(partOf(s.bytes)).toContain("<w:del ");
});

test("what a save writes after the lines, the pages counted in a header and a table of contents, is no part of what it proves unchanged", async () => {
  const pottery = (count: string, entry?: string): string => {
    const header = `<w:p>${run("Pages: ")}${begin(" NUMPAGES ")}${run(count)}${fld("end")}</w:p>`;
    const body = `${entry === undefined ? "" : toc([[1, entry, "1"]])}${p("Firing", '<w:pStyle w:val="Heading1"/>')}${p("The kiln is lit on Mondays.")}<w:sectPr><w:headerReference w:type="default" r:id="rIdHead1"/></w:sectPr>`;
    return withTocStyles(wordFileWithParts("Pottery notes.docx", body, [{ id: "rIdHead1", file: "header1.xml", kind: "header", blocks: header }]));
  };
  for (const [path, unchanged] of [
    [pottery("9"), "every other block, headers and footers but for the page count,"],
    [pottery("2"), "every other block, headers and footers,"],
    [pottery("2", "Glazing"), "every other block but for the table of contents, headers and footers,"],
  ] as const) {
    await ao("open", path);
    editBody(path, (ls) => ls.map((l) => l.replace("Mondays", "Tuesdays")));
    const { text } = await runAo(["save", path], drawing([["Firing"], ["The kiln is lit on Tuesdays."]]));
    expect(text).toContain(`Proven unchanged: ${unchanged}`);
  }
});

test("a save that runs long says how far it is, on the command line and to the client of MCP, and a quick one does not", async () => {
  const typedDeck = async (): Promise<string> => {
    const path = laid("Saltworks.pptx", deck(Array.from({ length: 6 }, (_, k) => ({ id: 256 + k, shapes: title(`Pan ${k + 1}`) }))));
    await ao("open", path);
    for (const f of filesIn(path).filter((name) => name.includes("/slides/"))) appendFileSync(f, [1, 2, 3].map((k) => `text box · x ${k * 3}.00 y 3.00 w 2.50 h 0.40: Rake ${k}\n`).join(""));
    return path;
  };
  const [quick, long, client]: string[][] = [[], [], []];
  const paths = [await typedDeck(), await typedDeck(), await typedDeck()];
  await heard((line) => quick?.push(line), () => ao("save", paths[0] ?? ""));
  // Each reading of the clock is a thousand times as long after the first as it is.
  const real = performance.now.bind(performance);
  const from = real();
  vi.spyOn(performance, "now").mockImplementation(() => from + (real() - from) * 1000);
  expect((await heard((line) => long?.push(line), () => ao("save", paths[1] ?? ""))).text).toContain("Saved Saltworks.pptx: 18 changes written.");
  const server = aoServer({ PATH: "" });
  await server.service.call("save", { path: paths[2] }, (line) => void client?.push(line));
  await server.close();
  const far = (lines: readonly string[] = []): boolean => lines.some((l) => /^\d+ s: the deck is being saved, \d+ of 18 changes made, none in the file yet\.$/u.test(l));
  expect([quick, far(long), far(client)]).toEqual([[], true, true]);
});
