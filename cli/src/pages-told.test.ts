// What a save says of a Word file's pages, which a stand-in for LibreOffice draws: a heading at a page's foot with its
// text over the page, a row cut in two, the lines to sign alone, a page of a few lines, each with its place, its words and
// what puts it right, and only where the file did not have it as it was opened.
import { diskHost, useHost } from "@agentic-office/host/host";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { each } from "../../calls/src/testing/each.ts";
import { para, run } from "../../calls/src/testing/word.ts";
import { cell, file, grid, p, under } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { textPdf } from "./testing/toc.ts";
import { openedOn } from "./testing/word-saved.ts";

const made: string[] = [];
afterEach(() => {
  removeCopies();
  removeCanned();
  useHost(diskHost);
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
});

const A = ["The sluice opens an hour after high water.", "Barley is weighed before it reaches the hopper.", "Stones are dressed twice in a dry winter.", "Sacks are tied with tarred twine.", "The wheel is stopped by hand at dusk.", "Grease for the pinion hangs by the stair."];
const B = ["Swallows nest above the grain loft.", "The causeway floods at spring tides.", "Visitors cross by the upper footbridge.", "Flour is sifted through three meshes.", "Bran goes to the farm across the creek.", "The bell rings when the hopper runs low."];
const NEW = "The mill is shut on the first Sunday in March.", RACE = "Upkeep of the race";
const SIGNED = ["Miller: ________________", "Date: ________________"];
/** A heading that does not keep with the next, as some programs write theirs. */
const heading = (text: string): string => para(run(text), { props: '<w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/>' });
const paras = (...texts: readonly string[]): string => texts.map((t) => p(t)).join("");
const ROWS = [["Pair", "Grain"], ["French burr", "Wheat for the baker"], ["Derby peak", "Oats and beans, coarse, for the stable"], ["Cullen", "Rye"]] as const;
const TABLE = grid("", ...ROWS.map((r) => r.map((t) => cell(t)).join("")));
const HEADED = TABLE.replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>");
const drawnRows = ROWS.map((r) => r.join("\t"));
/** Lines that fill a page: a row that is cut is named where it stands low on one. */
const FULL = [...A, ...B, ...Array.from({ length: 14 }, (_, k) => `Tray ${k + 21} is oiled in week ${k + 3}.`)];
const withNew = (lines: readonly string[]): string[] => lines.toSpliced(2, 0, NEW);
const REPORT = file(paras(...A), heading(RACE), paras(...B));
const [SOUND, LEFT] = [[A, [RACE, ...B]], [[...withNew(A), RACE], B]];
type Pages = readonly (readonly string[])[];

/** What a save says is new on its pages, once a line is put in under the second: drawn as `now`, and as `was` when it was opened. */
async function told(bytes: Uint8Array, now: Pages, was: Pages, env: NodeJS.ProcessEnv = {}, ...flags: string[]): Promise<{ readonly path: string; readonly news: string; readonly text: string; readonly drawings: number }> {
  const path = await openedOn(bytes, "Mill.docx", ...flags);
  editBody(path, under(A[1] ?? "", NEW));
  const soffice = cannedSoffice([now, was].map((pages) => textPdf(pages.map((x) => [...x]))));
  const { text } = await runAo(["save", path], { ...env, ...soffice.env });
  const lines = text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("New on its pages since ao open"));
  const rest = at < 0 ? [] : lines.slice(at + 1);
  const end = rest.findIndex((l) => !l.startsWith("- "));
  return { path, text, drawings: soffice.sent().length, news: (end < 0 ? rest : rest.slice(0, end)).join("\n") };
}
/** What was said, with each line's name as the words it stands for. */
const inWords = (path: string, news: string): string =>
  news.replace(/\{(\w{6})\}/gu, (all, name: string) => {
    const line = bodyLines(path).find((l) => l.startsWith(`{${name}}`));
    return line === undefined ? all : `<${line.slice(9).replace(/^(?:\[[^\]]*\] )?(?:# )?/u, "").split(" ").slice(0, 2).join(" ")}>`;
  });

test("each fault that a save makes on its pages is named with its place, its words and what puts it right", async () => {
  await each([
    ["a heading at a page's foot", REPORT, LEFT, SOUND, `- page 1: its last line is the heading <Upkeep of> "${RACE}", and the text under it starts page 2. [keep with next] on <Upkeep of>`],
    ["one with a short line under it", file(paras(...A), heading(RACE), paras("Last read 3 May", ...B)), [[...withNew(A), RACE, "Last read 3 May"], B], [A, [RACE, "Last read 3 May", ...B]], `- page 1: its last lines are the heading <Upkeep of> "${RACE}" and the one short line under it, <Last read>`],
    ["two headings in a row", file(paras(...A), heading("Upkeep"), heading("The race"), paras(...B)), [[...withNew(A), "Upkeep", "The race"], B], [A, ["Upkeep", "The race", ...B]], '- page 1: its last lines are the headings <Upkeep> "Upkeep" and <The race> "The race"'],
    ["a row cut in two", file(paras(...FULL), TABLE, p("Counted in May.")), [[...withNew([...FULL]), ...drawnRows.slice(0, 2), "Derby peak\tOats and beans,"], ["coarse, for the stable", drawnRows[3] ?? "", "Counted in May."]], [[...FULL], [...drawnRows, "Counted in May."]], "whose other lines are on page 2. [rows not split] on the table's ⟦table⟧ line keeps each row on one page."],
    ["the lines to sign alone", file(paras(...A, ...SIGNED)), [withNew(A), SIGNED], [[...A, ...SIGNED]], "- page 2: it holds only the lines to sign, <Miller: ________________> to <Date: ________________>, apart from the text they sign. [keep with next] on <Grease for>"],
    ["a last page of a few lines", file(paras(...A, ...B)), [withNew([...A, ...B.slice(0, 4)]), B.slice(4)], [[...A, ...B]], "- page 2, the last: it holds only 2 lines, from <Bran goes>"],
    ["a page's worth grown onto a second", file(paras(...A, ...B)), [withNew(A), B], [[...A, ...B]], "- page 2: the file was one page when it was opened, and its last 6 lines, from <Swallows nest> on, now stand on a second."],
  ], async (_, bytes, now, was, says) => {
    const s = await told(bytes, now, was);
    expect(inWords(s.path, s.news)).toContain(says);
  });
});

test("a page that is sound, or that the file had so as it was opened, is not named, and a sound one is drawn once", async () => {
  const sound = await told(REPORT, [withNew(A), [RACE, ...B]], SOUND);
  expect([sound.news, sound.drawings]).toEqual(["", 1]);
  await each([
    ["the heading was there before", REPORT, LEFT, [["Upkeep before"], [...A, RACE], B]],
    ["the short line is all the heading's text", file(paras(...A), ...["Race", "Loft"].map((h) => heading(h) + p(`${h} 10`))), [[...withNew(A), "Race", "Race 10"], ["Loft", "Loft 10"]], [[...A, "Race", "Race 10"], ["Loft", "Loft 10"]]],
    ["whole rows under a header that repeats", file(paras(...FULL), HEADED, p("Counted in May.")), [[...withNew([...FULL]), ...drawnRows.slice(0, 2)], [drawnRows[0] ?? "", ...drawnRows.slice(2), "Counted in May."]], [[...FULL], [...drawnRows, "Counted in May."]]],
    ["the file had two pages", file(paras(...A, ...B)), [withNew(A), B], [A, B]],
  ], async (_, bytes, now, was) => expect((await told(bytes, now, was)).news).toBe(""));
});

test("a fault of the pages that stands is handed over once more before the work ends, and says where the pages are drawn with its changes accepted", async () => {
  const dir = mkdtempSync(join(tmpdir(), "ao-pages-"));
  made.push(dir);
  const env = { CLAUDE_CODE_SESSION_ID: "mill", AO_DATA: dir };
  const s = await told(REPORT, LEFT, SOUND, env, "--track");
  expect(s.text).toContain("New on its pages since ao open, as LibreOffice lays the pages out with its tracked changes accepted");
  const ask = (): ReturnType<typeof runAo> => runAo(["pending", "--session", "mill"], { PATH: "", ...env });
  const [first, second] = [await ask(), await ask()];
  expect([first.exit, second.exit]).toEqual([1, 0]);
  expect(first.text).toContain("- page 1, with its tracked changes accepted: its last line is the heading");
});

test("the pages are those of the program that a person opens the file in once a look had it draw them, and LibreOffice's where it does not answer", async () => {
  const saved = async (...word: (Pages | null)[]): Promise<string[]> => {
    let asked = 0;
    useHost({
      ...diskHost,
      program: () => ({
        name: "Microsoft Word",
        converter: {
          convert: (_, target) => {
            const pages = word[asked++] ?? null;
            return Promise.resolve(pages === null ? { ok: false, refusal: { code: "deadline", detail: "Microsoft Word had not opened it." } } : { ok: true, target, pdf: textPdf(pages.map((x) => [...x])) });
          },
        },
      }),
    });
    const path = await openedOn(REPORT, "Mill.docx");
    const soffice = cannedSoffice([LEFT, SOUND].map((pages) => textPdf(pages.map((x) => [...x]))));
    if (word.length > 0) await runAo(["look", path, "--in", "office"], soffice.env);
    editBody(path, under(A[1] ?? "", NEW));
    return (await runAo(["save", path], soffice.env)).text.split("\n").filter((l) => l.startsWith("New on its pages"));
  };
  expect(await saved(SOUND, LEFT, SOUND)).toEqual(["New on its pages since ao open, as Microsoft Word lays the pages out:"]);
  expect(await saved([[...A, RACE], B], LEFT, [[...A, RACE], B])).toEqual([]);
  for (const word of [[], [SOUND, null]]) expect(await saved(...word)).toEqual([expect.stringContaining("as LibreOffice lays the pages out")]);
});
