// ao look, with a stand-in for LibreOffice: what it says of the pages it drew and of those it did not, what stays of
// the drawings before where its time runs out, and what it answers where there is nothing to draw.
import { chmodSync, existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { para, run, tracked, word } from "../../calls/src/testing/word.ts";
import { file, p } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { generatedDeck } from "./testing/decks.ts";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { facedPages } from "./testing/faced-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, KINDS, put } from "./testing/kinds.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";
import { textPdf } from "./testing/toc.ts";

const made: string[] = [];
afterEach(() => {
  removeCopies();
  removeCanned();
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
});

const CREELS = ["Creels are mended on the slip.", "Floats are painted red.", "Bait is salted overnight."];
const POTS = ["Pots are hauled before noon.", "Berried hens go back.", "Bands are kept in the locker."];

test("a look of some pages names what is wrong on every page, and says what its drawing leaves out", async () => {
  const pending = para(run("Ropes are coiled ") + tracked("del", 7, "twice") + tracked("ins", 8, "by hand").replace("Tove Berg", "Odo Pelt"));
  const shore = written("Shore.docx", word(CREELS.map((t) => p(t)).join("") + para(run("Hauling"), { props: '<w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/>' }) + POTS.map((t) => p(t)).join("") + pending));
  const { env } = cannedSoffice([textPdf([CREELS.slice(0, 2), [...CREELS.slice(2), "Hauling"], [...POTS, "Ropes are coiled by hand"]])]);
  await runAo(["open", shore], env);
  const [some, all] = [await runAo(["look", shore, "--pages", "1"], env), await runAo(["look", shore], env)];
  const note = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("page 2: its last line is"));
  expect([note(some.text).length, note(all.text)]).toEqual([1, note(some.text)]);
  expect(some.text).toContain("1 of the 3 pages drawn");
  expect(some.text.split("\n").filter((l) => /^page \d+ · /u.test(l))).toHaveLength(1);
  expect(all.text).toContain("Not drawn: the file's 2 pending changes, which a reader of it in Word still sees marked (1 by Tove Berg, 1 by Odo Pelt).");
});

test("a typeface that is not here is named with what drew it, once a session, and one of its own widths is not", async () => {
  const set = (text: string, face: string): string => `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const looks = async (face: string, drewIt: string): Promise<string[][]> => {
    const path = written("Shore.docx", file(...CREELS.map((t) => set(t, face))));
    const { env } = cannedSoffice([facedPages([CREELS.map((t) => [`BAAAAA+${drewIt}`, t] as const)])]);
    await runAo(["open", path], env);
    const said: string[][] = [];
    for (const more of [{}, {}, { CLAUDE_CODE_SESSION_ID: "slip" }]) said.push((await runAo(["look", path], { ...env, ...more })).text.split("\n").filter((l) => l.includes("not installed here")));
    return said;
  };
  const told = [expect.stringContaining('"Georgia" is not installed here, drawn with DejaVu Sans')];
  expect(await looks("Georgia", "DejaVuSans")).toEqual([told, [], told]);
  expect(await looks("Calibri", "Carlito")).toEqual([[], [], []]);
});

/** A stand-in that draws six blank pages, at once or later than any limit here, and counts its calls. */
function slow(): { readonly env: NodeJS.ProcessEnv; readonly late: (...args: string[]) => ReturnType<typeof runAo>; readonly count: () => number } {
  const dir = mkdtempSync(join(tmpdir(), "ao-late-"));
  made.push(dir);
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(6, 2));
  writeFileSync(join(dir, "count"), "");
  const script = ["#!/bin/sh", 'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done', `echo one >> "${dir}/count"`, `[ -f "${dir}/slow" ] && sleep 30`, 'b=$(basename "$last")', `mkdir -p "$out" && cp "${dir}/pages.pdf" "$out/\${b%.*}.pdf"`, ""];
  writeFileSync(join(dir, "soffice"), script.join("\n"));
  chmodSync(join(dir, "soffice"), 0o755);
  const env = { PATH: process.env["PATH"] ?? "", SOFFICE: join(dir, "soffice") };
  const late = async (...args: string[]): ReturnType<typeof runAo> => {
    writeFileSync(join(dir, "slow"), "");
    const said = await runAo(args, { ...env, AO_LIMIT_S: "2" });
    rmSync(join(dir, "slow"));
    return said;
  };
  return { env, late, count: () => readFileSync(join(dir, "count"), "utf8").split("\n").length - 1 };
}
const pictures = (path: string): string[] => (existsSync(`${path}.pages`) ? readdirSync(`${path}.pages`).sort().map((name) => join(`${path}.pages`, name)) : []);
const named = (text: string): string[] => [...text.matchAll(/^(\/\S.*?\.png) · /gmu)].map((m) => m[1] ?? "").sort();

test("one drawing serves every look until the file changes, a look out of time keeps and names the pictures that still show it, and a close takes all away", async () => {
  const { env, late, count } = slow();
  const deck = written("Deck.pptx", generatedDeck("briefing.6"));
  await runAo(["open", deck], env);
  for (const more of [[], [], ["--pages", "2"]]) await runAo(["look", deck, ...more], env);
  expect([count(), pictures(deck).length]).toEqual([1, 6]);
  const all = pictures(deck);
  const three = join(`${deck}.pages`, basename(slidePath(deck, 3)).replace(/md$/u, "png"));
  edit(deck, 3, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} (revised)`);
  await late("save", deck);
  const looked = await late("look", deck);
  const rest = all.filter((path) => path !== three);
  expect([looked.exit, pictures(deck), named(looked.text)]).toEqual([1, rest, rest]);
  expect(looked.text).toContain("--pages 3 draws them.");
  await runAo(["close", deck], env);
  expect(readdirSync(dirname(deck))).toEqual(["Deck.pptx"]);
});

test("a look of a Word file or a PDF that runs out of time names the pages drawn before, and says where they show the file as it was", async () => {
  const { env, late } = slow();
  const slip = put("a Word file");
  await runAo(["look", slip], env);
  const all = pictures(slip);
  const same = await late("look", slip);
  expect([all.length, named(same.text)]).toEqual([6, all]);
  writeFileSync(slip, file(p("Another word.")));
  const changed = await late("look", slip);
  expect([named(changed.text), pictures(slip), changed.text]).toEqual([[], all, expect.stringContaining("as it was before its last change")]);
  const rules = put("a PDF");
  await runAo(["look", rules], env);
  const looked = await runAo(["look", rules], { AO_LIMIT_S: "0.001" });
  expect([looked.exit, named(looked.text)]).toEqual([0, pictures(rules)]);
});

test("a look of a file that is not there, or that does not convert, ends with 2 and one line", async () => {
  for (const { name } of Object.values(KINDS)) expect(await ao("look", `/tmp/none/${name}`)).toEqual({ exit: 2, text: `ao: no file /tmp/none/${name}` });
  const said = await runAo(["look", put("a Word file")], { SOFFICE: "/usr/bin/true" });
  expect([said.exit, said.text]).toEqual([2, expect.stringMatching(/^ao look: load_failed:/u)]);
});
