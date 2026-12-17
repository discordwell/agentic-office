// After a save that writes every line, the folder is the one an open of the saved file lays out: the body split at the
// same points, with README.md's body lines and styles.md's line numbers. A partly written save keeps each file that
// holds a refused line as the agent left it and lays out the rest as an open would, unless that moves a block into or
// out of such a file: then the body keeps the turn's files until a save writes every line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { filesUnder } from "@agentic-office/host/store";
import { runAo } from "./cli.ts";
import { bodyFiles, copied, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const words = (k: number): string =>
  `Entry ${k} of the rota names who waters the beds on the north terrace, and who sweeps the paths after.`;
/** A section long enough for three body files, then a short one in a fourth. */
const ROTA = [
  heading("Rota"),
  ...[...Array(300).keys()].map((k) => para(words(k))),
  heading("Tools"),
  ...[...Array(8).keys()].map((k) => para(words(500 + k))),
].join("");
const FILES = ["body/01-rota.md", "body/01-rota.2.md", "body/01-rota.3.md", "body/02-tools.md"];
/** The files as a listing of the folder gives them. */
const LISTED = [...FILES].sort();
/** Longer than any line of the rota, so the first file cannot take it and keep its last block. */
const NEW =
  "A new entry: the shed is locked at dusk, the key hangs by the back door, and whoever finds it open says so at the next meeting.";

const textOf = (file: string, path: string): string =>
  readFileSync(join(`${file}.ao`, path), "utf8");
const linesOf = (file: string, path: string): string[] =>
  textOf(file, path)
    .split("\n")
    .filter((l) => l !== "");
/** One body file's lines through `edit`. */
const edited = (file: string, path: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(join(`${file}.ao`, path), edit(textOf(file, path).split("\n")).join("\n"));
/** The line holding `w`, with `more` written after it. */
const added =
  (w: string, more: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => (l.includes(w) ? `${l}${more}` : l));

/** Every file of the folder but .state/, by path, anchors left out: two layouts of one file differ only in anchors. */
const folderOf = (file: string): Map<string, string> =>
  new Map(
    filesUnder(`${file}.ao`)
      .filter((p) => !p.startsWith(".state/"))
      .map((p) => [p, textOf(file, p).replaceAll(/\{[0-9a-z]{6}\}/gu, "{}")]),
  );
/** The folder an open of a copy of the file lays out. */
async function reopened(file: string): Promise<Map<string, string>> {
  const copy = copied(file, "Rota.docx");
  expect((await runAo(["open", copy], {})).exit).toBe(0);
  return folderOf(copy);
}
/** Every anchor of the body, file after file. */
const anchorsOf = (file: string): string[] =>
  bodyFiles(file).flatMap((p) =>
    linesOf(file, p).flatMap((l) => /^\{([0-9a-z]{6})\}/u.exec(l)?.[1] ?? []),
  );

describe("the folder after a save", () => {
  it("is the folder an open of the saved file lays out, though a new line moves a split point", async () => {
    const file = wordFile("Rota.docx", ROTA);
    await runAo(["open", file], {});
    expect(bodyFiles(file)).toEqual(LISTED);
    const last = (linesOf(file, FILES[0] ?? "").at(-1) ?? "").replace(/^\{\w+\} /u, "");
    edited(file, FILES[0] ?? "", inserted(words(20), NEW));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    // The first file's last block is in the second now, as a fresh layout splits the body.
    const holding = bodyFiles(file).filter((p) => textOf(file, p).includes(last));
    expect(holding).toEqual([FILES[1]]);
    expect(folderOf(file)).toEqual(await reopened(file));
  });

  it("partly written keeps the file of a refused line as written, and lays out the rest as an open does", async () => {
    const file = wordFile("Rota.docx", ROTA);
    await runAo(["open", file], {});
    edited(file, FILES[0] ?? "", inserted(words(20), NEW));
    edited(file, FILES[3] ?? "", added(words(503), " ⟦page break⟧"));
    const held = textOf(file, FILES[3] ?? "");
    expect((await runAo(["save", file], {})).exit).toBe(1);
    const mine = folderOf(file);
    const fresh = await reopened(file);
    expect(textOf(file, FILES[3] ?? "")).toBe(held);
    mine.delete(FILES[3] ?? "");
    fresh.delete(FILES[3] ?? "");
    expect(mine).toEqual(fresh);
  });

  it("partly written keeps the turn's files where a new split would move a block of a refused line's file, until a save writes every line", async () => {
    const file = wordFile("Rota.docx", ROTA);
    await runAo(["open", file], {});
    const before = anchorsOf(file);
    edited(file, FILES[0] ?? "", inserted(words(20), NEW));
    edited(file, FILES[2] ?? "", added(words(290), " ⟦page break⟧"));
    const held = textOf(file, FILES[2] ?? "");
    expect((await runAo(["save", file], {})).exit).toBe(1);
    const after = anchorsOf(file);
    expect({
      files: bodyFiles(file),
      held: textOf(file, FILES[2] ?? ""),
      once: new Set(after).size === after.length,
      kept: before.every((a) => after.includes(a)),
    }).toEqual({ files: LISTED, held, once: true, kept: true });
    edited(file, FILES[2] ?? "", (lines) => lines.map((l) => l.replace(" ⟦page break⟧", "")));
    edited(file, FILES[3] ?? "", added(words(503), " Gloves are in the box."));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(folderOf(file)).toEqual(await reopened(file));
  });
});
