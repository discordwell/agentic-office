// A footer, a date, a slide number and a title stand where the layout has them on every slide, so no receipt tells one to
// move out of another piece's way: a table that grows into the footer is told, on its own line, the text size or the rows
// that keep it above it, and another piece over one of them is the one told to move.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const footer: GPiece = {
  kind: "shape",
  name: "foot 9",
  ph: { type: "ftr", idx: 11 },
  box: box(1, 6.9, 8, 0.35),
  body: { paras: [{ runs: [{ text: "Weir and quay", size: 10 }] }] },
};

/** A deck whose slide 1 holds a title, `pieces` and a footer in front of them, opened. */
async function opened(...pieces: GPiece[]): Promise<string> {
  const file = written("Weir.pptx", smallDeck("Weir", [{ layout: "Title Only", pieces: [titleOf("Weir"), ...pieces, footer] }]));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
const text = (file: string): string => readFileSync(slidePath(file, 1), "utf8");
const FOOTER_TOLD = /(?:footer|date|slide number|title)\b[^\n]*moving it /u;

it("a table that grows into the footer is told what keeps it above it, and the footer nothing", async () => {
  const file = await opened();
  const rows = (n: number): string => Array.from({ length: n }, (_, i) => `  | Sluice ${i + 1} | Greased |`).join("\n");
  const path = slidePath(file, 1);
  const table = `table · x 1.00 y 1.80 w 9.00 h 4.80\n  | Gate | State |\n${rows(9)}`;
  writeFileSync(path, text(file).replace(/^\{\w+\} footer/mu, (m) => `${table}\n${m}`));
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(path, text(file).replace(/^( *\| \{\w+\} Sluice 9 .*)$/mu, `$1\n${rows(5).replaceAll("Sluice", "Paddle")}`));
  const grown = await ao("save", file);
  expect(grown.text).toMatch(/in front of table [^\n]*; the ⚑ on \{\w+\}'s foot says what clears it/u);
  expect(grown.text).not.toMatch(FOOTER_TOLD);
  const said = /⚑ the table's foot runs [\d.]+ in past the top of the footer, at y 6\.90 in: add `· (text \d+ pt)`/u.exec(text(file));
  expect(said, text(file)).not.toBeNull();
  edit(file, 1, /\} table /u, (l) => `${l.replace(/ · text [\d–]+ pt/u, "")} · ${said?.[1]}`);
  await ao("save", file);
  expect(text(file)).not.toMatch(/⚑ (?:the table's foot|in front of table)/u);
  expect(text(file)).toMatch(/\} footer · x 1\.00 y 6\.90 /u);
});

it("a box under the footer is the one told to move, and that clears it", async () => {
  const note: GPiece = { ...footer, name: "Note 4", textBox: true, box: box(1, 6.5, 5, 0.6), body: { paras: [{ runs: [{ text: "Paddles up at six" }] }] } };
  const { ph: _, ...plain } = note as GPiece & { ph?: unknown };
  const file = await opened(plain as GPiece);
  edit(file, 1, /Paddles up at six/u, (l) => l.replace("y 6.50", "y 6.70"));
  const saved = (await ao("save", file)).text;
  expect(saved).not.toMatch(FOOTER_TOLD);
  const [, by = ""] = /footer: in front of text box [^\n]*; moving \{\w+\} up ([\d.]+) in clears it/u.exec(saved) ?? [];
  expect(by, saved).not.toBe("");
  edit(file, 1, /Paddles up at six/u, (l) => l.replace("y 6.70", `y ${(6.7 - Number(by)).toFixed(2)}`));
  await ao("save", file);
  expect(text(file)).not.toContain("⚑ in front of");
});
