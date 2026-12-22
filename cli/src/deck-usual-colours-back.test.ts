// A piece's line whose `words X on Y` is deleted asks for the usual colours deck.md names: the save writes them, the
// words in the usual colour and the piece's own fill taken off, or set to the usual one where the usual colours stand
// on a fill of each piece's own, its receipt says so, and the line then names no colours. A line with two of them is
// refused, naming which to keep.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck, type PieceModel } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = "text box · x 0.90 y {y} w 11.50 h 0.80 · text 24 pt";

/** A starter deck with a second slide of these text box lines under a title, saved. */
async function deck(name: string, boxes: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const lines = boxes.map((b, i) => BOX.replace("{y}", (1.9 + i).toFixed(2)) + b);
  const slide = ['# slide · layout "Title Only"', "title: Rockpool tally", ...lines].join("\n");
  writeFileSync(join(`${file}.ao`, "slides", "02-tally.md"), `${slide}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The piece of slide 2 that holds `words`, what its first words are drawn in, and its fill. */
function drawn(file: string, words: string): { readonly ink: string; readonly fill: PieceModel["fill"] } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const d = opened.ok ? readDeck(opened.doc) : null;
  const s = d?.ok === true ? d.model.slides[1] : undefined;
  if (d?.ok !== true || s === undefined) throw new Error("the deck does not read");
  const i = s.pieces.findIndex((p) =>
    p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text === words)),
  );
  const p = s.pieces[i];
  if (p === undefined) throw new Error(`no piece holds ${words}`);
  return { ink: effectiveRun(d.model, s, { piece: [i] }, 0, 0).color.rgb.toUpperCase(), fill: p.fill };
}

const lineOf = (file: string, words: string): string =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .find((l) => l.endsWith(`: ${words}`)) ?? "";

const usualOf = (file: string): string =>
  /^A text piece's words are .+$/mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[0] ?? "";

it("writes the usual words' colour and takes the piece's own fill off", async () => {
  const file = await deck("Rockpool tally.pptx", [
    ": Limpets held on the ledge.",
    ": Barnacles spread along the wall.",
    ": Periwinkles hid under the wrack.",
    " · words C0504D on EAF0F5: Dogwhelks were few this year.",
  ]);
  expect(usualOf(file)).toBe("A text piece's words are 1C2430 on FFFFFF, unless its line names other colours.");
  expect(lineOf(file, "Dogwhelks were few this year.")).toContain(" · words accent5 on lt2: ");
  edit(file, 2, /: Dogwhelks were/u, (l) => l.replace(" · words accent5 on lt2", ""));
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("Nothing to write");
  expect(saved.text).toMatch(/: \{\w+\} words set to the usual 1C2430, its fill taken off$/mu);
  expect(lineOf(file, "Dogwhelks were few this year.")).not.toMatch(/ · words /u);
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/⚑ colour/u);
  const piece = drawn(file, "Dogwhelks were few this year.");
  expect(piece.ink).toBe("1C2430");
  expect(typeof piece.fill).not.toBe("object");
});

it("writes the usual colour where a text box's own differs from it, as a title's is", async () => {
  // Three slides' titles have the deck's usual colours: a text box's own words are another colour.
  const file = await deck("Rockpool tally two.pptx", [" · words 14304A on FFFFFF: Anemones closed at noon."]);
  for (const n of [3, 4])
    writeFileSync(
      join(`${file}.ao`, "slides", `0${n}-more.md`),
      `# slide · layout "Title Only"\ntitle: Ledge ${n}\n`,
    );
  expect((await ao("save", file)).exit).toBe(0);
  expect(usualOf(file)).toBe("A text piece's words are 14304A on FFFFFF, unless its line names other colours.");
  // The box's own white fill, which the line names as lt1, goes with its words' colour.
  expect(lineOf(file, "Anemones closed at noon.")).toContain(" · words dk2 on lt1: ");
  edit(file, 2, /: Anemones closed/u, (l) => l.replace(" · words dk2 on lt1", ""));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/: \{\w+\} words set to the usual 14304A, its fill taken off$/mu);
  expect(lineOf(file, "Anemones closed at noon.")).not.toMatch(/ · words /u);
  expect(drawn(file, "Anemones closed at noon.").ink).toBe("14304A");
});

it("sets the usual fill where the usual colours stand on each piece's own fill", async () => {
  const file = await deck("Rockpool tally three.pptx", [
    " · words FFFFFF on accent1: Limpets",
    " · words FFFFFF on accent1: Barnacles",
    " · words FFFFFF on accent1: Periwinkles",
    " · words 1C2430 on accent2: Dogwhelks",
  ]);
  expect(usualOf(file)).toBe(
    "A text piece's words are lt1 on accent1, its own fill, unless its line names other colours.",
  );
  edit(file, 2, /: Dogwhelks$/u, (l) => l.replace(/ · words \w+ on accent2/u, ""));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/: \{\w+\} words set to the usual lt1, filled with the usual accent1$/mu);
  expect(lineOf(file, "Dogwhelks")).not.toMatch(/ · words /u);
  expect(drawn(file, "Dogwhelks")).toEqual(drawn(file, "Limpets"));
});

it("refuses a line with two words-on facts, naming what to keep", async () => {
  const file = await deck("Rockpool tally four.pptx", [": Limpets held on the ledge."]);
  const two = " · words C0504D on FFFFFF · words 14304A on FFFFFF: Limpets";
  edit(file, 2, /: Limpets held/u, (l) => l.replace(": Limpets", two));
  const lines = readFileSync(slidePath(file, 2), "utf8");
  writeFileSync(
    slidePath(file, 2),
    `${lines.trimEnd()}\n${BOX.replace("{y}", "3.90")} · words C0504D on FFFFFF · words accent1 on FFFFFF: Wrack\n`,
  );
  const saved = await ao("save", file);
  const refused = saved.text.split("\n").filter((l) => l.includes("two `words … on …` on one line: keep one"));
  // Both lines are refused for one reason, so they are one entry.
  expect(refused).toHaveLength(1);
  expect(refused[0]).toMatch(/ lines \d+ and \d+: not written: /u);
  expect(drawn(file, "Limpets held on the ledge.").ink).toBe("1C2430");
});
