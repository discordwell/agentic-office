// A word its box is too narrow for is drawn broken over two lines for as long as it stands so: its line never says
// `fits`, each save's last lines and the end of the work name it until it is mended, with the width that keeps it whole,
// and a deck that is opened with one shows its ⚑ without calling it new. Words of a script that breaks between any two
// characters are not broken.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const NOTES = /^notes /u;
const quay = (): string =>
  written(
    "Quay.pptx",
    smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Weigh", 2, "Weigh it at the gate")] }]),
  );
const label = (words: string, w: string, h = "0.25"): string =>
  `text box · x 9.00 y 4.20 w ${w} h ${h} · text 9 pt: ${words}`;
const add = (file: string, line: string): void => edit(file, 1, NOTES, (l) => `${line}\n${l}`);
/** A saved deck's last list, the ⚑ lines of its slide, and the label's own line. */
const last = (text: string): string[] => {
  const at = text.split("\n").findLastIndex((l) => l.startsWith("Faults new since ao open") || l.startsWith("No fault new"));
  return text.split("\n").slice(at);
};
const linesOf = (file: string): string[] => readFileSync(slidePath(file, 1), "utf8").split("\n");
const ownLine = (file: string, words: string): string => linesOf(file).find((l) => l.includes(" text box · ") && l.endsWith(`: ${words}`)) ?? "";

describe("a word broken inside itself", () => {
  it("is named by every save until its box holds it, and before the close", async () => {
    const file = quay();
    await ao("open", file);
    add(file, label("No", "0.28"));
    const first = last((await ao("save", file)).text);
    expect(first).toHaveLength(2);
    expect(first[1]).toMatch(/: ⚑ "No" breaks "No" inside the word, which is wider than its box: .*`w (\d\.\d\d)` keeps it whole/u);
    expect(ownLine(file, "No")).not.toContain("fits");
    edit(file, 1, /Weigh it at the gate$/u, (l) => l.replace("Weigh it", "Weigh them"));
    expect(last((await ao("save", file)).text)).toEqual([first[0], expect.stringContaining('breaks "No" inside the word')]);
    const held = await ao("close", file);
    expect(held.exit).toBe(1);
    expect(held.text).toMatch(/- slide 1, text box "No": its word "No" is broken over two lines\. In slides\/01-\w+\.md line \d+ write `w \d\.\d\d` for `w 0\.28`, which keeps it whole; else a smaller `text N pt` or a shorter word\./u);
    const w = /`w (\d\.\d\d)` for/u.exec(held.text)?.[1] ?? "";
    edit(file, 1, / w 0\.28 /u, (l) => l.replace(" w 0.28 ", ` w ${w} `));
    expect(last((await ao("save", file)).text)).toEqual(["No fault new since ao open is left in the file."]);
    expect(linesOf(file).join("\n")).not.toContain("inside the word");
  });

  it("shows its ⚑ in a deck opened with one, and is no fault new since then", async () => {
    const file = written(
      "Quay.pptx",
      smallDeck("Quay", [
        {
          layout: "Title Only",
          pieces: [titleOf("Lorries"), { ...boxOf("Narrow", 2, "Chimneysweepers"), box: { x: 914400, y: 1828800, w: 640080, h: 914400 } } as never],
        },
      ]),
    );
    await ao("open", file);
    expect(linesOf(file).filter((l) => l.includes("inside the word"))).toEqual([expect.stringContaining('⚑ "Chimneysweepers" breaks "Chimneysweepers"')]);
    edit(file, 1, /: Lorries$/u, (l) => `${l} at the quay`);
    expect(last((await ao("save", file)).text)).toEqual(["No fault new since ao open is left in the file."]);
  });

  it("is named so in a table's column that a later save leaves as it is", async () => {
    const file = quay();
    await ao("open", file);
    add(file, "table · x 1.00 y 4.00 w 5.00 h 1.20 · widths 0.60, 4.40 in\n  | Chrysanthemums | Bed |\n  | March | Wall |");
    await ao("save", file);
    edit(file, 1, /Weigh it at the gate$/u, (l) => l.replace("Weigh it", "Weigh them"));
    expect(last((await ao("save", file)).text)[1]).toMatch(/: ⚑ column 1 breaks "Chrysanthemums" inside the word/u);
  });

  it("is none where the words are of a script that breaks between any two characters", async () => {
    const file = quay();
    await ao("open", file);
    add(file, label("五金店今天开门到晚上八点", "0.80", "1.60"));
    add(file, label("เรือออกจากท่าตอนเช้าทุกวัน", "0.80", "1.60").replace("x 9.00", "x 11.00"));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("五金店");
    expect(saved.text).not.toContain("inside the word");
  });
});
