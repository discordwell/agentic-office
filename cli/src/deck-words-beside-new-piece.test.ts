// Words typed into a slide's empty content placeholder and a new piece given a box over part of it, in one save: both
// are written, the words in the placeholder and the piece in its own box, whichever of their lines comes first, as a
// placeholder the save writes words into is not empty. A placeholder the save leaves empty still goes under a new
// piece's box, and a text box written beside that piece is written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

/** A new deck whose second slide has the layout of a title and content, its title written and its content empty. */
async function titledSlide(): Promise<string> {
  const file = written("Medlars.pptx", new Uint8Array());
  rmSync(file);
  writeFileSync(join(dirname(file), "sloes.png"), framedSquarePng(40, 10, 29));
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${layout}"\ntitle: Damsons by terrace\n`,
  );
  const s = await ao("save", file);
  if (s.exit !== 0) throw new Error(s.text);
  return file;
}

/** A new piece of each kind, by the words its line starts with, boxed at x 6.90 y 2.00 over the placeholder's right. */
const PIECES = {
  table: "table · x 6.90 y 2.00 w 5.80 h 2.00\n  | Sloes | Cobnuts |\n  | 14 | 9 |",
  chart:
    'chart column · x 6.90 y 2.00 w 5.80 h 4.00\n  title: Bushels\n  categories: Sloes · Cobnuts\n  series "Bushels": 14 · 9',
  picture: "picture · x 6.90 y 2.00 w 3.00 h 3.00: sloes.png\n  alt: Sloes on the bough",
  "text box": "text box · x 6.90 y 2.00 w 5.80 h 1.00: Sloes gave 14 bushels.",
};

const EMPTY = /^(\{[a-z0-9]+\} content · [^\n]*: )\n {2}⚑ empty placeholder: [^\n]*\n/mu;

/**
 * Slide 2's file with `bullet` typed into its empty content placeholder, when given, and `lines` written above the
 * placeholder's line or below the slide's pieces, before its notes.
 */
function typed(file: string, bullet: string | null, lines: string, where: "above" | "below"): void {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const words = bullet === null ? text : text.replace(EMPTY, `$1\n  • ${bullet}\n`);
  writeFileSync(
    path,
    where === "above"
      ? words.replace(/^\{[a-z0-9]+\} content · /mu, (m) => `${lines}\n${m}`)
      : words.replace(/^notes \{/mu, (m) => `${lines}\n${m}`),
  );
}

/** The save's lines that say a line was not written. */
const notWritten = (text: string): string[] =>
  text.split("\n").filter((l) => /not written/iu.test(l) && !/^Not written, to fix/u.test(l));

describe("words typed into an empty content placeholder beside a new piece boxed over it", () => {
  for (const kind of Object.keys(PIECES) as (keyof typeof PIECES)[])
    for (const where of ["below", "above"] as const)
      it(`writes both, the ${kind}'s lines ${where} the placeholder's`, async () => {
        const file = await titledSlide();
        typed(file, "Sleet fell twice", PIECES[kind], where);
        const s = await ao("save", file);
        expect({ exit: s.exit, refused: notWritten(s.text) }).toEqual({ exit: 0, refused: [] });
        const back = await reread(file, 2);
        expect(back).toMatch(/^\{[a-z0-9]+\} content · [^\n]*\n {2}\{[a-z0-9]+\} • Sleet fell twice$/mu);
        expect(back).toMatch(new RegExp(`^\\{[a-z0-9]+\\} ${kind}\\b[^\\n]* · x 6\\.90 y 2\\.00 `, "mu"));
      });
});

describe("an empty content placeholder the save writes no words into", () => {
  for (const where of ["below", "above"] as const)
    it(`goes under a new table's box, a text box's line ${where} the table's written beside it`, async () => {
      const file = await titledSlide();
      const lines = [PIECES.table, PIECES["text box"].replace("x 6.90 y 2.00", "x 0.60 y 2.00")];
      typed(file, null, (where === "below" ? lines : lines.reverse()).join("\n"), "below");
      const s = await ao("save", file);
      expect({ exit: s.exit, refused: notWritten(s.text) }).toEqual({ exit: 0, refused: [] });
      const back = await reread(file, 2);
      expect({
        placeholder: / content · /u.test(back),
        table: /^\{[a-z0-9]+\} table 2 × 2 · x 6\.90 y 2\.00 w 5\.80 /mu.test(back),
        textBox: /^\{[a-z0-9]+\} text box · x 0\.60 y 2\.00 [^\n]*: Sloes gave 14 bushels\.$/mu.test(back),
      }).toEqual({ placeholder: false, table: true, textBox: true });
    });
});
