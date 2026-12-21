// New pieces blocks on a slide that exists, written in a form the save cannot draw as asked, are lines not written
// with what to write instead: items at the left edge under a block's line, and a block marked `beside` with no new
// block above it. What the receipt asks for then draws as asked. Expected values are the forms the guide gives.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck with one slide after its cover, saved; that slide's file is slide 2's. */
async function deckWith(slide: string): Promise<string> {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
  await ao("save", file);
  return file;
}

/** Slide 2's file with `lines` before its notes line; the first added line's number. */
function added(file: string, lines: string): number {
  const path = slidePath(file, 2);
  const now = readFileSync(path, "utf8").split("\n");
  const at = now.findIndex((l) => l.startsWith("notes {"));
  const k = at < 0 ? now.length : at;
  writeFileSync(path, [...now.slice(0, k), lines.trimEnd(), ...now.slice(k)].join("\n"));
  return k + 1;
}

const groups = (file: string): string[] =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => / group "Pieces"/u.test(l));

const boxOf = (line: string): readonly number[] =>
  (/ · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(line)?.slice(1) ?? []).map(Number);

const DARK =
  "- stat: 6.8%\n  text: of checks missed or late\n  chip: Target: under 1%\n  tone: dark";
const ROWS =
  "- icon: triangle-alert\n  heading: A customer noticed\n  text: A major finding.\n- icon: clock\n  heading: Time on paperwork\n  text: About 50 minutes a shift.";
const indented = (items: string): string =>
  items
    .split("\n")
    .map((l) => `  ${l}`)
    .join("\n");

describe("a pieces block on a slide that exists", () => {
  it("with its items at the left edge right under it draws them, and says it read them so", async () => {
    const file = await deckWith('# slide · layout "Title and Content"\ntitle: A figure\n');
    const line = added(file, `pieces · column\n${DARK}\n`);
    const name = basename(slidePath(file, 2));
    const { text } = await ao("save", file);
    expect({
      said: text.includes(
        `- slides/${name} line ${line}: the \`- \` items typed at the left edge under this pieces block are read as its items`,
      ),
      refused: /not written/u.test(text),
      drawn: groups(file).length,
    }).toEqual({ said: true, refused: false, drawn: 1 });
  });

  it("marked `beside` with no new block above it is a line not written; the form it asks for draws beside", async () => {
    const file = await deckWith(
      `# slide · layout "Title and Content"\ntitle: A figure and its causes\ncontent: pieces · column\n${DARK}\n`,
    );
    const line = added(file, `pieces · column · beside\n${indented(ROWS)}\n`);
    const first = await ao("save", file);
    const name = basename(slidePath(file, 2));
    const refused = {
      named: new RegExp(`^- slides/${name} line ${line}: not written: \`· beside\``, "mu").test(
        first.text,
      ),
      groups: groups(file).length,
    };
    // As the receipt asks: the group's lines deleted, and written again as a block right above the beside one, which
    // the save left as written.
    const path = slidePath(file, 2);
    const ls = readFileSync(path, "utf8").split("\n");
    const g = ls.findIndex((l) => / group "Pieces"/u.test(l));
    const end = ls.findIndex((l, i) => i > g && !l.startsWith(" "));
    const rest = [...ls.slice(0, g), ...ls.slice(end)];
    const b = rest.findIndex((l) => l.startsWith("pieces · column · beside"));
    const block = `pieces · column\n${indented(DARK)}`.split("\n");
    writeFileSync(path, [...rest.slice(0, b), ...block, ...rest.slice(b)].join("\n"));
    const second = await ao("save", file);
    const cards = readFileSync(path, "utf8")
      .split("\n")
      .filter((l) => / rounded rectangle · .* · (?:fits|overflows)/u.test(l) && / · text /u.test(l))
      .map(boxOf);
    const [panel, ...rows] = cards;
    expect({
      refused,
      saved: second.exit,
      groups: groups(file).length,
      rows: rows.length,
      right:
        panel !== undefined && rows.every((r) => (r[0] ?? 0) >= (panel[0] ?? 0) + (panel[2] ?? 0)),
    }).toEqual({
      refused: { named: true, groups: 1 },
      saved: 0,
      groups: 1,
      rows: 2,
      right: true,
    });
  });
});
