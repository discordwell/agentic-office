// A line a save does not write stays in the folder where it was typed, and the next save writes it once it is mended.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, tallTableOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("with the lines under it", () => {
  /** A deck whose slide 2, on the layout of a title and a content, holds `lines` under its title. */
  async function slide(lines: readonly string[]): Promise<string> {
    const file = written("Wigeon.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: Eider count", ...lines, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with `more` written before the line `before` matches, or its notes' line; `drop` lines left out. */
  function edited(file: string, more: readonly string[], before = /^notes\b/u, drop = /^$^/u): string[] {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8")
      .split("\n")
      .filter((l) => !drop.test(l));
    const at = lines.findIndex((l) => before.test(l));
    writeFileSync(path, [...lines.slice(0, at), ...more, ...lines.slice(at)].join("\n"));
    return [...more];
  }

  /** Whether slide 2's file holds `lines` in their order, one after another. */
  function holds(file: string, lines: readonly string[]): boolean {
    return readFileSync(slidePath(file, 2), "utf8").includes(lines.join("\n"));
  }

  it.each([
    ["pieces · row", ["  - stat: 41", "    heading: Shag ledges", "  - stat: 12", "    heading: Brent geese"], /^\{[a-z0-9]+\} group "Pieces" · (x [^·\n]*)/mu],
    ["table", ["  | Ledge | Shags |", "  | Low | 41 |"], /^\{[a-z0-9]+\} (?:content · )?table 2 × 2 · (x [^·\n]*)/mu],
  ])("writes `content: %s` over the slide's content, where a new slide has it", async (form, under, built) => {
    const block = [`content: ${form}`, ...under];
    const file = await slide(["content:", "  Plover nests"]);
    const [head = ""] = readFileSync(slidePath(file, 2), "utf8").split("\n");
    writeFileSync(join(`${file}.ao`, "slides/09.md"), [`# slide · ${/layout "[^"]+"/u.exec(head)?.[0] ?? ""}`, "title: Eider count", ...block, ""].join("\n"));
    edited(file, block, /^\{[a-z0-9]+\} slide number · /u, /^\{[a-z0-9]+\} content · |^ {2}\{[a-z0-9]+\} • Plover nests$/u);
    const s = await ao("save", file);
    const [now, fresh] = [2, 3].map((n) => readFileSync(slidePath(file, n), "utf8"));
    expect(s.text).not.toContain("ot written");
    expect(s.exit).toBe(0);
    expect(now).not.toMatch(/Plover nests|\} content · x/u);
    expect(built.exec(now ?? "")?.[1]).toBeDefined();
    expect(built.exec(now ?? "")?.[1]).toBe(built.exec(fresh ?? "")?.[1]);
  });

  it("keeps the words under a placeholder's line a slide that holds that placeholder refuses", async () => {
    const file = await slide(["content:", "  Plover nests"]);
    const more = edited(file, ["content:", "  Shag ledges", "  Brent geese"]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/not written: this slide holds its content already/u);
    expect(holds(file, more)).toBe(true);
    expect(s.exit).toBe(1);
  });
});

describe("moved to another box", () => {
  /** The paragraph lines under the piece whose line names `place`, without their anchors, its ⚑ lines left out. */
  function under(text: string, place: string): string[] {
    const lines = text.split("\n");
    const at = lines.findIndex((l) => new RegExp(`^\\{[a-z0-9]+\\} ${place} · `, "u").test(l));
    const end = lines.findIndex((l, i) => i > at && !l.startsWith("  "));
    return lines
      .slice(at + 1, end)
      .map((l) => l.trim().replace(/^\{[a-z0-9]+\} /u, ""))
      .filter((l) => !l.startsWith("⚑"));
  }

  it("keeps a refused moved line under the box it was moved to, and writes the move once its words are fixed", async () => {
    const file = written("Treadles.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const two = /^- "([^"]+)": title, left, right · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${two}"`, "title: treadle rota", "left:", "  warp threads", "  weft threads", "right:", "  heddle checks", ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const weft = lines.findIndex((l) => l.endsWith(" weft threads"));
    const moving = (lines[weft] ?? "").replace("weft threads", "weft <kbd>threads</kbd>");
    const rest = lines.filter((_, i) => i !== weft);
    const heddle = rest.findIndex((l) => l.endsWith(" heddle checks"));
    writeFileSync(path, [...rest.slice(0, heddle + 1), moving, ...rest.slice(heddle + 1)].join("\n"));
    const saved = await ao("save", file);
    const said = saved.text.split("\n").filter((l) => l.includes("Not written") || l.includes("not written"));
    expect({
      exit: saved.exit,
      move: said.some((l) =>
        / moved after \{[a-z0-9]+\}\. Not written: its words on this line are not written, so it does not move either: fix them, then save again$/u.test(l),
      ),
      engine: said.filter((l) => /block now|U\+|closest/u.test(l)),
      right: under(readFileSync(path, "utf8"), "right"),
    }).toEqual({ exit: 1, move: true, engine: [], right: ["• heddle checks", "• weft <kbd>threads</kbd>"] });
    writeFileSync(path, readFileSync(path, "utf8").replace("weft <kbd>threads</kbd>", "weft threads"));
    const again = await ao("save", file);
    const text = readFileSync(path, "utf8");
    expect({
      exit: again.exit,
      left: under(text, "left"),
      right: under(text, "right"),
    }).toEqual({ exit: 0, left: ["• warp threads"], right: ["• heddle checks", "• weft threads"] });
  });
});

describe("a new slide's file", () => {
  const slideFiles = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();

  /** deck.md's slide list: each slide's file and title, in the deck's order. */
  const listed = (file: string): [string, string][] =>
    [
      ...readFileSync(join(`${file}.ao`, "deck.md"), "utf8").matchAll(
        /^slides\/(\S+) · [^·]+ · (.+?)(?: · \d+ ⚑)?$/gmu,
      ),
    ].map((m) => [m[1] ?? "", m[2] ?? ""]);

  it("keeps a refused new slide's file after the slide it followed when the files are numbered again", async () => {
    const file = written("Rungs and treads.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    ["Footings", "Treads", "Braces", "Hinges"].forEach((t, i) =>
      writeFileSync(
        join(`${file}.ao`, `slides/01${"abcd"[i]}.md`),
        `# slide · layout "${layout}"\ntitle: ${t}\ncontent:\n  Each of the ${t.toLowerCase()} is checked\n`,
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    // A new slide meant to follow the treads, its head naming a layout the deck does not have; and the footings deleted.
    const treads = slidePath(file, 3).split("/").at(-1) ?? "";
    const mine = `${treads.slice(0, 2)}b-rungs.md`;
    writeFileSync(
      join(`${file}.ao`, "slides", mine),
      `# slide 3 · layout "Rungs and rails"\ntitle: Rungs\ncontent:\n  Rungs are set a foot apart\n`,
    );
    rmSync(slidePath(file, 2));
    const refused = await ao("save", file);
    expect(refused.text).toMatch(/line 1: not written: no layout is named "Rungs and rails"/u);
    const names = slideFiles(file);
    const at = names.findIndex((n) =>
      readFileSync(join(`${file}.ao`, "slides", n), "utf8").includes("Rungs are set"),
    );
    const before = listed(file).find(([n]) => n === names[at - 1])?.[1];
    expect({ before, named: refused.text.includes(`slides/${names[at]} line 1`) }).toEqual({
      before: "Treads",
      named: true,
    });
    const path = join(`${file}.ao`, "slides", names[at] ?? "");
    writeFileSync(path, readFileSync(path, "utf8").replace('"Rungs and rails"', `"${layout}"`));
    const added = await ao("save", file);
    expect(listed(file).map(([, t]) => t).slice(1)).toEqual(["Treads", "Rungs", "Braces", "Hinges"]);
    expect(added.text).toMatch(/slide added from layout "[^"]+": "Rungs", after \{[a-z0-9]{6}\} "Treads"/u);
  });
});

describe("beside a change of the same piece", () => {
  const BOX = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u;

  const lineOf = (file: string, n: number, find: RegExp): string =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .find((l) => find.test(l)) ?? "";

  const boxOf = (line: string): string[] => BOX.exec(line)?.slice(1, 5) ?? [];

  /** The layout whose places are left and right, by the name the folder's theme lists it under. */
  const halves = (file: string): string =>
    /^- "([^"]+)": title, left, right/mu.exec(readFileSync(`${file}.ao/theme.md`, "utf8"))?.[1] ?? "";

  it("keeps a table's line at the height the save refit its frame to, beside the item it refused", async () => {
    // The frame is 1.00 in taller than its rows, which the table's line names.
    const file = written("Plum crates.pptx", tallTableOn(generatedDeck("briefing.6"), 4));
    await ao("open", file);
    const table = / content · table \d+ × \d+ · /u;
    const rows = /· rows ([\d.]+) in high/u.exec(lineOf(file, 4, table))?.[1] ?? "";
    const widths = " · widths 3.00, 3.00, 2.75, 2.75 in · cell fills {zzzzzz} 595959";
    edit(file, 4, table, (l) => l.replace(/ · widths [\d., ]+ in/u, widths));
    const first = await ao("save", file);
    const kept = lineOf(file, 4, table);
    edit(file, 4, table, (l) => l.replace(" · cell fills {zzzzzz} 595959", ""));
    const second = await ao("save", file);
    const closed = await ao("close", file);
    expect({
      first: first.text.split("\n")[0],
      h: boxOf(kept)[3],
      widths: kept.includes(widths),
      rowsFact: kept.includes("in high"),
      second: { exit: second.exit, head: second.text.split("\n")[0] },
      closed: closed.exit,
    }).toEqual({
      first: "Saved Plum crates.pptx: 1 change written, 1 not.",
      h: rows,
      widths: true,
      rowsFact: false,
      second: { exit: 0, head: expect.stringMatching(/^Nothing to save\b/u) },
      closed: 0,
    });
  });

  it("keeps a text piece's line at the place a layout change moved it to, beside the colour it refused", async () => {
    const file = written("Plum rounds.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const content = /^\{[a-z0-9]+\} content · x /u;
    edit(file, 5, /^# \{/u, (l) => l.replace('layout "Title and Content"', `layout "${halves(file)}"`));
    edit(file, 5, content, (l) => l.replace(/ · words \S+/u, " · words 12345Z"));
    const first = await ao("save", file);
    const left = lineOf(file, 5, / · words 12345Z/u);
    const place = boxOf(lineOf(file, 5, /^\{[a-z0-9]+\} right · x /u));
    edit(file, 5, / · words 12345Z/u, (l) => l.replace("words 12345Z", "words 000000"));
    const second = await ao("save", file);
    expect({
      first: first.text.split("\n")[0],
      label: / left · x /u.test(left),
      // The left place is as wide as the right one, and as high, in that layout.
      size: boxOf(left).slice(2),
      second: { exit: second.exit, head: second.text.split("\n")[0] },
    }).toEqual({
      first: "Saved Plum rounds.pptx: 1 change written, 1 not.",
      label: true,
      size: place.slice(2),
      second: { exit: 0, head: expect.stringMatching(/^Nothing to save\b/u) },
    });
  });
});
