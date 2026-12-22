// Lines read under a piece that takes no such line are not written, and stay as the agent wrote them: a table's rows
// under a piece that is no table (its table line deleted), and a new piece's own line indented under another piece,
// whose words it would be. The receipt names each; a table whose rows are left under another piece stays, and so does
// a piece whose own line alone is deleted, with its paragraphs left under the title's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2, on the layout of a title and a content, holds `lines` under its title. */
async function slide(lines: readonly string[]): Promise<string> {
  const file = written("Pintail.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Sanderling runs", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with `edit` applied to its lines. */
function edited(file: string, edit: (lines: string[]) => string[]): void {
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
}

const at = (ls: readonly string[], re: RegExp): number => ls.findIndex((l) => re.test(l));
const NUMBER = /^\{[a-z0-9]+\} slide number · /u;

it("names rows left under the slide number's line and keeps them there", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const rows = ["  | Shingle | Tally |", "  | Spit | 40 |"];
  edited(file, (ls) => [...ls.slice(0, at(ls, NUMBER) + 1), ...rows, ...ls.slice(at(ls, NUMBER) + 1)]);
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: not written: .*is no table/mu);
  const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect(now.slice(at(now, NUMBER) + 1, at(now, NUMBER) + 3)).toEqual(rows);
  expect(s.exit).toBe(1);
});

it("does not write a new piece's line indented under another piece as its words", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const box = "  text box · x 0.90 y 5.80 w 11.00 h 0.60: Sanderling at the tideline";
  edited(file, (ls) => {
    const k = at(ls, / Plover nests$/u);
    return [...ls.slice(0, k + 1), box, ...ls.slice(k + 1)];
  });
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: not written: .*a new piece's line/mu);
  expect(s.text).not.toMatch(/a line added/u);
  const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect(now[at(now, / Plover nests$/u) + 1]).toBe(box);
  expect(s.exit).toBe(1);
});

it("keeps a table whose line is deleted while its rows are left under another piece", async () => {
  const file = await slide([
    "content:",
    "  Plover nests",
    "table · x 0.90 y 4.00 w 6.00 h 1.00",
    "  | Shingle | Tally |",
    "  | Spit | 40 |",
  ]);
  edited(file, (ls) => ls.filter((l) => !/^\{[a-z0-9]+\} table /u.test(l)));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/ table [^\n]* deleted$/mu);
  expect(s.text).toMatch(/is no table/u);
  expect(await reread(file, 2)).toMatch(/^\{[a-z0-9]+\} table [^\n]*\n {2}\| \{[a-z0-9]+\} Shingle \|/mu);
  expect(s.exit).toBe(1);
});

it("keeps the words of a piece whose own line alone is deleted in it, and not in the title", async () => {
  const file = await slide(["content:", "  Plover nests", "  Curlew calls"]);
  const was = await reread(file, 2);
  edited(file, (ls) => ls.filter((l) => !/^\{[a-z0-9]+\} content /u.test(l)).map((l) => l.replace("Curlew calls", "Curlew calls at dusk")));
  const s = await ao("save", file);
  expect(await reread(file, 2)).toBe(was.replace("Curlew calls", "Curlew calls at dusk"));
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: the line of \{[a-z0-9]+\} content was taken out/mu);
  expect(s.exit).toBe(0);
});

it("does not write a new piece's line under a new slide's title line as the title's words", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Pintail roost",
      "  text box · x 0.90 y 5.80 w 11.00 h 0.60: Sanderling at the tideline",
      "",
    ].join("\n"),
  );
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/02a\.md line 3: not written: .*a new piece's line/mu);
  expect(await reread(file, 3)).not.toMatch(/text box · x 0\.90/u);
  expect(s.exit).toBe(1);
});

it("names words among a table's rows, which are in no cell", async () => {
  const file = await slide(["table · x 0.90 y 4.00 w 6.00 h 1.00", "  | Shingle | Tally |", "  | Spit | 40 |"]);
  edited(file, (ls) => {
    const k = at(ls, /^ {2}\| \{[a-z0-9]+\} Spit /u);
    return [...ls.slice(0, k + 1), "  Wader roost", ...ls.slice(k + 1)];
  });
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: not written: words among the rows of .* are in no cell/mu);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^ {2}Wader roost$/mu);
  expect(s.exit).toBe(1);
});

it("names rows under a line no form reads once, with that line, and keeps them", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const more = ["content: grid 2 × 2 · x 1.00 y 4.00 w 6.00 h 1.00", "  | Shingle | Tally |", "  | Spit | 40 |"];
  edited(file, (ls) => [...ls.slice(0, at(ls, /^notes\b/u)), ...more, ...ls.slice(at(ls, /^notes\b/u))]);
  const s = await ao("save", file);
  expect(s.text.split("\n").filter((l) => l.includes("not written: "))).toEqual([
    expect.stringMatching(/ line \d+: not written: "content: grid 2 × 2" is no form a slide takes here/u),
  ]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(more.join("\n"));
  expect(s.exit).toBe(1);
});
