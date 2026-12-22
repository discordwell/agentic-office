// A table's rows and columns put in, taken out or moved by their lines keep their own words, fills and look, and what
// no save can do is refused with its reason.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bodyRows, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

describe("columns", () => {
  /** A new deck whose slide 2 holds a table of these rows, saved. */
  async function deckWithRows(rows: readonly string[]): Promise<string> {
    const file = written("Kelp rafts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title Only"',
        "title: Creels by slipway",
        "table · x 0.60 y 1.80 w 10.00 h 1.60",
        ...rows.map((r) => `  | ${r} |`),
        "",
      ].join("\n"),
    );
    await ao("save", file);
    return file;
  }

  const ROW = /^ {2}\| (.*) \|$/u;

  const ANCHOR = /^\{[a-z0-9]+\} /u;

  /** Slide 2's table rows, each cell's words without its anchor. */
  const rowsOf = (file: string): string[][] =>
    readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .flatMap((l) => {
        const m = ROW.exec(l);
        return m === null ? [] : [(m[1] ?? "").split(" | ").map((c) => c.replace(ANCHOR, ""))];
      });

  /** Slide 2's table rows rewritten by `f`, each given its cells as the file writes them, anchors and all. */
  function rowsRewritten(file: string, f: (cells: string[], row: number) => string[]): void {
    const path = slidePath(file, 2);
    let row = 0;
    const out = readFileSync(path, "utf8")
      .split("\n")
      .map((l) => {
        const m = ROW.exec(l);
        return m === null ? l : `  | ${f((m[1] ?? "").split(" | "), row++).join(" | ")} |`;
      });
    writeFileSync(path, out.join("\n"));
  }

  describe("a slide's table", () => {
    it("takes three new columns in one save, one between two of its own and two after them", async () => {
      const file = await deckWithRows(["Slipway | Creels", "Lowmere | 40", "Spratt | 25"]);
      const floats = ["Floats", "12", "9"];
      const oars = ["Oars", "6", "4"];
      const cleats = ["Cleats", "30", "18"];
      rowsRewritten(file, (cells, r) => [
        cells[0] ?? "",
        floats[r] ?? "",
        cells[1] ?? "",
        oars[r] ?? "",
        cleats[r] ?? "",
      ]);
      const saved = await ao("save", file);
      expect({
        head: saved.text.split("\n")[0],
        refused: saved.text.includes("Not written"),
        rows: rowsOf(file),
      }).toEqual({
        head: "Saved Kelp rafts.pptx: 3 changes written.",
        refused: false,
        rows: [
          ["Slipway", "Floats", "Creels", "Oars", "Cleats"],
          ["Lowmere", "12", "40", "6", "30"],
          ["Spratt", "9", "25", "4", "18"],
        ],
      });
    });
  });
});

describe("a column and rows in one save", () => {
  const QUAYS = ["quay | boats", "north | 11", "mill | 12", "lock | 13", "pier | 14"];

  const bare = (l: string): string => l.replace(/\{[a-z0-9]+\} /gu, "");

  const CASES: readonly (readonly [string, (rows: readonly string[]) => readonly (string | undefined)[], readonly string[]])[] = [
    ["a row gone and one new", ([h, n, , l, p]) => [h, n, "  | dock | 20 |", l, p], ["north | 11 | n", "dock | 20 | d", "lock | 13 | l", "pier | 14 | p"]],
    ["a row gone, one moved and none with its anchors", ([h, n, , l, p]) => [h, p, n, l].map((r) => bare(r ?? "")), ["pier | 14 | p", "north | 11 | n", "lock | 13 | l"]],
  ];

  it.each(CASES)("puts a new column's cells on their rows, with %s", async (_, to, want) => {
    const file = await stateDeck([QUAYS], { north: "1F5C99", mill: "C55A11" });
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => /^ {2}\| /u.test(l));
    const wide = to(lines.slice(at, at + 5)).map((r = "") => `${r} ${bare(r).trim().slice(2, 3)} |`);
    writeFileSync(slidePath(file, 2), [...lines.slice(0, at), ...wide, ...lines.slice(at + 5)].join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}/gu, ""))).toEqual(want);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("takes the first column off with a row of it, and moves another", async () => {
    const file = await stateDeck([["berth | quay | boats", "1 | north | 11", "2 | mill | 12", "3 | lock | 13"]], {});
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => /^ {2}\| /u.test(l));
    const [head = "", , mill = "", lock = ""] = lines.slice(at, at + 4).map((l) => l.replace(/^ {2}\| [^|]*\|/u, "  |"));
    writeFileSync(slidePath(file, 2), [...lines.slice(0, at), head, lock, mill, ...lines.slice(at + 4)].join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(bodyRows(file, 2)).toEqual(["lock | 13", "mill | 12"]);
  });
});

describe("a column inside a merge", () => {
  const TYPED = ["Oarlocks", "m1", "m2", "m3"];

  it("keeps each row's typed cell of a column refused inside a merge", async () => {
    const file = written("Ottermere.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Skiff tally",
        "content:",
        "  | Skiff | Tally | Prow |",
        "  | Ebbstone | Corrack | 9 |",
        "  | Fasker | Grisby | 2 |",
        "  | Fore | Aft | 1 |",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    await ao("close", file);
    // The header's first two cells merged across, as PowerPoint writes it: the first spans two, the second continues it.
    const merged = partsRewritten(
      readFileSync(file),
      (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
      (xml) => {
        const row = xml.indexOf("<a:tr");
        const [one = 0, two = 0] = [...xml.matchAll(/<a:tc(?=[ >])/gu)]
          .map((m) => m.index)
          .filter((i) => i > row);
        return `${xml.slice(0, one)}<a:tc gridSpan="2"${xml.slice(one + 5, two)}<a:tc hMerge="1"${xml.slice(two + 5)}`;
      },
    );
    writeFileSync(file, merged);
    await ao("open", file);
    const path = slidePath(file, 2);
    let k = 0;
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(/^( {2}\| \{[a-z0-9]+\} [^|]+\| )/gmu, (m) => `${m}${TYPED[k++] ?? ""} | `),
    );
    const s = await ao("save", file);
    const refused = s.text.split("\n").filter((l) => /not written/iu.test(l) && / line \d+:/u.test(l));
    const rows = readFileSync(path, "utf8").split("\n").filter((l) => /^ {2}\|/u.test(l));
    expect(rows.map((r) => TYPED.some((t) => r.includes(`| ${t} |`)))).toEqual([true, true, true, true]);
    expect(refused).toHaveLength(1);
    expect(refused[0]).not.toMatch(/[a-z]+_[a-z0-9_]+/u);
    expect(refused[0]).toMatch(/before or after/u);
    expect((await ao("save", file)).text).not.toMatch(/no longer have/u);
  });
});

describe("columns in another order", () => {
  /** Each `| … |` row line with its cells after the first in the reverse order, by `swap`. */
  const rows = (text: string, swap: (cells: string[]) => string[]): string =>
    text
      .split("\n")
      .map((l) => {
        if (!l.startsWith("  | ")) return l;
        const cells = l.trim().slice(2, -2).split(" | ");
        return `  | ${swap(cells).join(" | ")} |`;
      })
      .join("\n");

  it("names columns reordered by moving cells as not written, with the form that writes them", async () => {
    const file = written("Skiff tiers.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [
        '# slide · layout "Title and Content"',
        "title: Skiff tiers",
        "content:",
        "  table",
        "    | what | Skiff | Dory | Punt |",
        "    | seats | 1 | 4 | 12 |",
        "    | oars | 2 | 6 | 20 |",
        "",
      ].join("\n"),
    );
    await ao("save", file);
    const path = slidePath(file, 2);
    const before = readFileSync(file);
    const opened = readFileSync(path, "utf8");
    // Each row's anchored cells after the first, moved into the reverse order.
    writeFileSync(path, rows(opened, ([a = "", ...rest]) => [a, ...rest.reverse()]));
    const out = (await ao("save", file)).text;
    expect(out).not.toContain("Nothing to write");
    const named = out.split("\n").filter((l) => l.includes("stand in another order than its columns"));
    // The three rows are refused for one reason, so they are one entry.
    expect(named).toHaveLength(1);
    expect(named[0]).toMatch(/ lines \d+, \d+ and \d+: not written: /u);
    expect(named[0]).toContain("keep each cell's anchor in its place and write there the words");
    expect(readFileSync(file).equals(before)).toBe(true);
    // The form named: anchors in their places, the words of the reversed columns in them.
    const words = (cell: string): string => cell.replace(/^\{[a-z0-9]+\} /u, "");
    const anchor = (cell: string): string => /^\{[a-z0-9]+\} /u.exec(cell)?.[0] ?? "";
    writeFileSync(
      path,
      rows(opened, (cells) => {
        const turned = [cells[0] ?? "", ...cells.slice(1).reverse()];
        return cells.map((x, k) => `${anchor(x)}${words(turned[k] ?? "")}`);
      }),
    );
    const second = (await ao("save", file)).text;
    expect(second).toMatch(/^Saved /u);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\| \{[a-z0-9]+\} what \| \{[a-z0-9]+\} Punt \| \{[a-z0-9]+\} Dory \| \{[a-z0-9]+\} Skiff \|/u);
  });
});

describe("rows in another order", () => {
  const FILLS: Readonly<Record<string, string>> = { ready: "93C47D", waiting: "F6B26B", stuck: "E06666" };

  /** A deck whose slide 2 holds a table of three jobs, each one's mark cell filled in the colour of its word. */
  async function jobs(): Promise<string> {
    const file = written("Smew.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Smew slipway list",
        "content:",
        "  table",
        "  | task | mark |",
        "  | caulk seams | ready |",
        "  | tar keel | waiting |",
        "  | mend sail | stuck |",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const fills = [...text.matchAll(/\{([a-z0-9]+)\} (ready|waiting|stuck) \|$/gmu)].map(
      (m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`,
    );
    writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills.join(", ")}`));
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each body row of slide 2's table in the saved file: its words, and its last cell's fill. */
  function rows(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
      const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | ");
      const fill = [...m[0].matchAll(/srgbClr val="([0-9A-F]{6})"/gu)].at(-1)?.[1] ?? "none";
      return `${words} ${fill}`;
    });
  }

  it("moves a table's rows to the order of their lines, each with its own fill", async () => {
    const file = await jobs();
    expect(rows(file)).toEqual(["caulk seams | ready 93C47D", "tar keel | waiting F6B26B", "mend sail | stuck E06666"]);
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const body = lines.flatMap((l, i) => (/^ {2}\| \{[a-z0-9]+\} (?!task )/u.test(l) ? [i] : []));
    const order = body.map((i) => lines[i] ?? "").reverse();
    body.forEach((i, k) => {
      lines[i] = order[k] ?? "";
    });
    writeFileSync(path, lines.join("\n"));
    const s = await ao("save", file);
    expect(s.text).toMatch(/^- slides\/\S+ line \d+: row moved/mu);
    expect(rows(file)).toEqual(["mend sail | stuck E06666", "tar keel | waiting F6B26B", "caulk seams | ready 93C47D"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("refuses, naming why, rows put in a new order across cells merged down two rows", async () => {
    const file = await jobs();
    await ao("close", file);
    // The first two body rows' first cells merged down, as PowerPoint writes it: the first spans two rows, the next goes on.
    const merged = partsRewritten(
      readFileSync(file),
      (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
      (xml) => {
        const rows = [...xml.matchAll(/<a:tr\b/gu)].map((m) => m.index);
        const first = (from: number): number => xml.indexOf("<a:tc", from);
        const [one, two] = [first(rows[1] ?? 0), first(rows[2] ?? 0)];
        return `${xml.slice(0, one)}<a:tc rowSpan="2"${xml.slice(one + 5, two)}<a:tc vMerge="1"${xml.slice(two + 5)}`;
      },
    );
    writeFileSync(file, merged);
    await ao("open", file);
    const path = slidePath(file, 2);
    // The last row's line put between the two whose cells are merged.
    const lines = readFileSync(path, "utf8").split("\n");
    const last = lines.findIndex((l) => / mend sail \|/u.test(l));
    const first = lines.findIndex((l) => / caulk seams \|/u.test(l));
    const moved = [...lines.slice(0, last), ...lines.slice(last + 1)];
    moved.splice(first + 1, 0, lines[last] ?? "");
    writeFileSync(path, moved.join("\n"));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/^Nothing to write/u);
    expect(s.text).toMatch(/row moved .*Not written: .*moving a row or column through merged table cells/u);
    expect(rows(file)).toEqual(["caulk seams | ready 93C47D", "tar keel | waiting F6B26B", "mend sail | stuck E06666"]);
  });
});

describe("a row at the left edge", () => {
  it("takes a row written at the left edge under a table as its row, and the alt text set beside it", async () => {
    const file = written("Plover.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [
        '# slide · layout "Title and Content"',
        "title: Three kilns compared",
        "content:",
        "  table",
        "  | Kiln | Firings | Cost |",
        "  | Plover | 14 | 310 |",
        "  | Tansy | 9 | 220 |",
        "",
      ].join("\n"),
    );
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8")
      .replace(/^ {2}alt: $/mu, "  alt: Firings and cost of each kiln")
      .replace(/^( {2}\| \{[a-z0-9]+\} Tansy .*)$/mu, "$1\n| Wrenna | 6 | 150 |");
    writeFileSync(path, text);
    const save = await ao("save", file);
    const now = await reread(file, 2);
    expect({
      exit: save.exit,
      row: /^ {2}\| \{[a-z0-9]+\} Wrenna \| \{[a-z0-9]+\} 6 \| \{[a-z0-9]+\} 150 \|$/mu.test(now),
      alt: now.match(/^ {2}alt: .*$/gmu),
    }).toEqual({ exit: 0, row: true, alt: ["  alt: Firings and cost of each kiln"] });
  });
});
