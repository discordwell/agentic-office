// A row put in another table arrives whole with its own look, and one that table cannot take stays where it was.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("cut and put there", () => {
  /** The name of the layout whose placeholders are `places`, by theme.md. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
  }

  /** A deck whose slides 2 and 3 each hold a table, of `rows2` and `rows3`. */
  async function twoTables(rows2: readonly string[], rows3: readonly string[]): Promise<string> {
    const file = written("Skiffs.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const layout = layoutWith(file, "title, content");
    for (const [name, title, rows] of [
      ["01a.md", "Skiff chores one", rows2],
      ["01b.md", "Skiff chores two", rows3],
    ] as const)
      writeFileSync(
        join(`${file}.ao`, "slides", name),
        [`# slide · layout "${layout}"`, `title: ${title}`, "content:", "  table"]
          .concat(rows.map((r) => `  ${r}`), "")
          .join("\n"),
      );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's row line holding `words` cut from its file and put after the last row line of slide 3's. */
  function rowMoved(file: string, words: string): void {
    const [from, to] = [slidePath(file, 2), slidePath(file, 3)];
    const a = readFileSync(from, "utf8").split("\n");
    const row = a.find((l) => l.includes(`} ${words} |`)) ?? "";
    writeFileSync(from, a.filter((l) => l !== row).join("\n"));
    const b = readFileSync(to, "utf8").split("\n");
    const last = b.findLastIndex((l) => /^ {2}\| \{/u.test(l));
    writeFileSync(to, [...b.slice(0, last + 1), row, ...b.slice(last + 1)].join("\n"));
  }

  /** Each row of a slide's file, its cells' words without their anchors. */
  const rowsOf = (text: string): string[] =>
    text
      .split("\n")
      .filter((l) => /^ {2}\| /u.test(l))
      .map((l) => l.replace(/\{[a-z0-9]+\} /gu, "").trim());

  describe("a table row's line moved to another slide's table", () => {
    it("moves the row into the table it joins, where its line went", async () => {
      const file = await twoTables(
        ["| Chore | Dues |", "| Tar the skiff | Brun |", "| Coil the warp | Mirel |"],
        ["| Chore | Dues |", "| Scrape the skiff | Quarn |", "| Bilge the hold | Ostrel |"],
      );
      rowMoved(file, "Coil the warp");
      const s = await ao("save", file);
      expect(s.text).not.toMatch(/Not written/u);
      expect(rowsOf(await reread(file, 2))).toEqual(["| Chore | Dues |", "| Tar the skiff | Brun |"]);
      expect(rowsOf(await reread(file, 3))).toEqual([
        "| Chore | Dues |",
        "| Scrape the skiff | Quarn |",
        "| Bilge the hold | Ostrel |",
        "| Coil the warp | Mirel |",
      ]);
      expect(s.exit).toBe(0);
    });
  });
});

describe("its look", () => {
  const FILLS: Readonly<Record<string, string>> = { go: "93C47D", hold: "F6B26B", stop: "E06666" };

  /** A deck whose slides 2 and 3 each hold a table of jobs, each state cell filled by its word. */
  async function twoTables(): Promise<string> {
    const file = written("Wherry.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    for (const [name, title, rows] of [
      ["01a.md", "wherry jobs, first", ["k-1 | tar the hull | go", "k-2 | splice the hawser | hold", "k-3 | oil the thole | go"]],
      ["01b.md", "wherry jobs, second", ["m-1 | mend the gunwale | stop", "m-2 | coil the sheet | go", "m-3 | bail the dory | hold"]],
    ] as const)
      writeFileSync(
        join(`${file}.ao`, "slides", name),
        [`# slide · layout "${layout}"`, `title: ${title}`, "content:", "  table", "  | ref | job | state |"]
          .concat(rows.map((r) => `  | ${r} |`), "")
          .join("\n"),
      );
    expect((await ao("save", file)).exit).toBe(0);
    for (const n of [2, 3]) {
      const path = slidePath(file, n);
      const text = readFileSync(path, "utf8");
      const marks = [...text.matchAll(/\{([a-z0-9]+)\} (go|hold|stop) \|$/gmu)];
      const set = marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`);
      // A stop's words are pale yellow on its red.
      const ink = marks.flatMap((m) => (m[2] === "stop" ? [`{${m[1] ?? ""}} FFEE99`] : []));
      const facts = ` · cell fills ${set.join(", ")}${ink.length > 0 ? ` · cell text ${ink.join(", ")}` : ""}`;
      writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1${facts}`));
    }
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each body row of slide n's table in the saved file: its words, its last cell's own fill and its words' colour. */
  function rows(file: string, n: number): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
      const cells = [...m[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)].map((c) => c[0]);
      const words = cells.map((c) => [...c.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""));
      const own = /<a:tcPr\b.*?<\/a:tcPr>|<a:tcPr\b[^>]*\/>/su.exec(cells.at(-1) ?? "")?.[0] ?? "";
      const run = /<a:rPr\b.*?<\/a:rPr>/su.exec(cells.at(-1) ?? "")?.[0] ?? "";
      const ink = /srgbClr val="([0-9A-F]{6})"/u.exec(run)?.[1];
      const fill = /srgbClr val="([0-9A-F]{6})"/u.exec(own)?.[1] ?? "none";
      return `${words.join(" | ")} ${fill}${ink === undefined ? "" : ` words ${ink}`}`;
    });
  }

  /** The row line of slide 3 whose first cell is `ref` cut from its file and put after slide 2's row of `after`. */
  function rowMoved(file: string, ref: string, after: string): string {
    const [from, to] = [slidePath(file, 3), slidePath(file, 2)];
    const a = readFileSync(from, "utf8").split("\n");
    const row = a.find((l) => l.includes(`} ${ref} |`)) ?? "";
    writeFileSync(from, a.filter((l) => l !== row).join("\n"));
    const b = readFileSync(to, "utf8").split("\n");
    const at = b.findIndex((l) => l.includes(`} ${after} |`));
    writeFileSync(to, [...b.slice(0, at + 1), row, ...b.slice(at + 1)].join("\n"));
    return row;
  }

  describe("a table row moved to another slide's table", () => {
    it("keeps its own fill while the row whose word it holds takes another, and a new row's receipt names the fill the file holds", async () => {
      const file = await twoTables();
      // k-1 goes from go to stop, red, in the save that moves m-2 in and adds a new go row.
      const path = slidePath(file, 2);
      const k1 = /\{([a-z0-9]+)\} go \|$/mu.exec(readFileSync(path, "utf8"))?.[1] ?? "";
      writeFileSync(
        path,
        readFileSync(path, "utf8")
          .replace(`{${k1}} go |`, `{${k1}} stop |`)
          .replace(`{${k1}} 93C47D`, `{${k1}} E06666`),
      );
      rowMoved(file, "m-2", "k-3");
      const lines = readFileSync(path, "utf8").split("\n");
      lines.splice(lines.findIndex((l) => l.includes("} k-2 |")) + 1, 0, "  | k-4 | pump the well | go |");
      writeFileSync(path, lines.join("\n"));
      const s = await ao("save", file);
      expect(s.text).not.toMatch(/Not written/u);
      expect(s.text).toMatch(/row added: "k-4 \| pump the well \| go", "go" filled 93C47D, as in the row of "k-3"$/mu);
      expect(rows(file, 2)).toEqual([
        "k-1 | tar the hull | stop E06666",
        "k-2 | splice the hawser | hold F6B26B",
        "k-4 | pump the well | go 93C47D",
        "k-3 | oil the thole | go 93C47D",
        "m-2 | coil the sheet | go 93C47D",
      ]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("sets no colour on a moved cell whose row the table it is put in does not take", async () => {
      const file = await twoTables();
      const row = rowMoved(file, "m-1", "k-3");
      const cell = /\{([a-z0-9]+)\} stop \|$/u.exec(row)?.[1] ?? "";
      // The row given a fourth cell, which no row of slide 2's table has.
      const to = slidePath(file, 2);
      const text = readFileSync(to, "utf8").replace(row, `${row} spare |`);
      writeFileSync(to, text.replace(" · cell fills ", ` · cell fills {${cell}} 9900FF, `));
      const s = await ao("save", file);
      expect(s.text).toMatch(/which moves \{[a-z0-9]+\} here, is not written, so its colour is not set either/u);
      expect(s.text).not.toMatch(/filled with 9900FF$/mu);
      expect(rows(file, 3)[0]).toBe("m-1 | mend the gunwale | stop E06666 words FFEE99");
      expect(rows(file, 2)).toHaveLength(3);
    });
  });
});

describe("cells with another table's anchors", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: Kites by maker",
    "content:",
    "  | Maker | Kind | Kites |",
    "  | Bryn Talwar | Box | 140 |",
    "  | Maren Fenn | Delta | 95 |",
    "  | Kasim Rove | Sled | 72 |",
    "  | Neve Allard | Box | 51 |",
    "  | Tobin Vask | Delta | 33 |",
    "  | Total |  | 391 |",
    "",
  ].join("\n");

  async function kites(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  /** Slide 2's file with `edit` applied to its lines. */
  function rewrite(file: string, edit: (lines: string[]) => string[]): void {
    const path = slidePath(file, 2);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  }

  /** The words of slide 2's table, row by row, as the file holds them. */
  function rowsOf(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/gu)].map((m) =>
      [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(" | "),
    );
  }

  /** The receipt's lines under its "Not written" head. */
  const notWritten = (text: string): string[] => {
    const lines = text.split("\n");
    const at = lines.findIndex((l) => l.startsWith("Not written"));
    if (at < 0) return [];
    const end = lines.findIndex((l, k) => k > at && !l.startsWith("- "));
    return lines.slice(at + 1, end < 0 ? undefined : end);
  };

  it("names row deletions written and cells with another table's anchor not written, in one save", async () => {
    const file = await kites("Kites.pptx");
    rewrite(file, (lines) =>
      lines
        .filter((l) => !/ (Bryn Talwar|Maren Fenn|Total) \|/u.test(l))
        .map((l) => l.replace(/(\{[a-z0-9]+\}) Kind \|/u, "$1 Cost |"))
        .map((l, k) =>
          l.replace(/\| \{[a-z0-9]+\} (Sled|Box|Delta) \|/u, `| {qx0${k}} £${k + 8} |`),
        ),
    );
    const saved = await ao("save", file);
    const not = notWritten(saved.text);
    const folder = readFileSync(slidePath(file, 2), "utf8").split("\n");
    expect({
      head: saved.text.split("\n")[0],
      rowsWritten: ["Bryn Talwar", "Maren Fenn", "Total"].map(
        (m) =>
          saved.text.includes(`row deleted: "${m} |`) && !not.some((l) => l.includes(`"${m} |`)),
      ),
      renamed: /: "Kind" → "Cost"/u.test(saved.text),
      cellsNotWritten: not.filter((l) => /\{qx0\d+\} is no cell of this table/u.test(l)).length,
      file: rowsOf(file).slice(1),
      folderRows: folder
        .filter((l) => l.startsWith("  | "))
        .map((l) => l.replace(/\{[a-z0-9]+\} /gu, "")),
    }).toEqual({
      head: expect.stringMatching(/^Saved Kites\.pptx: 4 changes written, 3 not\./u),
      rowsWritten: [true, true, true],
      renamed: true,
      cellsNotWritten: 3,
      file: ["Kasim Rove | Sled | 72", "Neve Allard | Box | 51", "Tobin Vask | Delta | 33"],
      folderRows: [
        "  | Maker | Cost | Kites |",
        expect.stringMatching(/^ {2}\| Kasim Rove \| £\d+ \| 72 \|$/u),
        expect.stringMatching(/^ {2}\| Neve Allard \| £\d+ \| 51 \|$/u),
        expect.stringMatching(/^ {2}\| Tobin Vask \| £\d+ \| 33 \|$/u),
      ],
    });
  });

  it("writes a cell's words written with no anchor in its row's place", async () => {
    const file = await kites("Kites unanchored.pptx");
    rewrite(file, (lines) =>
      lines
        .map((l) => l.replace(/\| \{[a-z0-9]+\} Sled \|/u, "| £9 |"))
        .map((l) => l.replace(/^ {2}\| \{[a-z0-9]+\} Tobin Vask \|/u, "  | Tobin Vask-Ruse |")),
    );
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      not: notWritten(saved.text),
      rows: rowsOf(file).filter((r) => /Kasim|Tobin/u.test(r)),
      again: (await ao("save", file)).text,
    }).toEqual({
      exit: 0,
      not: [],
      rows: ["Kasim Rove | £9 | 72", "Tobin Vask-Ruse | Delta | 33"],
      again: expect.stringMatching(/Nothing to save/u),
    });
  });
});
