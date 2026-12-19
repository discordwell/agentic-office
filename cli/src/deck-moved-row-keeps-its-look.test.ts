// A table row's line moved, anchors and all, to another slide's table arrives with each cell's own look: its fill as
// it was, whatever the rows of the table it joins hold, and the receipt says so. A fill the same save gives the moved
// cell on the line of the table it joins is written there. A new row's receipt names the fill the file then holds,
// though the row whose look it takes changes in the same save.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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
  it("keeps each cell's own fill and words' colour, though no row of the table it joins holds its word", async () => {
    const file = await twoTables();
    rowMoved(file, "m-1", "k-3");
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written|plain look/u);
    expect(s.text).toMatch(/row added: "m-1 \| mend the gunwale \| stop", moved from \{[a-z0-9]+\} in slides\/03-[^,]+, each cell as it looked there$/mu);
    expect(rows(file, 2)).toEqual([
      "k-1 | tar the hull | go 93C47D",
      "k-2 | splice the hawser | hold F6B26B",
      "k-3 | oil the thole | go 93C47D",
      "m-1 | mend the gunwale | stop E06666 words FFEE99",
    ]);
    expect(rows(file, 3)).toEqual(["m-2 | coil the sheet | go 93C47D", "m-3 | bail the dory | hold F6B26B"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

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

  it("writes the fill the same save gives a moved cell on the line of the table it joins", async () => {
    const file = await twoTables();
    const row = rowMoved(file, "m-1", "k-3");
    const cell = /\{([a-z0-9]+)\} stop \|$/u.exec(row)?.[1] ?? "";
    // Its fill taken off slide 3's table line and named, another colour, on slide 2's.
    const from = slidePath(file, 3);
    writeFileSync(from, readFileSync(from, "utf8").replace(` {${cell}} E06666,`, ""));
    const to = slidePath(file, 2);
    writeFileSync(to, readFileSync(to, "utf8").replace(" · cell fills ", ` · cell fills {${cell}} 9900FF, `));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written|is no cell of|stays: write/u);
    expect(rows(file, 2).at(-1)).toBe("m-1 | mend the gunwale | stop 9900FF words FFEE99");
    expect(rows(file, 3)).toEqual(["m-2 | coil the sheet | go 93C47D", "m-3 | bail the dory | hold F6B26B"]);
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
