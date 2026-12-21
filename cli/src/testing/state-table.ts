// A deck with one slide a table, each a list of tasks whose cells are filled by their words, and what the saved file
// holds of it: each row's words, with each cell's own fill and its words' own colour.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { expect } from "vitest";
import { ao, slidePath } from "./deck-folder.ts";
import { written } from "./files.ts";

/** A word's fill, or its fill and its words' colour: `C0392B` or `C0392B on FFEE99`. */
export type Fills = Readonly<Record<string, string>>;

/** A deck whose slides 2 on each hold one of the tables, the first row its header, each body cell filled by its word. */
export async function stateDeck(tables: readonly (readonly string[])[], fills: Fills): Promise<string> {
  const file = written("Gantry.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  tables.forEach((rows, i) => {
    const lines = [`# slide · layout "${layout}"`, `title: tasks, part ${i + 1}`, "content:", "  table"];
    writeFileSync(join(`${file}.ao`, `slides/01${"abc"[i] ?? ""}.md`), [...lines, ...rows.map((r) => `  | ${r} |`), ""].join("\n"));
  });
  expect((await ao("save", file)).exit).toBe(0);
  tables.forEach((_, i) => {
    const path = slidePath(file, i + 2);
    const text = readFileSync(path, "utf8");
    const cells = [...text.matchAll(/\{([a-z0-9]+)\} ([^|{}]+?) (?=\|)/gu)].flatMap((m) => {
      const [fill, ink] = (fills[m[2] ?? ""] ?? "").split(" on ");
      return fill === "" || fill === undefined ? [] : [{ anchor: m[1] ?? "", fill, ink }];
    });
    const inks = cells.flatMap((c) => (c.ink === undefined ? [] : [`{${c.anchor}} ${c.ink}`]));
    const facts = [
      ...(cells.length === 0 ? [] : [`cell fills ${cells.map((c) => `{${c.anchor}} ${c.fill}`).join(", ")}`]),
      ...(inks.length === 0 ? [] : [`cell text ${inks.join(", ")}`]),
    ];
    if (facts.length === 0) return;
    writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · ${facts.join(" · ")}`));
  });
  expect((await ao("save", file)).text).not.toMatch(/not written/iu);
  return file;
}

const colour = (xml: string): string | undefined => /srgbClr val="([0-9A-F]{6})"/u.exec(xml)?.[1];

/** Each body row of slide n's table in the saved file: each cell's words, and its own fill and its words' own colour. */
export function bodyRows(file: string, n: number): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((row) =>
    [...row[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)]
      .map(([cell]) => {
        const words = [...cell.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
        const fill = colour(/<a:tcPr\b[^>]*>.*?<\/a:tcPr>/su.exec(cell)?.[0] ?? "");
        const ink = colour(/<a:rPr\b[^>]*>.*?<\/a:rPr>/su.exec(cell)?.[0] ?? "");
        return `${words}${fill === undefined ? "" : ` ${fill}`}${ink === undefined ? "" : ` on ${ink}`}`;
      })
      .join(" | "),
  );
}

/** Slide n's file with the lines `find` matches each put to `to`'s lines. */
export function rowsPut(file: string, n: number, find: RegExp, to: (line: string) => readonly string[]): void {
  const path = slidePath(file, n);
  const lines = readFileSync(path, "utf8").split("\n");
  expect(lines.some((l) => find.test(l))).toBe(true);
  writeFileSync(path, lines.flatMap((l) => (find.test(l) ? to(l) : [l])).join("\n"));
}
