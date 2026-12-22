// A new row takes the colours its words have in the rows there, and none that says something else of another row.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a row of a word's own colour", () => {
  const FILLS: Readonly<Record<string, string>> = { ready: "93C47D", waiting: "F6B26B", stuck: "E06666" };

  /** A deck whose slide 2 holds a table of three tasks, filled by their mark: its mark cells, or `rows` whole. */
  async function tasks(fills: "cells" | "rows"): Promise<string> {
    const file = written("Gadwall.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Gadwall dyke tasks",
        "content:",
        "  table",
        "  | task | mark |",
        "  | clear ditch | ready |",
        "  | lay hedge | waiting |",
        "  | mend gate | stuck |",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const marks = [...text.matchAll(/\{([a-z0-9]+)\} (ready|waiting|stuck) \|$/gmu)];
    const set =
      fills === "cells"
        ? marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`)
        : marks.map((m, i) => `row ${i + 2} ${FILLS[m[2] ?? ""] ?? ""}`);
    writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${set.join(", ")}`));
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each body row of slide 2's table in the saved file: its words, and each cell's own fill. */
  function rows(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
      const cells = [...m[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)].map((c) => {
        const words = [...c[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
        const own = /<a:tcPr\b.*?<\/a:tcPr>|<a:tcPr\b[^>]*\/>/su.exec(c[0])?.[0] ?? "";
        return `${words} ${/srgbClr val="([0-9A-F]{6})"/u.exec(own)?.[1] ?? "none"}`;
      });
      return cells.join(" | ");
    });
  }

  /** Slide 2's file with `line` written after the row line holding `under`. */
  function rowAdded(file: string, under: string, line: string): void {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => l.includes(` ${under} |`));
    lines.splice(at + 1, 0, line);
    writeFileSync(path, lines.join("\n"));
  }

  it("fills a whole new row as the row whose mark it shares, where the fills are the rows'", async () => {
    const file = await tasks("rows");
    rowAdded(file, "waiting", "  | rake reeds | stuck |");
    const s = await ao("save", file);
    expect(s.text).toMatch(/row added: "rake reeds \| stuck", filled E06666, as the row of "mend gate", whose "mark" is "stuck" too$/mu);
    expect(rows(file)[2]).toBe("rake reeds E06666 | stuck E06666");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a row beside a coloured cell", () => {
  const FILLS: Readonly<Record<string, string>> = { cut: "93C47D", soaking: "F6B26B", split: "E06666" };

  /** A deck whose slide 2 holds a table of withies, each state cell filled by its word, a split's words pale yellow. */
  async function withies(): Promise<string> {
    const file = written("Withy.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: withy bed bundles",
        "content:",
        "  table",
        "  | bundle | state |",
        "  | long rods | cut |",
        "  | short rods | soaking |",
        "  | brown rods | split |",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const marks = [...text.matchAll(/\{([a-z0-9]+)\} (cut|soaking|split) \|$/gmu)];
    const fills = marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`).join(", ");
    const ink = marks.flatMap((m) => (m[2] === "split" ? [`{${m[1] ?? ""}} FFEE99`] : [])).join(", ");
    writeFileSync(
      path,
      text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills} · cell text ${ink}`),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each body row of slide 2's table in the saved file: its words, its last cell's own fill and its words' colour. */
  function rows(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
      const cells = [...m[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)].map((c) => c[0]);
      const words = cells.map((c) => [...c.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""));
      const last = cells.at(-1) ?? "";
      const own = /<a:tcPr\b.*?<\/a:tcPr>|<a:tcPr\b[^>]*\/>/su.exec(last)?.[0] ?? "";
      const text = /<a:txBody>.*<\/a:txBody>/su.exec(last)?.[0] ?? "";
      const ink = /srgbClr val="([0-9A-F]{6})"/u.exec(text)?.[1];
      const fill = /srgbClr val="([0-9A-F]{6})"/u.exec(own)?.[1] ?? "none";
      return `${words.join(" | ")} ${fill}${ink === undefined ? "" : ` words ${ink}`}`;
    });
  }

  it("gives a new row put beside a pale-on-red cell neither its fill nor its words' colour", async () => {
    const file = await withies();
    expect(rows(file)[2]).toBe("brown rods | split E06666 words FFEE99");
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    lines.splice(lines.findIndex((l) => l.includes(" split |")) + 1, 0, "  | white rods | stripped |");
    writeFileSync(path, lines.join("\n"));
    const s = await ao("save", file);
    expect(s.text).toMatch(/row added: "white rods \| stripped", "stripped" with no fill of its own, the plain look: no row of this table holds it$/mu);
    expect(rows(file)).toEqual([
      "long rods | cut 93C47D",
      "short rods | soaking F6B26B",
      "brown rods | split E06666 words FFEE99",
      "white rods | stripped none",
    ]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
