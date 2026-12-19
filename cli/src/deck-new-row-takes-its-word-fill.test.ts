// A new row in a table whose fills follow a column's words takes the fill of the row with its word, or with none the
// plain look, no fill of its own, and the receipt says which fill it took; it never takes the fill of the row above
// without a word. The save after it has nothing to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

it("fills a new row's mark as the row holding its word, not as the row above", async () => {
  const file = await tasks("cells");
  rowAdded(file, "waiting", "  | rake reeds | ready |");
  const s = await ao("save", file);
  expect(s.text).toMatch(/row added: "rake reeds \| ready", "ready" filled 93C47D, as in the row of "clear ditch"$/mu);
  expect(rows(file)).toEqual([
    "clear ditch none | ready 93C47D",
    "lay hedge none | waiting F6B26B",
    "rake reeds none | ready 93C47D",
    "mend gate none | stuck E06666",
  ]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("gives a new row whose mark no row holds the plain look, and says so", async () => {
  const file = await tasks("cells");
  rowAdded(file, "waiting", "  | cut sedge | done |");
  const s = await ao("save", file);
  expect(s.text).toMatch(/row added: "cut sedge \| done", "done" with no fill of its own, the plain look: no row of this table holds it$/mu);
  expect(rows(file)[2]).toBe("cut sedge none | done none");
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("fills a whole new row as the row whose mark it shares, where the fills are the rows'", async () => {
  const file = await tasks("rows");
  rowAdded(file, "waiting", "  | rake reeds | stuck |");
  const s = await ao("save", file);
  expect(s.text).toMatch(/row added: "rake reeds \| stuck", filled E06666, as the row of "mend gate", whose "mark" is "stuck" too$/mu);
  expect(rows(file)[2]).toBe("rake reeds E06666 | stuck E06666");
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
