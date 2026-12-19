// A new row in a table whose fills follow a column's words takes the fill of the row with its word even when the same
// save writes the table line's fills cut off with "…": that line is refused and sets no fill, so the rows keep the
// fills the file holds, and the new row follows those, and the receipt says which it took, not the row beside's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FILLS: Readonly<Record<string, string>> = { running: "93C47D", low: "F6B26B", choked: "E06666" };

/** A deck whose slide 2 holds a table of leats, each state cell filled by its word. */
async function leats(): Promise<string> {
  const file = written("Leat.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: leat checks",
      "content:",
      "  table",
      "  | leat | state |",
      "  | upper leat | running |",
      "  | head race | low |",
      "  | tail race | choked |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const marks = [...text.matchAll(/\{([a-z0-9]+)\} (running|low|choked) \|$/gmu)];
  const fills = marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`).join(", ");
  writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills}`));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Each body row of slide 2's table in the saved file: its words and its last cell's own fill. */
function rows(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
    const cells = [...m[0].matchAll(/<a:tc\b.*?<\/a:tc>/gsu)].map((c) => c[0]);
    const words = cells.map((c) => [...c.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""));
    const own = /<a:tcPr\b.*?<\/a:tcPr>|<a:tcPr\b[^>]*\/>/su.exec(cells.at(-1) ?? "")?.[0] ?? "";
    return `${words.join(" | ")} ${/srgbClr val="([0-9A-F]{6})"/u.exec(own)?.[1] ?? "none"}`;
  });
}

it("fills a new row as the row holding its word when the table line's fills are cut off with …", async () => {
  const file = await leats();
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => (l.includes(" content · table ") ? l.replace(/(cell fills \{[a-z0-9]+\} [0-9A-F]{6}), .*$/u, "$1, …") : l));
  expect(lines.find((l) => l.includes(" content · table "))).toMatch(/cell fills \{[a-z0-9]+\} 93C47D, …$/u);
  lines.splice(lines.findIndex((l) => l.includes(" choked |")) + 1, 0, "  | mill pond | running |");
  writeFileSync(path, lines.join("\n"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/line \d+: not written: "…" names no cell/u);
  expect(s.text).toMatch(/row added: "mill pond \| running", "running" filled 93C47D, as in the row of "upper leat"$/mu);
  expect(rows(file)).toEqual([
    "upper leat | running 93C47D",
    "head race | low F6B26B",
    "tail race | choked E06666",
    "mill pond | running 93C47D",
  ]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
