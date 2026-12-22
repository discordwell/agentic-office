// A style's line changed in styles.md with the whole text of a document is written in that save, whatever takes the
// style: cells, list items or only the styles built on it, where no line of the file keeps it through the save.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new file whose body is a title and `lines`, with `look` typed in styles.md for `style`, saved. */
async function rota(lines: readonly string[], style: string, look: string) {
  const file = written("Ferry rota.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} [Title] Ferry rota`,
    ...lines,
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const path = join(`${file}.ao`, "styles.md");
  const was = readFileSync(path, "utf8").split("\n");
  const at = was.findIndex((l) => l.includes(`   ${style} · `));
  const head = at < 0 ? `[${style}]  ` : (was[at] ?? "").slice(0, (was[at] ?? "").indexOf("Calibri"));
  const to = at < 0 ? was.findIndex((l) => l.startsWith("Defined")) : at;
  writeFileSync(path, was.toSpliced(to, at < 0 ? 0 : 1, head + look).join("\n"));
  return { file, out: await runAo(["save", file], {}) };
}

const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

const TABLE = ["| Day | Crew |", "| Monday | Ines |", "| Tuesday | Olaf |"];

for (const [what, lines] of [
  ["a table's cells", ["# Week one", ...TABLE]],
  ["list items", ["- Monday: Ines", "- Tuesday: Olaf"]],
  ["headings", ["# Monday", "## Ines"]],
] as const)
  it(`the body style's look goes in with a text of a title and ${what}`, async () => {
    const { file, out } = await rota(lines, "Normal", "Calibri 10 · 4 pt after · line 1.08 · 1 line");
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toMatch(/Not written|the next save/u);
    const xml = styleXml(file, "Normal");
    expect(xml).toContain('<w:sz w:val="20"/>');
    expect(xml).toMatch(/w:after="80"/u);
    expect(mainXml(file)).toContain('<w:pStyle w:val="Title"/>');
  });

for (const [what, style, lines] of [
  ["bulleted", "List Bullet", ["Who sails.", "- Monday: Ines", "- Tuesday: Olaf"]],
  ["numbered", "List Number", ["Who sails.", "1. Monday: Ines", "2. Tuesday: Olaf"]],
  ["cell's bulleted", "List Bullet", ["Who sails.", "| Day | Crew |", "| Monday | - Ines ¶ - Olaf |"]],
] as const)
  it(`the look of a ${what} item's style goes in with its first items`, async () => {
    const { file, out } = await rota(lines, style, "Calibri 13 · 4 pt after");
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toMatch(/Not written|the next save/u);
    expect(styleXml(file, style.replace(" ", ""))).toContain('<w:sz w:val="26"/>');
  });
