// A look typed in styles.md for a style that several new lines take is written with the first of them the save
// writes, whichever it refuses. styles.md then shows one row for the style: a second one typed under the same marker
// is read as the look the style is to have, and what a refusal says to do leads to a save that writes.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const LOOK = "[Title]     Georgia 26 · colour 1F3864";

/** A new file whose body is `lines`, saved. */
async function saved(lines: readonly string[]): Promise<string> {
  const file = written("Lock notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of"))]);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}
const stylesOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8").split("\n");
const setStyles = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(join(`${file}.ao`, "styles.md"), edit(stylesOf(file)).join("\n"));
/** styles.md with `rows` typed above ao's list of the styles on no line. */
const typeRows = (file: string, ...rows: readonly string[]): void =>
  setStyles(file, (ls) => ls.flatMap((l) => (l.startsWith("Defined") ? [...rows, l] : [l])));
const rowsOf = (file: string, lead: string): string[] =>
  stylesOf(file).filter((l) => l.startsWith(lead));
const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

it("a typed look goes with the first line written when the first line typed is refused", async () => {
  const file = await saved(["The gate opens at six.", "The lamp is lit at dusk."]);
  editBody(file, (ls) => [
    "[Title] Upper lock",
    "[No Such Style] The gate is shut.",
    ...ls.flatMap((l) => (l.includes("⟦end of") ? ["[Title] Lower lock", l] : [l])),
  ]);
  typeRows(file, LOOK);
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(1);
  expect(first.text).toContain('new line "Lower lock" (Title)');
  expect(styleXml(file, "Title")).toContain('w:ascii="Georgia"');
  expect(rowsOf(file, "[Title]")).toEqual([expect.stringMatching(/Georgia 26 .*1 line$/u)]);

  editBody(file, (ls) => ls.map((l) => l.replace("[No Such Style] ", "")));
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(rowsOf(file, "[Title]")).toEqual([expect.stringMatching(/Georgia 26 .*2 lines$/u)]);
});

it("a second row typed for a style whose own row stands as it was is the style's new look", async () => {
  const file = await saved(["[Title] Upper lock", "The gate opens at six."]);
  typeRows(file, LOOK);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('w:ascii="Georgia"');
  expect(rowsOf(file, "[Title]")).toEqual([expect.stringMatching(/Georgia 26 .*1 line$/u)]);
});

it("a typed row that waits stands in its style's place, and the next save writes it", async () => {
  const file = await saved(["The gate opens at six.", "", "| Day | Level |", "| 1 | high |"]);
  editBody(file, (ls) => ls.flatMap((l) => (l.endsWith("high |") ? [l, "| [Title] 2 | low |"] : [l])));
  typeRows(file, LOOK);
  await runAo(["save", file], {});
  expect(rowsOf(file, "[Title]")).toHaveLength(1);
  const next = await runAo(["save", file], {});
  expect(next.exit, next.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('w:ascii="Georgia"');
});

it("two rows of two looks are both kept and named, and deleting either as told saves the other", async () => {
  const file = await saved(["[Title] Upper lock", "The gate opens at six."]);
  typeRows(file, "[Title]     Georgia 26", "[Title]     Arial 20");
  editBody(file, (ls) => ls.map((l) => l.replace("at six", "at seven")));
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(1);
  const at = stylesOf(file).findIndex((l) => l.startsWith("[Title]")) + 1;
  for (const line of [at, at + 1])
    expect(first.text).toContain(
      `styles.md line ${line}: styles.md gives the style Title two looks, each on a line of its own: keep the line with the look you mean, and delete the other.`,
    );
  expect(rowsOf(file, "[Title]")).toEqual(["[Title]     Georgia 26", "[Title]     Arial 20"]);

  setStyles(file, (ls) => ls.filter((l) => !l.endsWith("Arial 20")));
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('w:ascii="Georgia"');
});

it("a refused second row names its style's line where the save left that line", async () => {
  const file = await saved(["## Upper lock", "The gate opens at six."]);
  setStyles(file, (ls) =>
    ls.flatMap((l) => (l.startsWith("## ") ? [l, "[Heading 2]  Calibri 20"] : [l])),
  );
  editBody(file, (ls) => ["# Weirs", ...ls]);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(1);
  const own = stylesOf(file).findIndex((l) => l.startsWith("## ")) + 1;
  expect(out.text).toContain(`styles.md line ${own} is the style Heading 2's: write its new look`);
});
