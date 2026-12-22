// A new table's ⟦table⟧ line as an agent may type it above the rows it heads is that table's line: ⟦ table ⟧ or
// ⟦Table⟧, with a list marker before it, or with an empty line between it and the rows, above new rows and above rows
// made of the document's own lines, directly and tracked. Typed indented under a row, as a table in a cell, it is
// refused with the words of a table in a cell, as that table's rows are, not as text.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const ROWS = ["| Ebb | Jusant |", "| Slack at noon | Étale à midi |"];

async function made(lines: readonly string[]): Promise<string> {
  const file = written("Wexcombe.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  return file;
}

const tables = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
const words = (file: string): string => mainXml(file).replace(/<[^>]+>/gu, "");

const FORMS: readonly (readonly [string, readonly string[]])[] = [
  ["⟦ table ⟧", ["⟦ table ⟧"]],
  ["⟦Table⟧", ["⟦Table⟧"]],
  ["- ⟦table⟧", ["- ⟦table⟧"]],
  ["⟦table⟧ and an empty line", ["⟦table⟧", ""]],
  ["[no lines] ⟦Table · 2 columns⟧", ["[no lines] ⟦Table · 2 columns⟧"]],
];

describe("a new table's line as an agent may type it", () => {
  for (const [name, form] of FORMS)
    for (const track of [false, true])
      it(`${name} above new rows heads them${track ? ", tracked" : ""}`, async () => {
        const file = await made(["Wexcombe tides.", ...form, ...ROWS]);
        const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
        expect(out.text).not.toMatch(/Not saved|Not written/u);
        expect(out.exit).toBe(0);
        const all = tables(file);
        expect(all).toHaveLength(1);
        expect(all[0]).toMatch(/Jusant/u);
        expect(words(file)).not.toMatch(/⟦|table⟧/iu);
        if (name.startsWith("[no lines]")) expect(all[0]).not.toMatch(/w:val="single"/u);
      });

  it("- ⟦table⟧ above rows of the document's own lines heads them", async () => {
    const file = await made(["Ebb ends late.", "Glimmet quay."]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) => [
      "- ⟦table⟧",
      `${ls[0]?.slice(0, 8)} | Ebb ends late. | Jusant tardif. |`,
      `${ls[1]?.slice(0, 8)} | Glimmet quay. | Quai Glimmet. |`,
      ...ls.slice(2),
    ]);
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    expect(tables(file)[0]).toMatch(/Quai Glimmet/u);
  });

  const INDENTED = ["⟦table⟧", "⟦Table⟧", "[no lines] ⟦table⟧", "[no lines · widths 90 pt, 90 pt]"];
  for (const typed of INDENTED)
    it(`${typed} indented under a row is refused as a table in a cell, once for its lines`, async () => {
      const file = await made(["| Caisse | Kiste |", `  ${typed}`, ...ROWS.map((r) => `  ${r}`)]);
      const out = await runAo(["save", file], {});
      expect(out.exit).toBe(1);
      expect(out.text).toMatch(/^- body\.md lines 2 to 4: A save cannot make a table in a cell yet/mu);
      expect(out.text).not.toMatch(/is a table's line, not text/u);
    });
});
