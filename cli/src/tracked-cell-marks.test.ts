// A tracked save that makes a cell of several paragraphs, in a new table or a new row, marks each
// paragraph mark it inserts once: ECMA-376's paragraph mark properties hold one w:ins at most.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each paragraph's words, with the number of w:ins its mark's properties hold. */
function marks(file: string): string[] {
  return [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>).)*<\/w:p>/gu)].map((m) => {
    const mark = /<w:pPr>.*?<w:rPr>(.*?)<\/w:rPr>.*?<\/w:pPr>/u.exec(m[0])?.[1] ?? "";
    const words = [...m[0].matchAll(/<w:t[^>]*>([^<]*)</gu)].map((t) => t[1]).join("");
    return `${words}: ${(mark.match(/<w:ins /gu) ?? []).length}`;
  });
}

async function savedTracked(file: string): Promise<void> {
  const out = await runAo(["save", file, "--track"], {});
  expect(out.text).not.toMatch(/Not saved/u);
  expect(out.exit).toBe(0);
}

async function newFile(lines: readonly string[]): Promise<string> {
  const file = written("Crates.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  return file;
}

describe("a tracked new cell of several paragraphs", () => {
  it("marks each of its paragraph marks inserted once, in a new table under a line", async () => {
    const file = await newFile(["Top.", "| Crate ¶ Box 1 ¶ Class nets |"]);
    await savedTracked(file);
    expect(marks(file)).toEqual(
      expect.arrayContaining(["Crate: 1", "Box 1: 1", "Class nets: 0"]),
    );
  });

  it("marks each of its paragraph marks inserted once, in a new table first in a file", async () => {
    const file = await newFile(["| Crate ¶ Box 1 ¶ Class nets |", "| Crate ¶ Box 2 ¶ Class rope |"]);
    await savedTracked(file);
    expect(marks(file).filter((m) => /: [2-9]/u.test(m))).toEqual([]);
    expect(marks(file)).toEqual(expect.arrayContaining(["Box 2: 1", "Class rope: 0"]));
  });

  it("marks each of its paragraph marks inserted once, in a new row of an old table", async () => {
    const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const file = wordFile(
      "Shed.docx",
      `${p("Shed.")}<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        `<w:tr><w:tc>${p("Shelf")}</w:tc></w:tr></w:tbl>${p("End.")}`,
    );
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    editBody(file, inserted("Shelf |", "| Crate ¶ Box 3 ¶ Class tins |"));
    await savedTracked(file);
    expect(marks(file)).toEqual(
      expect.arrayContaining(["Crate: 1", "Box 3: 1", "Class tins: 0", "Shelf: 0"]),
    );
  });
});
