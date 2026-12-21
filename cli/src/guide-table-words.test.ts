// The table words the guide's line of own looks prints, typed on a table's line as they stand there, are words a save
// takes: the short table's, every row kept on one page, and the long one's, its last rows kept.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string): string => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const table = (rows: number): string =>
  `<w:p><w:r><w:t>What each jar holds.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${Array.from({ length: rows }, (_, k) => `<w:tr>${cell(`Pumice ${k + 1}`)}${cell(`${k + 7}`)}</w:tr>`).join("")}</w:tbl><w:p><w:r><w:t>The jars stand in a row.</w:t></w:r></w:p>`;

/** A file of one table, and every [ ] the guide's line says a table takes, as printed. */
async function opened(rows: number): Promise<{ file: string; forms: string[] }> {
  const file = wordFile("Gypsum.docx", table(rows));
  await runAo(["open", file], {});
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  const said = guide.split("; a table's, its style and ")[1]?.split("\n")[0] ?? "";
  return { file, forms: [...said.matchAll(/\[([^\]]+)\]/gu)].map((m) => m[1] ?? "") };
}

/** Saves the table's line with these words added to its [ ]: the exit, the text, and which rows keep with the next. */
async function typed(file: string, words: string) {
  editBody(file, (ls) =>
    ls.map((l) =>
      l.replace(/^(\{\w{6}\}) (?:\[([^\]]*)\] )?⟦table/u, (_m, a: string, own?: string) =>
        `${a} [${own === undefined ? "" : `${own} · `}${words}] ⟦table`,
      ),
    ),
  );
  const out = await runAo(["save", file], {});
  const kept = [...mainXml(file).matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) =>
    m[0].includes("<w:keepNext/>"),
  );
  return { out, kept };
}

describe("the table words the guide prints", () => {
  it("are taken by a save, typed as printed on a short table's line", async () => {
    const { file, forms } = await opened(4);
    expect(forms[0]).toMatch(/^kept on one page/u);
    const r = await typed(file, (forms[0] ?? "").replaceAll(" N pt", " 6 pt"));
    expect(r.out.text).not.toMatch(/Not saved|Not written/u);
    expect(r.out.exit).toBe(0);
    expect(r.kept).toEqual([true, true, true, false]);
    expect(mainXml(file).match(/<w:cantSplit\/>/gu)).toHaveLength(4);
  });

  it("are taken on a long table's line, whose last rows are kept", async () => {
    const { file, forms } = await opened(7);
    expect(forms).toContain("last rows kept");
    const r = await typed(file, "last rows kept");
    expect(r.out.text).not.toMatch(/Not saved|Not written/u);
    expect(r.kept).toEqual([false, false, false, false, false, true, false]);
  });
});
