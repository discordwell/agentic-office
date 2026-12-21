// A bulleted list typed into a new document with items one level in, "  - " under "- ", is saved in one save: the
// inner items are bullets of the same list one level in, as a person would see them indented under the item above.
// The list the save makes has a level for them, where its document's own bullet list has one level only.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved once; the file and the save's answer. */
async function savedNew(lines: readonly string[]) {
  const file = written("Potting bench.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file], {});
  return { file, out };
}

/** Each list paragraph's words with its list and level, in order. */
function items(xml: string): { words: string; numId: string; level: string }[] {
  return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].flatMap(([p]) => {
    const numId = /<w:numId w:val="(\d+)"\/>/u.exec(p)?.[1];
    if (numId === undefined) return [];
    const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
    return [{ words, numId, level: /<w:ilvl w:val="(\d+)"\/>/u.exec(p)?.[1] ?? "0" }];
  });
}

/** The number format of a list's level, through its w:num's definition. */
function levelFormat(numbering: string, numId: string, level: string): string | undefined {
  const num = new RegExp(`<w:num w:numId="${numId}"[^>]*>[\\s\\S]*?<\\/w:num>`, "u").exec(numbering);
  const abstract = /<w:abstractNumId w:val="(\d+)"\/>/u.exec(num?.[0] ?? "")?.[1];
  const def = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstract}"[^>]*>[\\s\\S]*?<\\/w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  const lvl = new RegExp(`<w:lvl [^>]*w:ilvl="${level}"[^>]*>[\\s\\S]*?<\\/w:lvl>`, "u").exec(
    def ?? "",
  )?.[0];
  return /<w:numFmt w:val="(\w+)"\/>/u.exec(lvl ?? "")?.[1];
}

describe("a bulleted list with a second level typed into a new document", () => {
  it("writes the inner items one level in, bullets of the same list", async () => {
    const { file, out } = await savedNew([
      "[Title] Potting bench",
      "Bring these to the shed.",
      "- trowels",
      "- seed pans",
      "  - shallow ones for cress",
      "  - deep ones for leeks",
    ]);
    expect(out.exit).toBe(0);
    const list = items(mainXml(file));
    expect(list.map((i) => [i.words, i.level])).toEqual([
      ["trowels", "0"],
      ["seed pans", "0"],
      ["shallow ones for cress", "1"],
      ["deep ones for leeks", "1"],
    ]);
    expect(new Set(list.map((i) => i.numId)).size).toBe(1);
    const numbering = mainXml(file, "/word/numbering.xml");
    expect(levelFormat(numbering, list[0]?.numId ?? "", "1")).toBe("bullet");
    const inner = bodyLines(file).filter((l) => / {3}- ⟨[^⟩]*⟩ (shallow|deep) ones/u.test(l));
    expect(inner).toHaveLength(2);
  });
});
