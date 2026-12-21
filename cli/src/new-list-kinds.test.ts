// Lists of two kinds, one inside the other, typed into a new document in one save: bullets typed with a bullet sign
// under a numbered item, and numbered items under a bullet, are bullets and numbers one level in, each where it was
// typed, and the outer list numbers on past them. Numbered items under a numbered item after such bullets are saved
// too, one level in in the outer list.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved once; the file and the save's answer. */
async function savedNew(lines: readonly string[]) {
  const file = written("Brask hall.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file], {});
  return { file, out };
}

/** The number format of a list's level, through its w:num's definition. */
function levelFormat(numbering: string, numId: string, level: string): string {
  const num = new RegExp(`<w:num w:numId="${numId}"[^>]*>[\\s\\S]*?<\\/w:num>`, "u").exec(numbering);
  const abstract = /<w:abstractNumId w:val="(\d+)"\/>/u.exec(num?.[0] ?? "")?.[1];
  const def = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstract}"[^>]*>[\\s\\S]*?<\\/w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  const lvl = new RegExp(`<w:lvl [^>]*w:ilvl="${level}"[^>]*>[\\s\\S]*?<\\/w:lvl>`, "u").exec(
    def ?? "",
  )?.[0];
  return /<w:numFmt w:val="(\w+)"\/>/u.exec(lvl ?? "")?.[1] ?? "none";
}

/** Each list paragraph's words, level, kind and list, in order. */
function items(file: string): { words: string; level: string; kind: string; numId: string }[] {
  const numbering = mainXml(file, "/word/numbering.xml");
  return [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].flatMap(([p]) => {
    const numId = /<w:numId w:val="(\d+)"\/>/u.exec(p)?.[1];
    if (numId === undefined) return [];
    const level = /<w:ilvl w:val="(\d+)"\/>/u.exec(p)?.[1] ?? "0";
    const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("");
    const kind = levelFormat(numbering, numId, level) === "bullet" ? "bullet" : "number";
    return [{ words, level, kind, numId }];
  });
}

describe("a list inside a list of the other kind, typed into a new document", () => {
  it("writes bullets under numbers and numbers under bullets where they were typed", async () => {
    const { file, out } = await savedNew([
      "[Title] Brask hall",
      "1. Choose the room.",
      "  - • The main hall seats eighty.",
      "  - • The side room seats twelve.",
      "2. Send the form.",
      "  1. The deposit is a quarter of the charge.",
      "  2. It comes back within a month.",
      "3. Wait for the letter.",
      "The hall provides:",
      "- tables and chairs",
      "  1. Stack them after use.",
      "  2. Count them before you leave.",
      "- a tea urn",
    ]);
    expect(out.exit).toBe(0);
    const list = items(file);
    expect(list.map((i) => [i.words, i.level, i.kind])).toEqual([
      ["Choose the room.", "0", "number"],
      ["The main hall seats eighty.", "1", "bullet"],
      ["The side room seats twelve.", "1", "bullet"],
      ["Send the form.", "0", "number"],
      ["The deposit is a quarter of the charge.", "1", "number"],
      ["It comes back within a month.", "1", "number"],
      ["Wait for the letter.", "0", "number"],
      ["tables and chairs", "0", "bullet"],
      ["Stack them after use.", "1", "number"],
      ["Count them before you leave.", "1", "number"],
      ["a tea urn", "0", "bullet"],
    ]);
    const numId = (words: string): string | undefined => list.find((i) => i.words === words)?.numId;
    expect(numId("Send the form.")).toBe(numId("Choose the room."));
    expect(numId("Wait for the letter.")).toBe(numId("Choose the room."));
    expect(numId("a tea urn")).toBe(numId("tables and chairs"));
    expect(numId("Count them before you leave.")).toBe(numId("Stack them after use."));
    expect(numId("Stack them after use.")).not.toBe(numId("tables and chairs"));
    expect(numId("The side room seats twelve.")).toBe(numId("The main hall seats eighty."));
    const lines = bodyLines(file);
    expect(lines.some((l) => l.endsWith("- ⟨1.⟩ Stack them after use."))).toBe(true);
    expect(lines.some((l) => l.endsWith("- ⟨2.⟩ Count them before you leave."))).toBe(true);
  });
});
