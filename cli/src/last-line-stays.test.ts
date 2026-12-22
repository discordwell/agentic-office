// The lines that end a Word body cut and pasted further up: the line they leave last did not move, and a save neither
// says that it did nor writes it anew. Direct, the lines below it go whole; tracked, their words are deleted, and the
// empty paragraph Word ends a body with stays under it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (id: string, text: string): string =>
  `<w:p w14:paraId="${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const BODY = [
  para("0A000001", "Opening."),
  para("0A000002", "Spades."),
  para("0A000006", "Nails."),
  para("0A000003", "Beans."),
  para("0A000004", "Advice."),
  para("0A000005", "Water early."),
].join("");

/** The last two lines moved up under the first, saved. */
async function moved(...flags: string[]): Promise<{ file: string; text: string }> {
  const file = wordFile("Guide.docx", BODY);
  await runAo(["open", file], {});
  editBody(file, (ls) => {
    const at = ls.findIndex((l) => l.endsWith("Advice."));
    const cut = ls.splice(at, 2);
    return ls.toSpliced(1, 0, ...cut);
  });
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return { file, text: saved.text };
}

/** The body's paragraphs as the file holds them. */
const paragraphs = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0]);

/** The words that changes delete or move away, a change's each. */
const struck = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:(del|moveFrom) [^>]*[^/]>([\s\S]*?)<\/w:\1>/gu)].map((m) =>
    (m[2] ?? "").replace(/<[^>]*>/gu, ""),
  );

describe("lines moved up from the body's end", () => {
  it("leave the line above them as it was, and nothing under it", async () => {
    const { file, text } = await moved();
    expect(text).toContain("Saved Guide.docx: 2 changes,");
    expect(text).toContain('moved "Water early." here');
    expect(text).not.toContain("Beans.");
    expect(paragraphs(file).at(-1)).toBe(para("0A000003", "Beans."));
    expect(bodyLines(file).map((l) => l.replace(/^\{\w+\} /u, "")).slice(0, 6)).toEqual([
      "Opening.",
      "Advice.",
      "Water early.",
      "Spades.",
      "Nails.",
      "Beans.",
    ]);
  });

  it("are the only words tracked, and Reject gives the old order back", async () => {
    const { file, text } = await moved("--track");
    expect(text).not.toContain('"Beans."');
    expect(paragraphs(file)).toContain(para("0A000003", "Beans."));
    expect(struck(file)).toEqual(["Advice.", "Water early."]);
    expect(mainXml(file).match(/>Beans\.</gu)).toHaveLength(1);
    editBody(file, (ls) => ls.map((l) => l.replace("↳ your pending ", "↳ your reject ")));
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(paragraphs(file).map((p) => p.replace(/<[^>]*>/gu, ""))).toEqual([
      "Opening.",
      "Spades.",
      "Nails.",
      "Beans.",
      "Advice.",
      "Water early.",
    ]);
  });
});
