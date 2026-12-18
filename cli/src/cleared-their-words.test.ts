// Words that hold another author's pending insertion, cleared by a save. Direct, a save never writes their words
// away: the line that would is not written, the rest is, and the refusal names their change and the ↳ line that
// decides it. Tracked, the save's deletion goes inside their insertion, as Word writes it, and their change stays
// pending.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const INES = 'w:author="Ines Vardy" w:date="2026-12-04T08:30:00Z"';
const HERS = `ins Ines Vardy 2026-12-04T08:30:00Z " Badges go back at the gate."`;
const cell = (...paras: readonly string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
/** A one-cell table whose second paragraph ends with Ines Vardy's pending insertion, between two paragraphs. */
const BODY = [
  p(r("Desk rules.")),
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr>',
  cell(
    p(r("Keys are kept at the front desk.")),
    p(r("Visitors sign in on arrival."), ins(4, INES, " Badges go back at the gate.")),
  ),
  "</w:tr></w:tbl>",
  p(r("Ask at the desk.")),
].join("");

/** The main part's words, its markup taken out. */
const words = (file: string): string => mainXml(file).replace(/<[^>]+>/gu, "");

/** The row line emptied as `row` writes it, and her ↳ line kept, turned or taken out. */
function cleared(file: string, row: string, arrow: (l: string) => string | null): void {
  editBody(file, (lines) =>
    lines.flatMap((l) => {
      if (l.includes("Keys are kept")) return [`${l.slice(0, 8)} ${row}`];
      if (l.startsWith("  ↳ pending insertion by Ines Vardy")) {
        const turned = arrow(l);
        return turned === null ? [] : [turned];
      }
      return [l.replace("Ask at the desk.", "Ask at the front desk.")];
    }),
  );
}

describe("a cell emptied whose words hold another author's pending insertion", () => {
  it("direct, is not written while the rest is, and the refusal names her change and the line that decides it", async () => {
    const file = wordFile("Desk rules.docx", BODY);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    cleared(file, "|  |", () => null);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain('"the desk" → "the front desk"');
    expect(saved.text).toMatch(/its words hold Ines Vardy's pending insertion " Badges go back/u);
    expect(saved.text).toContain(
      '↳ reject insertion by Ines Vardy, 2026-12-04: " Badges go back at the gate."',
    );
    expect(saved.text).not.toMatch(/check fails/u);
    expect(marks(mainXml(file))).toEqual([HERS]);
    expect(words(file)).toContain("Keys are kept at the front desk.");
    expect(words(file)).toContain("Ask at the front desk.");
  });

  it("tracked, deletes the words inside her insertion, as Word writes it, and leaves her change pending", async () => {
    const file = wordFile("Desk rules.docx", BODY);
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    cleared(file, "|  |", () => null);
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.text).not.toMatch(/check fails/u);
    const all = marks(mainXml(file));
    expect(all).toContain(HERS);
    expect(all.filter((m) => m.startsWith("del Agent "))).toEqual([
      expect.stringMatching(/"Keys are kept at the front desk\."$/u),
      expect.stringMatching(/"Visitors sign in on arrival\."$/u),
      expect.stringMatching(/" Badges go back at the gate\." in ins Ines Vardy$/u),
    ]);
  });
});
