// A save's receipt says what the save did that no line asked for, whatever else it says: in a save that writes some
// lines and refuses another, where it rebuilt a table whose rows no longer fit, and where it dropped a typed number.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);
/** The line that holds `owner`, then `added` under it after its own ↳ lines. */
const under =
  (owner: string, ...added: string[]) =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => !isUnder(l) && l.includes(owner));
    let end = at + 1;
    while (end < ls.length && isUnder(ls[end] ?? "")) end++;
    return [...ls.slice(0, end), ...added, ...ls.slice(end)];
  };

describe("what a save did that no line asked for", () => {
  it("is said in a save that writes some lines and refuses another", async () => {
    const file = wordFile(
      "Stall rules.docx",
      [
        p("Stall rules"),
        p("Stalls open at seven. Stalls shut early on fair days."),
        p("Bring your own awning."),
      ].join(""),
    );
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    editBody(file, (ls) =>
      under(
        "Bring your own",
        '  ↳ comment on "a striped canopy": Which one?',
      )(
        under(
          "Stalls open",
          '  ↳ comment on "Stalls shut early on fair days.": Fair days are as other days now.',
        )(ls.map((l) => (isUnder(l) ? l : l.replace(" Stalls shut early on fair days.", "")))),
      ),
    );
    const out = await runAo(["save", file, "--track"], {});
    expect({
      exit: out.exit,
      refused: out.text.includes("Not written"),
      note: /^- note: body\.md line \d+: the comment on "Stalls shut early on fair days\." also takes in the kept word "seven\."/mu.test(
        out.text,
      ),
    }).toEqual({ exit: 1, refused: true, note: true });
  });

  it("is said where a table whose rows no longer fit was saved as a new table", async () => {
    const cell = (t: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`;
    const row = (...cs: string[]): string => `<w:tr>${cs.map(cell).join("")}</w:tr>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Goods", "Cost")}${row("Rope", "4.20")}${row("Chain", "9.80")}</w:tbl>`;
    const file = wordFile(
      "Rope store.docx",
      `${p("Rope store")}${table}${p("Prices are per metre.")}`,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("| Goods | Cost |", "| Item | Price | Stock |")
          .replace("| Rope | 4.20 |", "| Line | 3.10 | 12 |")
          .replace("| Chain | 9.80 |", "| Cable | 8.40 | 5 |"),
      ),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toMatch(
      /^- note: body\.md line \d+: the table's rows no longer fit its columns, so it was saved as a new table/mu,
    );
  });

  it("is said where a number typed before a list item's words was dropped", async () => {
    const file = wordFile(
      "Stall rules.docx",
      [p("Stall rules"), p("Bring your own awning.")].join(""),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.endsWith("Bring your own awning.") ? [l, "- 1. Bring a torch."] : [l])),
    );
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toMatch(
      /^- note: body\.md line \d+: the typed number was dropped; the document numbers the line$/mu,
    );
  });
});
