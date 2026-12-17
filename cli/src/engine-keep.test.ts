// The keep a save gives a table it adds a row to, its row before the last kept with the last, is the engine's: no
// claim, read-back, change count, unsaved count or table line's [ ] of the agent's holds it, and the saved file carries
// it, said once. A save that changes a table's cells or deletes a row keeps nothing. A tracked save writes none on a
// row the table has, since Reject of its changes would leave it. Through a turn that asks for the agent's claim, as a
// library host runs one.
import { afterEach, describe, expect, it } from "vitest";
import type { FinishInput } from "@agentic-office/contracts";
import type { SaveResult } from "@agentic-office/contracts/folder";
import { removeCopies } from "./testing/files.ts";
import { statedTurn, type Stated } from "./testing/stated.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;
const TOOLS = ["Ladder", "Hedge shears", "Wheelbarrow", "Drill", "Sander", "Saw horse"];

/** A tool library's loans: a header row and six tools, then a closing line. */
function toolShed(): string {
  const rows = [["Tool", "Lent to"], ...TOOLS.map((t, k) => [t, `Bay ${k + 1}`])];
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
  return wordFile(
    "Tool shed.docx",
    [
      para("Tool library", "Heading1"),
      para("Returns are logged at the desk."),
      table,
      para("Tools go back by Sunday."),
    ].join(""),
  );
}

const anchorOf = (line: string): string => /^\{([0-9a-z]{6})\}/u.exec(line)?.[1] ?? "";
/** The body line that holds `text`, and its anchor. */
function lineWith(t: Stated, text: string): { readonly line: string; readonly anchor: string } {
  const line =
    t
      .body()
      .split("\n")
      .find((l) => l.includes(text)) ?? "";
  return { line, anchor: anchorOf(line) };
}
const edited = (changes: readonly { anchor: string; now: string }[]): FinishInput => ({
  outcome: "edited",
  changes: changes.map((c) => ({ ...c, summary: "as asked" })),
});
const applied = (r: SaveResult): Extract<SaveResult, { outcome: "applied" }> => {
  if (r.outcome !== "applied") throw new Error(`not applied: ${JSON.stringify(r)}`);
  return r;
};
const mismatches = (r: SaveResult): unknown[] => {
  const f = applied(r).finish;
  return f.accepted ? [] : "mismatches" in f ? [...f.mismatches] : [f];
};
const replace = (from: string, to: string) => (lines: string[]) =>
  lines.map((l) => l.replace(from, to));

/** Whether each row of the saved file's table keeps with the next: every paragraph of the row does. */
function keeps(file: string): boolean[] {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    return paras.length > 0 && paras.every((p) => p[0].includes("<w:keepNext/>"));
  });
}
/** No row of the seven keeps with the next. */
const NONE = Array.from({ length: 7 }, () => false);

describe("a save that changes a table", () => {
  it("is claimed by the row the agent added, and the saved file keeps the row before the last with the last", async () => {
    const file = toolShed();
    const t = await statedTurn(file);
    t.edit((lines) =>
      lines.flatMap((l) => (l.includes("| Saw horse |") ? [l, "| Step stool | Bay 7 |"] : [l])),
    );
    const r = await t.save(edited([{ anchor: "+", now: "Step stool" }]));
    expect(mismatches(r)).toEqual([]);
    expect(keeps(file)).toEqual([...NONE.slice(0, -1), true, false]);
    const said = t.text(r).split("\n");
    expect(said.filter((l) => l.includes("last two rows"))).toEqual([
      `note: table {${lineWith(t, "⟦table").anchor}} keeps its last two rows together`,
    ]);
    expect(said[0]).toMatch(/· 1 change ·/u);
  });

  it("is claimed by a row once for two cells of it", async () => {
    const file = toolShed();
    const t = await statedTurn(file);
    const last = lineWith(t, "| Saw horse |");
    t.edit(replace("| Saw horse | Bay 6 |", "| Trestle | Bay 9 |"));
    expect(mismatches(await t.save(edited([{ anchor: last.anchor, now: "Bay 9" }])))).toEqual([]);
  });

  it("deletes a row claimed by its anchor with nothing now", async () => {
    const file = toolShed();
    const t = await statedTurn(file);
    const gone = lineWith(t, "| Drill |");
    t.edit((lines) => lines.filter((l) => !l.includes("| Drill |")));
    expect(mismatches(await t.save(edited([{ anchor: gone.anchor, now: "" }])))).toEqual([]);
    expect(keeps(file)).toEqual(NONE.slice(1));
  });

  it("takes back the anchor of the row before the last retyped without it, with no core fault", async () => {
    const t = await statedTurn(toolShed());
    const pen = lineWith(t, "| Sander |");
    t.edit((lines) => replace("Bay 5", "Bay 8")(replace(`{${pen.anchor}} `, "")(lines)));
    const r = applied(await t.save(edited([{ anchor: pen.anchor, now: "Bay 8" }])));
    expect({ notes: r.notes.map((n) => n.note), accepted: r.finish.accepted }).toEqual({
      notes: expect.arrayContaining(["anchor_restored"]) as unknown,
      accepted: true,
    });
  });

  it("is tracked as the agent's changes alone in a tracked turn, which keeps no row it would not track", async () => {
    const file = toolShed();
    const t = await statedTurn(file, "tracked");
    const last = lineWith(t, "| Saw horse |");
    t.edit(replace("| Bay 6 |", "| Bay 9 |"));
    expect(mismatches(await t.save(edited([{ anchor: last.anchor, now: "Bay 9" }])))).toEqual([]);
    expect({ keeps: keeps(file), tracked: mainXml(file).includes("w:pPrChange") }).toEqual({
      keeps: NONE,
      tracked: false,
    });
  });

  it("is claimed by the row before the last for a cell of it in a tracked turn, and says what the cell landed as", async () => {
    const file = toolShed();
    const t = await statedTurn(file, "tracked");
    const pen = lineWith(t, "| Sander |");
    t.edit(replace("| Bay 5 |", "| Bay 8 |"));
    const r = await t.save(edited([{ anchor: pen.anchor, now: "Bay 8" }]));
    const said = t.text(r).split("\n");
    const head = said.findIndex((l) => l.includes(`{${pen.anchor}}`));
    expect({ mismatches: mismatches(r), next: said[head + 1], keeps: keeps(file) }).toEqual({
      mismatches: [],
      next: "  landed as: 1 word deleted, 1 word inserted",
      keeps: NONE,
    });
  });
});

describe("a table line a save gave its keep", () => {
  it("takes a look word in a [ ] of its own before the keep's, its counts as the agent left them", async () => {
    const t = await statedTurn(toolShed());
    t.edit((lines) =>
      lines.flatMap((l) => (l.includes("| Saw horse |") ? [l, "| Trestle | Bay 7 |"] : [l])),
    );
    applied(await t.save(edited([{ anchor: "+", now: "Trestle" }])));
    const head = lineWith(t, "⟦table");
    t.edit((lines) =>
      lines.map((l) =>
        l === head.line
          ? l
              .replace("8 rows", "7 rows")
              .replace(`{${head.anchor}} `, `{${head.anchor}} [kept on one page] `)
          : l,
      ),
    );
    const r = await t.save(edited([{ anchor: head.anchor, now: "Trestle" }]));
    expect({ outcome: r.outcome, head: lineWith(t, "⟦table").line }).toEqual({
      outcome: "applied",
      head: expect.stringContaining("[kept on one page") as unknown,
    });
  });
});

describe("a cell a save changed", () => {
  it("put back is a revert of that save, which leaves the table's keeps as they were", async () => {
    const file = toolShed();
    const t = await statedTurn(file);
    const start = t.body();
    t.edit(replace("| Bay 6 |", "| Bay 9 |"));
    expect(mismatches(await t.save(edited([{ anchor: "+", now: "words it lacks" }])))).not.toEqual(
      [],
    );
    t.edit(() => start.split("\n"));
    const r = applied(await t.save({ outcome: "no_change", why: "already_satisfied" }));
    expect({
      kinds: r.receipts.map((x) => x.asked.map((a) => a.kind)),
      accepted: r.finish.accepted,
      keeps: keeps(file),
    }).toEqual({ kinds: [["revert_ops"]], accepted: true, keeps: NONE });
  });
});

describe("a folder whose table changed and was not saved", () => {
  it("names only the agent's lines as unsaved", async () => {
    const t = await statedTurn(toolShed());
    t.edit(replace("| Bay 6 |", "| Bay 9 |"));
    t.edit(replace("back by Sunday", "back by Monday"));
    const lines = ["| Saw horse |", "back by Monday"].map(
      (x) =>
        t
          .body()
          .split("\n")
          .findIndex((l) => l.includes(x)) + 1,
    );
    const check = await t.folder.turnCheck();
    expect(check.findings.map((f) => f.statement)).toEqual([
      `Your folder holds 2 changes that were never saved: body.md lines ${lines.join(", ")}. Nothing reached the document.`,
    ]);
  });
});
