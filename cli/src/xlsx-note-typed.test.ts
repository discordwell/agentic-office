// A cell's note typed in a sheet's file with its first words another way round, `B2 note: …`, is the note, where the
// line was refused as of no form.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

it.each(["B2 note: Laid by hand.", "note B2: Laid by hand.", "Comment on B2: Laid by hand.", "note on cell B2: Laid by hand.", "B2 comment: Laid by hand."])(
  "`%s` is a note on the cell",
  async (line) => {
    const s = new XSheet("Hedges");
    [["Hedge", "Yards"], ["Blackthorn", 40]].forEach((r, k) => s.line(k + 1, 1, r.map((v) => ({ v }))));
    const file = bookFile("Hedges.xlsx", [s]);
    await runAo(["open", file], { PATH: "" });
    appendFileSync(join(`${file}.ao`, "sheets/Hedges.md"), `${line}\n`);
    const { exit, text } = await runAo(["save", file], { PATH: "" });
    expect(exit, text).toBe(0);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    expect(m.model.sheets[0]?.notes.map((n) => [n.at.row, n.at.col, n.text])).toEqual([[2, 2, "Laid by hand."]]);
    expect(m.model.sheets[0]?.cells.get(2, 2)?.cached).toMatchObject({ kind: "number" });
  },
);
