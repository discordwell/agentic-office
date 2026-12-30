// A save proves what it left alone: a part of the file that no line asked for and that changed all the same, by a fault of the save's own, refuses it, and nothing is written.
import { readFileSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { newHost, openTurn } from "@agentic-office/host/session";
import { pathsOf } from "@agentic-office/host/state";
import type { AnchorId, CallId } from "@agentic-office/types";
import { each } from "../../calls/src/testing/each.ts";
import { para, run, table, word } from "../../calls/src/testing/word.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { bytesAt, folderOf } from "./testing/kinds.ts";

afterEach(removeCopies);

test("a save whose writing changes a page header or a line that nobody touched writes nothing, and names it", () =>
  each([["header-footer.md", "Heron Rowers", "a page header (header-footer.md line 1)"], ["body.md", "Bring the plans", "the body (body.md line 5)"]], async (name, words, part) => {
    const path = written("Letter.docx", word(para(run("The meeting is on Monday.")) + table([["Oars", "Loft"], ["Ropes", "Shed"]]) + para(run("Bring the plans of the shed.")), { header: para(run("Heron Rowers")) }));
    const was = bytesAt(path);
    const turn = await openTurn(pathsOf(path), newHost());
    const line = readFileSync(`${folderOf(path)}/${name}`, "utf8").split("\n").find((l) => l.includes(words));
    const stray = { op: "set_paragraph", anchor: line?.slice(1, 7) as AnchorId, align: "center" } as const;
    const apply = turn.doc.apply.bind(turn.doc);
    Object.assign(turn.doc, { apply: ((f, batch, call) => apply(f, { ...batch, ops: [...batch.ops, stray] }, call)) satisfies typeof apply });
    editBody(path, (lines) => lines.map((l) => l.replace("Monday", "Tuesday")));
    const r = await turn.folder.save({ outcome: "edited" }, "call-1" as CallId);
    expect(turn.folder.text(r, 20_000)).toContain(`The save would have changed ${part} too, which no line asks for. Nothing was saved.`);
    expect([r.outcome, bytesAt(path)]).toEqual(["refused", was]);
  }));
