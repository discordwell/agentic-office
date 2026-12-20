// The values that cross a process come back whole from JSON: doc_save's result over the socket, the driver's edit
// notice, and the folder checker's statements in the bundle.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { CallId, OpId } from "@agentic-office/types";
import { EditSeenSchema, FolderStatementSchema } from "../../session.ts";
import { docSave } from "../../tool.ts";
import type { SaveResult } from "../../types.ts";

const at = (line: number) => ({ file: "body.md", line });
const REFUSED: SaveResult = {
  outcome: "refused",
  written: false,
  changes: [
    { change: 0, state: "held" },
    { change: 1, state: "refused", problem: 0 },
  ],
  problems: [
    {
      code: "read_only_changed",
      at: at(14),
      reason: null,
      capability: null,
      said: '⟦field REF: "section 1"⟧ is missing. A field is not text; keep it where it was.',
      wrote: "{c2v6jd} File an appeal within 30 days. See the appeals page.",
      instead:
        '{c2v6jd} File an appeal within 30 days. See ⟦field REF: "section 1"⟧ and the appeals page.',
    },
  ],
  attemptUsed: false,
};
const APPLIED: SaveResult = {
  outcome: "applied",
  replayed: false,
  receipts: [],
  lines: [{ op: 1 as OpId, at: at(4) }],
  finish: { accepted: false, invalid: [], attemptsLeft: 1 },
  notes: [
    { note: "folded", at: at(4), count: 1, kinds: ["space"] },
    { note: "anchor_restored", at: at(14) },
    { note: "marks_given", at: at(4), words: "$7.40.", marks: ["b"] },
  ],
  rewritten: [at(4), at(12)],
};
const CASES: readonly (readonly [string, Schema<unknown>, unknown])[] = [
  ["a refused save", docSave.output, REFUSED],
  ["an applied save", docSave.output, APPLIED],
  [
    "an edit notice",
    EditSeenSchema,
    {
      call: "c-7" as CallId,
      tool: "Edit",
      file: "body.md",
      old: "30",
      fresh: "45",
      failed: "not_unique",
    },
  ],
  ["an unsaved statement", FolderStatementSchema, { kind: "folder.unsaved", at: [at(4), at(14)] }],
  [
    "a failed-edit statement",
    FolderStatementSchema,
    {
      kind: "folder.edit_failed",
      edits: [
        {
          call: "c-8" as CallId,
          tool: "Write",
          file: "body.md",
          old: null,
          fresh: "x",
          error: "cancelled",
        },
      ],
    },
  ],
];

describe("folder values across a process", () => {
  it.each(CASES)("schemas: %s survives JSON", (_, schema, value) => {
    expect(z.parse(schema, JSON.parse(JSON.stringify(value)))).toEqual(value);
  });
});

describe("a save's notes across a process", () => {
  it("keeps a put-back end line, an edited Set by hand line and a changed ↳ line put back", () => {
    const noted: SaveResult = {
      ...APPLIED,
      notes: [
        { note: "end_kept", at: at(9) },
        { note: "by_hand_kept", at: { file: "styles.md", line: 6 } },
        {
          note: "attach_restored",
          at: at(5),
          was: "↳ comment #1 by Odo Pelt: Check the date.",
          wrote: "↳ comment #1 by Odo Pelt: Check the dates.",
        },
      ],
    };
    const r = z.safeParse(docSave.output, JSON.parse(JSON.stringify(noted)));
    expect(r.success ? [] : r.error.issues.map((i) => i.path.join("."))).toEqual([]);
    expect(r.data).toEqual(noted);
  });
});
