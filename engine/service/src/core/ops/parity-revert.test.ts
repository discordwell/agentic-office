// doc.revert of each write made in Word's form gives back the bytes before it, a tracked join, a note reference
// deleted and a comment taken with its paragraph among them: reverting is replaying the proposal without the write,
// so the package is as it was.
import type { ApplyContext, DocState, ProposalEntry } from "@agentic-office/contracts";
import type { CallId, DocOp, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import {
  anchorIn,
  ctxOf,
  OPEN_POLICY,
  openStories,
  storiesDocx,
} from "../comments/stories.fixture.ts";
import { savePackage } from "../opc/index.ts";
import { replay } from "../replay/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { PARAGRAPH_BREAK } from "./diff.ts";
import { anchorOf, context, open } from "./ops.fixture.ts";

const TALIA = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';
const theirs = `<w:ins w:id="7" ${TALIA}>${r("within 24 hours")}</w:ins>`;
const bytes = (s: DocState): string => Buffer.from(savePackage(s.doc)).toString("base64");
const entry = (op: number, source: DocOp, state: ProposalEntry["state"]): ProposalEntry => ({
  op: op as OpId,
  call: `call-${op}` as CallId,
  source,
  state,
  revisions: [],
});

/** The proposal replayed with the first ops live, then with the last live too, then with it reverted. */
function reverts(base: DocState, ops: readonly DocOp[], ctx: ApplyContext): string[] {
  const kept = ops.slice(0, -1).map((op, k) => entry(k + 1, op, "live"));
  const last = ops.at(-1);
  if (last === undefined) throw new Error("no write");
  const before = replay(base, kept, ctx);
  const live = replay(base, [...kept, entry(ops.length, last, "live")], ctx);
  const reverted = replay(base, [...kept, entry(ops.length, last, "reverted")], ctx);
  if (!before.ok || !live.ok || !reverted.ok) throw new Error("a replay was refused");
  return [bytes(before.state), bytes(live.state), bytes(reverted.state)];
}

/** The write changed the bytes, and reverting it gave the bytes before it back. */
function same([before, live, reverted]: string[]): [boolean, boolean] {
  return [live === before, reverted === before];
}

const report = open({ body: p(r("Report "), theirs, r(" each day.")) + p(r("Next.")) });
const at = (s: DocState, words: string) => anchorOf(s, words);
const edit = (s: DocState, words: string, expect: string, replace: string): DocOp => ({
  op: "replace_text",
  anchor: at(s, words),
  expect,
  replace,
});
const field = `<w:fldSimple w:instr=" NUMPAGES ">${r("2")}</w:fldSimple>`;
const picture =
  '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="Map"/></wp:inline></w:drawing></w:r>';
const atoms = open({ body: p(r("See "), picture, r(" here.")) + p(r("Pages: "), field, r(".")) });
const split = open({ body: p(r("First part. Second part.")) + p(r("Next.")) });
const plain = open({ body: p(r("The fee is due.")) + p(r("Next.")) });
const tracked = context("tracked");

const WRITES: readonly (readonly [string, () => DocOp[]])[] = [
  [
    "their change: a deletion inside their insertion",
    () => [edit(report, "Report", "within 24", "24")],
  ],
  [
    "their change: an insertion between the halves of theirs",
    () => [edit(report, "Report", "within 24", "within about 24")],
  ],
  [
    "their change: a format of their inserted words",
    () => [{ op: "format_runs", anchor: at(report, "Report"), expect: "24", bold: true }],
  ],
  [
    "their change: a paragraph holding their insertion, deleted",
    () => [
      {
        op: "delete_blocks",
        targets: [{ anchor: at(report, "Report"), expect: "Report" }],
      },
    ],
  ],
  [
    "an atom: a picture left out",
    () => [edit(atoms, "See", 'See ⟦picture "Map", alt text absent⟧ here', "See here")],
  ],
  [
    "an atom: a paragraph holding a simple field, deleted",
    () => [
      {
        op: "delete_blocks",
        targets: [{ anchor: at(atoms, "Pages"), expect: "Pages" }],
      },
    ],
  ],
  [
    "a break: a split",
    () => [edit(split, "First", "part. Second", `part.${PARAGRAPH_BREAK}Second`)],
  ],
  [
    "the turn's own words cut",
    () => [
      edit(plain, "The fee", "fee is", "fee surely is"),
      edit(plain, "The fee", "surely is", "is"),
    ],
  ],
];

describe("doc.revert of a write in Word's form", () => {
  test.each(WRITES)("%s gives back the bytes before it", (name, ops) => {
    const base = name.startsWith("their change")
      ? report
      : name.startsWith("an atom")
        ? atoms
        : name.startsWith("a break")
          ? split
          : plain;
    expect(same(reverts(base, ops(), tracked))).toEqual([false, true]);
  });

  const thread = openStories(
    storiesDocx({ thread: true, body: p(r("Report "), theirs, r(" each day.")) }),
  );
  test("a paragraph holding a comment, deleted, gives back the bytes before it", () => {
    const anchor = anchorIn(thread, "body", "Clinics shall report");
    const op: DocOp = { op: "delete_blocks", targets: [{ anchor, expect: "Clinics" }] };
    expect(same(reverts(thread, [op], ctxOf("tracked", OPEN_POLICY)))).toEqual([false, true]);
  });

  const joined = open({ body: p(r("First part.")) + p(r("Second part.")) + p(r("Next.")) });
  const noted = open({
    body: p(r("See "), '<w:r><w:footnoteReference w:id="1"/></w:r>', r(" here.")) + p(r("Next.")),
    footnotes: `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${r(" The note.")}</w:p></w:footnote>`,
  });
  const LATER: readonly (readonly [string, DocState, DocOp])[] = [
    [
      "a break: a join",
      joined,
      edit(joined, "First", `part.${PARAGRAPH_BREAK}Second`, "part. Second"),
    ],
    [
      "an atom: a footnote reference left out",
      noted,
      edit(noted, "See", "See ⟦fn 1⟧ here", "See here"),
    ],
  ];
  test.each(LATER)("%s gives back the bytes before it", (_name, base, op) => {
    expect(same(reverts(base, [op], tracked))).toEqual([false, true]);
  });

  test("in direct mode, a paragraph deleted with the comment on it gives back the bytes before it", () => {
    const anchor = anchorIn(thread, "body", "Clinics shall report");
    const op: DocOp = { op: "delete_blocks", targets: [{ anchor, expect: "Clinics" }] };
    expect(same(reverts(thread, [op], ctxOf("direct", OPEN_POLICY)))).toEqual([false, true]);
  });

  test("a comment inside their insertion gives back the bytes before it", () => {
    const anchor = anchorIn(thread, "body", "Report");
    const op: DocOp = { op: "add_comment", anchor, expect: "24 hours each", text: "Why?" };
    expect(same(reverts(thread, [op], ctxOf("tracked", OPEN_POLICY)))).toEqual([false, true]);
  });
});
