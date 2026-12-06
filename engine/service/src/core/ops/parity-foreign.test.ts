// Another author's pending change under an edit, a delete and a format: each is written in Word's
// form, the registry reads their change as theirs, whole, and ours as ours, and doc.review decides each author's
// part alone and together, in either order, to the same text.
import type { ApplyContext, DocState } from "@agentic-office/contracts";
import type { DocOp, RevisionKey, TurnStamp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkHonesty } from "../checks/honesty.ts";
import { checkPackage } from "../checks/package.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS, savePackage } from "../opc/index.ts";
import { revisionsOf, newRevisions } from "../revisions/registry/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applyOps } from "./apply.ts";
import { anchorOf, applied, context, mainXml, open, reopen, STAMP, texts } from "./ops.fixture.ts";

const PRIYA = 'w:author="Priya Raman" w:date="2026-11-02T10:31:00Z"';
const THEIRS = "rev:7" as RevisionKey;
const inserted = open({
  body: p(
    r("Report "),
    `<w:ins w:id="7" ${PRIYA}>${r("within 24 hours")}</w:ins>`,
    r(" each day."),
  ),
});
const deleted = open({
  body: p(
    r("Fees "),
    `<w:del w:id="7" ${PRIYA}><w:r><w:delText>will </w:delText></w:r></w:del>`,
    r("rise now."),
  ),
});

const REVIEWER: TurnStamp = { author: "Sam Ortiz", date: "2026-11-24T09:00:00Z" };
const reviewer: ApplyContext = {
  ...context("tracked", 50),
  stamp: REVIEWER,
  actor: { principal: "user-sam", kind: "person", author: REVIEWER.author },
};

/** doc.review of one revision by a later turn; a revision an earlier decision took is gone already. */
function review(s: DocState, key: RevisionKey, choice: "accept" | "reject"): DocState {
  if (!revisionsOf(s.doc).byKey.has(key)) return s;
  const out = applyOps(
    s,
    {
      base: 0 as never,
      ops: [{ op: "review_revisions", choice, select: { by: "keys", keys: [key] } }],
    },
    reviewer,
  );
  if (!out.ok) throw new Error(`review refused: ${JSON.stringify(out.reason)}`);
  return out.next;
}

const textOf = (s: DocState): string =>
  texts(s)
    .map((b) => b.text)
    .join(" | ");

/** doc.review of every change of theirs the document holds: once ours between the halves of their insertion is
 * accepted, the halves are two changes, one each side of our words, as Word reads them. */
const reviewTheirs = (s: DocState, choice: "accept" | "reject"): DocState =>
  revisionsOf(s.doc)
    .entries.filter((e) => e.author === "Priya Raman")
    .reduce((x, e) => review(x, e.key, choice), s);

/** Every pair of choices, theirs then ours and ours then theirs: one text each pair, whatever the order. */
function bothOrders(s: DocState, ours: readonly RevisionKey[]): void {
  for (const a of ["accept", "reject"] as const)
    for (const b of ["accept", "reject"] as const) {
      const theirsFirst = ours.reduce((x, k) => review(x, k, b), reviewTheirs(s, a));
      const oursFirst = reviewTheirs(
        ours.reduce((x, k) => review(x, k, b), s),
        a,
      );
      expect([a, b, textOf(oursFirst)]).toEqual([a, b, textOf(theirsFirst)]);
    }
}

interface Written {
  readonly after: DocState;
  readonly xml: string;
  readonly ours: RevisionKey[];
}

/** One call by the agent, then what the registry reads: their change unchanged and theirs, ours under our stamp. */
function written(base: DocState, op: DocOp, theirText: string): Written {
  const out = applied(base, [op]);
  const after = out.next;
  expect(verifyEffect(base, reopen(after), out.effect)).toEqual([]);
  const reg = revisionsOf(after.doc);
  const theirs = reg.byKey.get(THEIRS);
  expect([theirs?.author, theirs?.text, theirs?.shape]).toEqual(["Priya Raman", theirText, null]);
  const ours = newRevisions(base.doc, after.doc);
  expect(ours.length).toBeGreaterThan(0);
  for (const e of ours)
    expect([e.author, e.date, e.shape]).toEqual([STAMP.author, STAMP.date, null]);
  const accepted = decideRevisions(after, [THEIRS, ...ours.map((e) => e.key)], "accept");
  expect(accepted.ok && textOf(accepted.state)).toBe(textOf(after));
  // The turn's hard check: their change unchanged, ours rejected gives the base and accepted the text written.
  const declared = texts(after).map((b) => ({ anchor: b.anchor, text: b.text }));
  const honesty = checkHonesty(base, after, {
    mode: "tracked",
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared,
    parts: [],
    decisions: [],
    comments: [],
  });
  expect(honesty.statements).toEqual([]);
  const pkg = checkPackage(base, after, savePackage(after.doc), DEFAULT_LIMITS);
  expect(pkg.statements).toEqual([]);
  return { after, xml: mainXml(after), ours: ours.map((e) => e.key) };
}

const edit = (base: DocState, words: string, expect: string, replace: string): DocOp => ({
  op: "replace_text",
  anchor: anchorOf(base, words),
  expect,
  replace,
});
const bold = (base: DocState, words: string, expect: string): DocOp => ({
  op: "format_runs",
  anchor: anchorOf(base, words),
  expect,
  bold: true,
});
const INS = /<w:ins w:id="(\d+)" w:author="([^"]+)"/gu;
/** The authors of the insertions in document order, one entry per w:ins element. */
const insertions = (xml: string): string[] => [...xml.matchAll(INS)].map((m) => m[2] ?? "");
const A = "Priya Raman";
const B = STAMP.author;
/** The agent's name as a pattern: it holds parentheses. */
const OURS = B.replace(/[()]/gu, "\\$&");

describe("an edit inside another author's insertion: their insertion holds our deletion", () => {
  test.each([
    ["at its start", "within 24", "24", "within "],
    ["in its middle", "within 24 hours", "within hours", "24 "],
    ["at its end", "24 hours each", "24 each", "hours"],
  ])("deleting words %s nests our w:del in their w:ins", (_where, expect_, replace, gone) => {
    const w = written(inserted, edit(inserted, "Report", expect_, replace), "within 24 hours");
    expect(w.xml).toMatch(
      new RegExp(
        `<w:ins w:id="7" ${PRIYA}>(?:(?!</w:ins>).)*<w:del [^>]*w:author="${OURS}"[^>]*>(?:(?!</w:del>).)*<w:delText xml:space="preserve"> ?${gone}`,
        "u",
      ),
    );
    bothOrders(w.after, w.ours);
  });
});

describe("an insertion inside another author's insertion: ours between the halves of theirs", () => {
  test("in its middle, their w:ins is split in two, the second half under an id of its own, ours between", () => {
    const w = written(
      inserted,
      edit(inserted, "Report", "within 24", "within about 24"),
      "within 24 hours",
    );
    expect(insertions(w.xml)).toEqual([A, B, A]);
    const ids = [...w.xml.matchAll(INS)].map((m) => m[1]);
    expect([ids[0], new Set(ids).size]).toEqual(["7", 3]);
    bothOrders(w.after, w.ours);
  });

  test.each([
    ["at its start", "within", "well within"],
    ["at its end", "24 hours", "24 hours or so"],
  ])("%s, ours goes beside theirs, never inside it", (where, expect_, replace) => {
    const w = written(inserted, edit(inserted, "Report", expect_, replace), "within 24 hours");
    expect(insertions(w.xml)).toEqual(where === "at its start" ? [B, A] : [A, B]);
    bothOrders(w.after, w.ours);
  });
});

describe("a format of another author's inserted words: our w:rPrChange on their runs", () => {
  test.each([
    ["at its start", "within"],
    ["in its middle", "24"],
    ["at its end", "hours"],
  ])("bold %s writes our format change inside their insertion", (_where, words) => {
    const w = written(inserted, bold(inserted, "Report", words), "within 24 hours");
    expect(w.xml).toMatch(
      new RegExp(
        `<w:ins w:id="7" ${PRIYA}>(?:(?!</w:ins>).)*<w:b/><w:rPrChange [^>]*w:author="${OURS}"`,
        "u",
      ),
    );
    bothOrders(w.after, w.ours);
  });
});

describe("beside another author's deletion: theirs stays theirs", () => {
  test("a replacement across it deletes the words on both sides and leaves their deletion as it was", () => {
    const w = written(deleted, edit(deleted, "Fees", "Fees rise", "Rates go"), "will ");
    expect(w.xml).toContain(
      `<w:del w:id="7" ${PRIYA}><w:r><w:delText>will </w:delText></w:r></w:del>`,
    );
    expect(texts(w.after)[0]?.text).toBe("Rates go now.");
    bothOrders(w.after, w.ours);
  });

  test("an insertion where it sits goes beside it", () => {
    const w = written(deleted, edit(deleted, "Fees", "Fees rise", "Fees may rise"), "will ");
    expect(w.xml).toContain(
      `<w:del w:id="7" ${PRIYA}><w:r><w:delText>will </w:delText></w:r></w:del>`,
    );
    bothOrders(w.after, w.ours);
  });

  test("a format across it formats the words on both sides", () => {
    const w = written(deleted, bold(deleted, "Fees", "Fees rise"), "will ");
    expect(w.xml).toContain(
      `<w:del w:id="7" ${PRIYA}><w:r><w:delText>will </w:delText></w:r></w:del>`,
    );
    expect(w.xml.match(/<w:rPrChange /gu)?.length).toBe(2);
    bothOrders(w.after, w.ours);
  });
});

describe("their insertion split around ours is one change of theirs, each half with its own id", () => {
  test("every w:id is unique, the registry and the line show one change of theirs, and a review of it takes both halves", () => {
    const w = written(
      inserted,
      edit(inserted, "Report", "within 24 hours", "within 48 hours"),
      "within 24 hours",
    );
    expect(insertions(w.xml)).toEqual([A, B, A]);
    const ids = [...w.xml.matchAll(/ w:id="(\d+)"/gu)].map((m) => m[1]);
    expect(ids.length).toBe(new Set(ids).size);
    const reg = revisionsOf(w.after.doc);
    const theirs = reg.entries.filter((e) => e.author === A);
    expect(theirs.map((e) => [e.key, e.elements.length, e.text])).toEqual([
      [THEIRS, 2, "within 24 hours"],
    ]);
    expect(texts(w.after)[0]?.pending.map((p) => [p.key, p.author, p.kind])).toEqual([
      [THEIRS, A, "insertion"],
      [expect.any(String), B, "deletion"],
      [expect.any(String), B, "insertion"],
    ]);
    const accepted = review(w.after, THEIRS, "accept");
    expect(mainXml(accepted)).not.toContain(A);
    const rejected = review(w.after, THEIRS, "reject");
    expect([mainXml(rejected).includes(A), textOf(rejected)]).toEqual([
      false,
      "Report 48 each day.",
    ]);
  });
});
