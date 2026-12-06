// redline on versions written by hand: accepting what it wrote gives the later version's text in every story,
// rejecting it gives the earlier one's, and it is a valid package that changes only what differs.
import type { DocState, Redline } from "@agentic-office/contracts";
import type { RevisionKey, TurnStamp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkPackage, checkRoundTrip } from "../checks/index.ts";
import { DEFAULT_LIMITS, packageParts, partBytes, savePackage } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { newRevisions } from "../revisions/registry/index.ts";
import { acceptRevisions, maxPackageId, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { elementRange } from "../xml/index.ts";
import { body, lines, listOf, para, versions } from "./compare.fixture.ts";
import { redline } from "./redline.ts";

const STAMP: TurnStamp = { author: "Dana Okafor", date: "2026-11-21T08:00:00Z" };
const H = "Section 4. Reporting deadlines";
const P1 = "Clinics shall report Class A conditions within 24 hours.";
const P2 = "Laboratories shall report positive results by the next business day.";
const P3 = "Schools shall report clusters of three or more cases each week.";
const T = "Questions go to the duty officer at the county office.";
const FOREIGN = `<w:ins w:id="7" w:author="Priya Raman" w:date="2026-11-02T10:31:00Z">${r("the first ")}</w:ins>`;

function written(a: DocState, b: DocState): Redline {
  const out = redline(a, b, STAMP);
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.refusal)}`);
  return out.redline;
}

/** Each story's text blocks, every pending change accepted. */
function texts(s: DocState): Record<string, string[]> {
  return Object.fromEntries(
    viewOf(s.doc).stories.map((st) => [
      st.scope,
      st.blocks.flatMap((x) => (x.body.k === "text" ? [x.body.text] : [])),
    ]),
  );
}

const review = (s: DocState, keys: readonly RevisionKey[], how: "accept" | "reject"): DocState =>
  how === "accept" ? acceptRevisions(s, keys) : rejectRevisions(s, keys);

/** The XML of the block an anchor names. */
function blockXml(s: DocState, text: string): string {
  const view = viewOf(s.doc);
  for (const [k, st] of view.stories.entries())
    for (const x of st.blocks)
      if (x.body.k === "text" && x.body.text === text && x.source.k === "p") {
        const n = view.wdoc.stories[k]?.named;
        const range = n === undefined ? null : elementRange(n.t, x.source.para.at);
        return range === null || n === undefined ? "" : n.t.source.slice(range.from, range.to);
      }
  return "";
}

const PAIRS: { readonly name: string; readonly before: string; readonly after: string }[] = [
  {
    name: "an edit in place",
    before: body([H, P1, P2, T]),
    after: body([H, P1.replace("24", "12"), P2, T]),
  },
  { name: "a deletion", before: body([H, P1, P2, T]), after: body([H, P1, T]) },
  { name: "an insertion", before: body([H, P1, T]), after: body([H, P1, P3, T]) },
  {
    name: "a rewrite",
    before: body([H, "Fees fall due each March.", T]),
    after: body([H, "Meetings occur on Tuesdays.", T]),
  },
  {
    name: "insertions at the start and the end",
    before: body([H, P1]),
    after: body([P3, H, P1, P2]),
  },
  {
    name: "a tab and a line break",
    before: body([H, P1, T]),
    after: [
      para(H),
      p(
        r("Clinics shall report"),
        "<w:r><w:tab/></w:r>",
        r("Class A"),
        "<w:r><w:br/></w:r>",
        r("within 12 hours."),
      ),
      para(T),
    ].join(""),
  },
  {
    name: "a change beside another author's pending insertion, which stays",
    before: [para(H), p(r("The hearing is on "), FOREIGN, r("Monday.")), para(P1)].join(""),
    after: [para(H), p(r("The hearing is on "), FOREIGN, r("Monday.")), para(P2)].join(""),
  },
  {
    name: "a cell's paragraph replaced",
    before: `${para(H)}<w:tbl><w:tr><w:tc>${para("Fee")}</w:tc><w:tc>${para("$4.95")}</w:tc></w:tr></w:tbl>${para(T)}`,
    after: `${para(H)}<w:tbl><w:tr><w:tc>${para("Fee")}</w:tc><w:tc>${para("Waived for veterans")}</w:tc></w:tr></w:tbl>${para(T)}`,
  },
];

describe("an honest redline", () => {
  test.each(PAIRS)(
    "$name: accepting gives the later text, rejecting the earlier",
    ({ before, after }) => {
      const { a, b } = versions(before, after);
      const out = written(a, b);
      expect(out.revisions.length).toBeGreaterThan(0);
      expect(texts(review(out.state, out.revisions, "accept"))).toEqual(texts(b));
      expect(texts(review(out.state, out.revisions, "reject"))).toEqual(texts(a));
    },
  );

  test.each(PAIRS)(
    "$name: a valid package with only new revisions under the stamp, above every id",
    ({ before, after }) => {
      const { a, b } = versions(before, after);
      const out = written(a, b);
      const bytes = savePackage(out.state.doc);
      expect(checkPackage(a, out.state, bytes, DEFAULT_LIMITS).state).toBe("pass");
      expect(checkRoundTrip(out.state, bytes, DEFAULT_LIMITS).state).toBe("pass");
      const fresh = newRevisions(a.doc, out.state.doc);
      expect(fresh.map((x) => x.key).sort()).toEqual([...out.revisions].sort());
      for (const x of fresh) {
        expect([x.author, x.date]).toEqual([STAMP.author, STAMP.date]);
        expect(Number(x.key.slice(4))).toBeGreaterThan(maxPackageId(a.doc));
      }
    },
  );

  test("only the parts that hold a difference change, and an unchanged block keeps its bytes", () => {
    const { a, b } = versions(body([H, P1, P2, T]), body([H, P1, P2.replace("next", "first"), T]));
    const out = written(a, b);
    const changed = packageParts(a.doc).filter((x) => {
      const [u, v] = [partBytes(a.doc, x.name), partBytes(out.state.doc, x.name)];
      return u?.ok !== true || v?.ok !== true || u.bytes.join() !== v.bytes.join();
    });
    expect(changed.map((x) => x.name)).toEqual(["/word/document.xml"]);
    for (const kept of [H, P1, T]) expect(blockXml(out.state, kept)).toBe(blockXml(a, kept));
  });

  test("no difference writes nothing and returns the earlier version", () => {
    const { a, b } = versions(body([H, P1]), body([H, P1]));
    const out = written(a, b);
    expect([out.revisions, out.state]).toEqual([[], a]);
  });
});

describe("another author's pending change", () => {
  const theirs = [para(H), p(r("The hearing is on "), FOREIGN, r("Monday.")), para(T)].join("");
  const edited = [
    para(H),
    p(r("The hearing is on "), FOREIGN.replace("the first ", "the last "), r("Monday.")),
    para(T),
  ].join("");

  test("a difference inside it is refused, and compareDocs still lists it", () => {
    const { a, b } = versions(theirs, edited);
    const out = redline(a, b, STAMP);
    expect(out.ok ? null : out.refusal.code).toBe("overlaps_foreign_revision");
    expect(lines(listOf(a, b))).toEqual([
      'changed "The hearing is on the first Monday." → "The hearing is on the last Monday."',
    ]);
  });

  test("deleting the block that holds it is refused", () => {
    const { a, b } = versions(theirs, body([H, T]));
    const out = redline(a, b, STAMP);
    expect(out.ok ? null : out.refusal.code).toBe("overlaps_foreign_revision");
  });
});
