// The operations on packages written by hand, in shapes the generator does not write: what a write lands as in each
// mode, what a review of it gives back, and that the guard finds nothing to object to in a correct write.
import { anchorWithCheck, type DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { pick, random } from "../wml/seeded.fixture.ts";
import { anchorOf, apply, applied, mainXml, open, reopen, texts } from "./ops.fixture.ts";

const body = (...paragraphs: string[]): string => paragraphs.join("");
const words = (state: Parameters<typeof texts>[0]): string[] => texts(state).map((b) => b.text);

const OLD_WORDS = ["fennel", "wicker", "marlin", "tundra", "basalt", "nimbus", "garnet", "pewter"];
const NEW_WORDS = ["lichen", "thistle", "quartz", "falcon", "ochre", "maple", "40"];
const LOOKS = ["", "<w:b/>", '<w:color w:val="7A3E9D"/>'];
const SEEDS = 120;

/**
 * Seed `seed`'s paragraph, in one run or cut anywhere, inside a word too, into up to three runs of one look, and its
 * edit: two or three changed words, each one or two kept words after the one before.
 */
function drawnEdit(seed: number) {
  const rnd = random(seed);
  const words = Array.from({ length: 6 + Math.floor(rnd() * 5) }, () => pick(rnd, OLD_WORDS));
  const text = `${words.join(" ")}.`;
  const look = pick(rnd, LOOKS);
  const cuts = Array.from(
    { length: Math.floor(rnd() * 3) },
    () => 1 + Math.floor(rnd() * (text.length - 1)),
  );
  const at = [0, ...new Set(cuts.sort((a, b) => a - b)), text.length];
  const runs = at.slice(1).map((to, k) => r(text.slice(at[k] ?? 0, to), look));
  const want = 2 + Math.floor(rnd() * 2);
  const changed = [...words];
  let changes = 0;
  for (let w = Math.floor(rnd() * 3); changes < want && w < words.length; changes++) {
    changed[w] = pick(rnd, NEW_WORDS);
    w += 2 + Math.floor(rnd() * 2);
  }
  return { runs, text, replace: `${changed.join(" ")}.`, changes };
}

describe("replace_text", () => {
  test("only the words that differ become a deletion and an insertion, with ids above every id in the package", () => {
    const base = open({
      body: body(
        p(r("The hearing is on Monday, March 3, at the hall.")),
        p('<w:bookmarkStart w:id="41" w:name="Mark"/>', r("Second."), '<w:bookmarkEnd w:id="41"/>'),
      ),
    });
    const anchor = anchorOf(base, "hearing");
    const op: DocOp = {
      op: "replace_text",
      anchor,
      expect: "on Monday, March 3, at",
      replace: "on Tuesday, March 4, at",
    };
    const out = applied(base, [op]);
    expect(out.effect.changed.map((c) => c.after)).toEqual([
      "The hearing is on Tuesday, March 4, at the hall.",
    ]);
    expect(words(out.next)).toEqual([
      "The hearing is on Tuesday, March 4, at the hall.",
      "Second.",
    ]);
    const xml = mainXml(out.next);
    expect([...xml.matchAll(/<w:delText[^>]*>([^<]*)</g)].map((m) => m[1])).toEqual([
      "Monday",
      "3",
    ]);
    expect([...xml.matchAll(/<w:ins [^>]*><w:r><w:t[^>]*>([^<]*)</g)].map((m) => m[1])).toEqual([
      "Tuesday",
      "4",
    ]);
    const ids = out.effect.revisions.map((k) => Number(k.slice(4)));
    expect(ids.length).toBeGreaterThan(0);
    expect(ids.filter((id) => !(id > 41))).toEqual([]);
    expect(words(rejectRevisions(out.next, out.effect.revisions))).toEqual(words(base));
    expect(words(acceptRevisions(out.next, out.effect.revisions))).toEqual(words(out.next));
    expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
  });

  test("look-alikes fold, and the words the edit keeps keep the document's own characters", () => {
    const base = open({ body: p(r("The “annual” fee isn’t due yet.")) });
    const anchor = anchorOf(base, "annual");
    const out = applied(base, [
      {
        op: "replace_text",
        anchor,
        expect: `"annual" fee isn't due yet`,
        replace: `"annual" charge isn't due yet`,
      },
    ]);
    expect(words(out.next)).toEqual(["The “annual” charge isn’t due yet."]);
    expect(out.notes).toContainEqual({
      note: "folded",
      count: 4,
      kinds: ["quote", "apostrophe", "space"],
    });
  });

  test("direct mode writes the accepted text and no revision, as tracked mode accepted does", () => {
    const base = open({
      body: body(p(r("Fees are "), r("$4.95", "<w:b/>"), r(" a month.")), p(r("Next."))),
    });
    const anchor = anchorOf(base, "Fees");
    const op: DocOp = { op: "replace_text", anchor, expect: "$4.95", replace: "$5.40" };
    const direct = applied(base, [op], "direct");
    const tracked = applied(base, [op], "tracked");
    expect(words(direct.next)).toEqual(["Fees are $5.40 a month.", "Next."]);
    expect(mainXml(direct.next)).not.toMatch(/<w:(ins|del) /);
    expect(mainXml(direct.next)).toBe(
      mainXml(acceptRevisions(tracked.next, tracked.effect.revisions)),
    );
    expect(mainXml(direct.next)).toContain(
      '<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">$5.40</w:t>',
    );
  });

  test("direct mode writes tracked mode's bytes accepted where changes are one or two kept words apart, in one run or across runs of one look", () => {
    const differ: string[] = [];
    let apart = 0;
    for (let seed = 0; seed < SEEDS; seed++) {
      const { runs, text, replace, changes } = drawnEdit(seed);
      const base = open({ body: body(p(...runs), p(r("Next."))) });
      const op: DocOp = { op: "replace_text", anchor: anchorOf(base, text), expect: text, replace };
      const tracked = applied(base, [op]);
      const accepted = mainXml(acceptRevisions(tracked.next, tracked.effect.revisions));
      if (mainXml(applied(base, [op], "direct").next) !== accepted)
        differ.push(`seed ${seed}: ${runs.join("")} to ${replace}`);
      if ((mainXml(tracked.next).match(/<w:ins /gu) ?? []).length === changes) apart++;
    }
    expect(differ).toEqual([]);
    // Each changed word is its own insertion: the kept words between them keep them apart.
    expect(apart).toBe(SEEDS);
  });

  test("a rewritten sentence is one deletion and one insertion, and direct mode writes tracked mode's bytes accepted", () => {
    const before =
      "Guests may park two cars in the north yard after six on weekdays, if they leave the gate open and tell the porter at the lodge.";
    const after = "No one may stay overnight without a pass from the office.";
    const base = open({ body: body(p(r(before)), p(r("Next."))) });
    const op: DocOp = {
      op: "replace_text",
      anchor: anchorOf(base, "Guests"),
      expect: before,
      replace: after,
    };
    const tracked = applied(base, [op]);
    const xml = mainXml(tracked.next);
    const accepted = mainXml(acceptRevisions(tracked.next, tracked.effect.revisions));
    expect({
      deletions: (xml.match(/<w:del /gu) ?? []).length,
      insertions: (xml.match(/<w:ins /gu) ?? []).length,
      direct: mainXml(applied(base, [op], "direct").next) === accepted,
    }).toEqual({ deletions: 1, insertions: 1, direct: true });
  });

  test("text inside a hyperlink and across split runs is replaced in place", () => {
    const link = `<w:hyperlink r:id="rLink"><w:r><w:t>county portal</w:t></w:r></w:hyperlink>`;
    const base = open({
      body: body(p(r("Use the "), link, r(" on Tues"), r("day.")), p(r("End."))),
    });
    const anchor = anchorOf(base, "portal");
    const out = applied(base, [
      { op: "replace_text", anchor, expect: "portal", replace: "website" },
      { op: "replace_text", anchor, expect: "Tuesday.", replace: "Wednesday." },
    ]);
    expect(words(out.next)[0]).toBe("Use the county website on Wednesday.");
    expect(mainXml(out.next)).toMatch(/<w:hyperlink[^>]*>.*website.*<\/w:hyperlink>/);
    expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
  });
});

describe("insert_blocks and delete_blocks", () => {
  test("new paragraphs take the like block's properties, and a deleted one goes from the accepted view", () => {
    const heading = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${r("Fees")}</w:p>`;
    const base = open({ body: body(heading, p(r("First.")), p(r("Second.")), p(r("Third."))) });
    const out = applied(base, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: anchorOf(base, "First"),
        blocks: [{ text: "New one⇥tabbed" }, { text: "New two" }],
      },
      {
        op: "insert_blocks",
        where: "before",
        anchor: anchorOf(base, "Fees"),
        blocks: [{ text: "Lead", like: anchorOf(base, "Third") }],
      },
      { op: "delete_blocks", targets: [{ anchor: anchorOf(base, "Second"), expect: "Second" }] },
    ]);
    expect(words(out.next)).toEqual([
      "Lead",
      "Fees",
      "First.",
      "New one⇥tabbed",
      "New two",
      "Third.",
    ]);
    expect(out.effect.inserted.map((i) => i.text)).toEqual(["New one⇥tabbed", "New two", "Lead"]);
    expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
    const rejected = rejectRevisions(out.next, out.effect.revisions);
    expect(words(rejected)).toEqual(words(base));
    const accepted = acceptRevisions(out.next, out.effect.revisions);
    expect(words(accepted)).toEqual(words(out.next));
    expect(texts(accepted).map((b) => b.anchor)).toEqual(texts(out.next).map((b) => b.anchor));
  });

  test("a rejected deletion brings its block back under a new anchor, and the others keep theirs", () => {
    const base = open({ body: body(p(r("One.")), p(r("Two.")), p(r("Three."))) });
    const out = applied(base, [
      { op: "delete_blocks", targets: [{ anchor: anchorOf(base, "Two"), expect: "Two" }] },
    ]);
    const back = rejectRevisions(out.next, out.effect.revisions);
    const [one, two, three] = texts(back).map((b) => b.anchor);
    expect(words(back)).toEqual(["One.", "Two.", "Three."]);
    expect([one, three]).toEqual([anchorOf(base, "One"), anchorOf(base, "Three")]);
    expect(two).not.toBe(anchorOf(base, "Two"));
  });
});

describe("refusals", () => {
  const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r("4")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const foreign = `<w:ins w:id="7" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z">${r("the first ")}</w:ins>`;
  const cell = (text: string): string => `<w:tc>${p(r(text))}</w:tc>`;
  const table = `<w:tbl><w:tr>${cell("Cell one")}${cell("Cell two")}</w:tr></w:tbl>`;
  const control = `<w:sdt><w:sdtContent>${r("Mara Holtby")}</w:sdtContent></w:sdt>`;
  const simple = `<w:fldSimple w:instr=" NUMPAGES ">${r("2")}</w:fldSimple>`;
  const base = open({
    body: body(
      p(r("Fee is $4.95 and late fee is $4.95.")),
      p(r("See page "), field, r(" now.")),
      p(r("Applicant: "), control, r(".")),
      p(r("Pages: "), simple, r(".")),
      p(r("The hearing is on "), foreign, r("Monday.")),
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${r("Part A")}</w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${r("Part B")}</w:p>`,
      table,
      p(r("Last.")),
    ),
  });
  const a = (text: string) => anchorOf(base, text);
  const cases: { readonly name: string; readonly ops: DocOp[]; readonly code: string }[] = [
    {
      name: "a missing expect",
      ops: [{ op: "replace_text", anchor: a("Fee is"), expect: "$5.95", replace: "$6" }],
      code: "expected_text_mismatch",
    },
    {
      name: "two matches",
      ops: [{ op: "replace_text", anchor: a("Fee is"), expect: "$4.95", replace: "$6" }],
      code: "ambiguous_occurrence",
    },
    {
      name: "the same text",
      ops: [{ op: "replace_text", anchor: a("Fee is"), expect: "Fee is", replace: "Fee is" }],
      code: "no_change",
    },
    {
      name: "an atom added",
      ops: [
        {
          op: "replace_text",
          anchor: a("See page"),
          expect: "page",
          replace: 'page ⟦field PAGE: "4"⟧',
        },
      ],
      code: "would_drop_atom",
    },
    {
      name: "an edit that ends inside an atom",
      ops: [
        {
          op: "replace_text",
          anchor: a("See page"),
          expect: "page ⟦field PAGE",
          replace: "page",
        },
      ],
      code: "would_drop_atom",
    },
    {
      name: "an anchor in the text",
      ops: [
        { op: "replace_text", anchor: a("Fee is"), expect: "Fee is", replace: "Fee {k3f9am} is" },
      ],
      code: "markup_in_text",
    },
    {
      name: "two edits of one span",
      ops: [
        { op: "replace_text", anchor: a("Last"), expect: "Last", replace: "Final" },
        { op: "replace_text", anchor: a("Last"), expect: "Last.", replace: "End." },
      ],
      code: "batch_overlap",
    },
    { name: "a revert in a batch", ops: [{ op: "revert_ops", ops: [] }], code: "invalid_input" },
    { name: "no operation", ops: [], code: "no_change" },
  ];
  test.each(cases)("$name is refused with $code", ({ ops, code }) => {
    const out = apply(base, ops);
    expect(out.ok ? "applied" : out.reason.code).toBe(code);
  });

  test("a block before a cell's first paragraph goes first into that cell", () => {
    const out = applied(base, [
      { op: "insert_blocks", where: "before", anchor: a("Cell two"), blocks: [{ text: "x" }] },
    ]);
    const now = texts(out.next);
    const at = now.findIndex((b) => b.text === "x");
    expect(now[at + 1]?.text).toBe("Cell two");
    expect(now[at]?.inCell).toEqual(now[at + 1]?.inCell);
    expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
  });

  test("a mistyped anchor names the live one it is a typo of, and a missed delete names the block holding the text", () => {
    const real = a("Part A");
    const typed = anchorWithCheck(`${real.slice(0, 4)}${real[4] === "a" ? "b" : "a"}`);
    const typo = apply(base, [{ op: "replace_text", anchor: typed, expect: "A", replace: "C" }]);
    expect(!typo.ok && typo.reason.code === "anchor_not_found" && typo.reason.candidates).toEqual([
      { anchor: real, text: "Part A", why: "typo" },
    ]);
    const missed = apply(base, [
      { op: "delete_blocks", targets: [{ anchor: a("Part A"), expect: "Part B" }] },
    ]);
    expect(
      !missed.ok && missed.reason.code === "expected_text_mismatch" && missed.reason.elsewhere,
    ).toEqual([{ anchor: a("Part B"), text: "Part B", why: "contains" }]);
  });
});
