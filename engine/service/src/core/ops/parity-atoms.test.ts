// Each atom kind, deleted alone by a replacement that leaves it out and with its paragraph by a delete, each in
// Word's form: its runs inside a w:del, an inline control or an equation whole inside one, a simple field as the
// complex field it stands for. Reject brings each back as it was; Accept takes it. A footnote reference's note leaves
// the line with it, as Accept takes the note. A container's last paragraph that holds one is emptied, as any last
// paragraph is, the atom marked deleted. A control left out of a line in direct mode is declared gone by the line.
import type { DocState, OpEffect } from "@agentic-office/contracts";
import type { AnchorId, ChangeMode, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { byAnchor, checkDraft, differences, shownStories } from "../checks/index.ts";
import { checkHonesty } from "../checks/honesty.ts";
import { DEFAULT_LIMITS, packagePart } from "../opc/index.ts";
import { newRevisions } from "../revisions/registry/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { apply, applied, mainXml, open, reopen, STAMP, texts } from "./ops.fixture.ts";
import { verifyEffect } from "../guard/index.ts";

const fldChar = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const NOTE =
  '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> The note.</w:t></w:r></w:p></w:footnote>';

/** Each kind, as Word writes it, and the element whose presence shows it is still there. */
const ATOMS: readonly (readonly [string, string, string])[] = [
  [
    "a picture",
    '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="Map" descr="A map"/></wp:inline></w:drawing></w:r>',
    "<w:drawing>",
  ],
  ["a page break", '<w:r><w:br w:type="page"/></w:r>', 'w:type="page"'],
  ["a footnote reference", '<w:r><w:footnoteReference w:id="1"/></w:r>', "<w:footnoteReference"],
  [
    "a complex field",
    `${fldChar("begin")}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${fldChar("separate")}${r("4")}${fldChar("end")}`,
    "PAGE",
  ],
  ["a simple field", `<w:fldSimple w:instr=" NUMPAGES ">${r("2")}</w:fldSimple>`, "NUMPAGES"],
  [
    "an inline control",
    `<w:sdt><w:sdtContent>${r("Mara Holtby")}</w:sdtContent></w:sdt>`,
    "<w:sdt>",
  ],
  ["a symbol", '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>', "<w:sym "],
  [
    "an equation",
    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a = 2</m:t></m:r></m:oMath>',
    "<m:oMath",
  ],
  [
    "hidden text",
    "<w:r><w:rPr><w:vanish/></w:rPr><w:t>for staff only</w:t></w:r>",
    "for staff only",
  ],
];

const docOf = (atom: string): DocState =>
  open({ body: p(r("Before "), atom, r(" after.")) + p(r("Other.")), footnotes: NOTE });

const words = (s: DocState): string[] => texts(s).map((b) => b.text);

/** The turn's revisions decided one way, as a person's Accept All or Reject All of them. */
function decided(base: DocState, after: DocState, choice: "accept" | "reject"): DocState {
  const keys = newRevisions(base.doc, after.doc).map((e) => e.key);
  expect(newRevisions(base.doc, after.doc).every((e) => e.shape === null)).toBe(true);
  const d = decideRevisions(after, keys, choice);
  if (!d.ok) throw new Error(`${choice} refused: ${d.shape}`);
  return d.state;
}

const notes = (s: DocState): string => packagePart(s.doc, "/word/footnotes.xml")?.xml?.text ?? "";

/** The hard checks of a draft, with what the receipts declare as the session declares it: each block that differs. */
function hardChecks(base: DocState, draft: DocState, parts: OpEffect["parts"], mode: ChangeMode) {
  const declared = differences(
    byAnchor(shownStories(base) ?? []),
    byAnchor(shownStories(draft) ?? []),
  ).map((d) => ({ anchor: d.anchor, text: d.after?.text ?? null }));
  const ctx = { mode, stamp: STAMP, limits: DEFAULT_LIMITS, declared, parts, decisions: [] };
  return checkDraft(base, draft, [], { ...ctx, comments: [] }).flatMap((c) => c.statements);
}

/** The atom's document, the replacement that leaves it out, and the delete of its paragraph. */
function writesOf(atom: string): { base: DocState; ops: DocOp[]; anchor: AnchorId } {
  const base = docOf(atom);
  const [line] = words(base);
  const token = line?.slice("Before ".length, line.length - " after.".length) ?? "";
  const anchor = texts(base)[0]?.anchor ?? ("" as AnchorId);
  const alone: DocOp = {
    op: "replace_text",
    anchor,
    expect: `Before ${token} after`,
    replace: "Before after",
  };
  const paragraph: DocOp = { op: "delete_blocks", targets: [{ anchor, expect: "Before" }] };
  return { base, anchor, ops: [alone, paragraph] };
}

const NOTE_REF = "<w:footnoteReference";

describe("an atom left out or deleted with its paragraph", () => {
  test.each(["tracked", "direct"] as const)(
    "a footnote reference deleted both ways, %s: its note leaves the line, Reject brings it back, Accept takes it",
    (mode) => {
      const { base, ops } = writesOf(ATOMS.find((a) => a[2] === NOTE_REF)?.[1] ?? "");
      for (const op of ops) {
        const out = applied(base, [op], mode);
        expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
        expect(hardChecks(base, out.next, out.effect.parts, mode)).toEqual([]);
        expect(texts(out.next, "fn")).toEqual([]);
        const after = mode === "tracked" ? decided(base, out.next, "accept") : out.next;
        expect(mainXml(after)).not.toContain(NOTE_REF);
        expect(notes(after)).not.toContain("The note.");
        if (mode === "direct") continue;
        const back = decided(base, out.next, "reject");
        expect(words(back)).toEqual(words(base));
        expect(texts(back, "fn").map((b) => b.text)).toEqual(texts(base, "fn").map((b) => b.text));
      }
    },
  );

  test.each(ATOMS.filter((a) => a[2] !== NOTE_REF))(
    "%s is marked deleted alone and with its paragraph, and Reject restores it",
    (_kind, atom, shows) => {
      const { base, ops, anchor } = writesOf(atom);
      for (const op of ops) {
        const out = applied(base, [op]);
        const after = out.next;
        expect(verifyEffect(base, reopen(after), out.effect)).toEqual([]);
        const alone = op.op === "replace_text";
        expect(words(after)[0]).toBe(alone ? "Before after." : "Other.");
        expect(mainXml(after)).toContain(shows);
        const honesty = checkHonesty(base, after, {
          mode: "tracked",
          stamp: STAMP,
          limits: DEFAULT_LIMITS,
          declared: [{ anchor, text: alone ? "Before after." : null }],
          parts: out.effect.parts,
          decisions: [],
          comments: [],
        });
        expect(honesty.statements).toEqual([]);
        expect(words(decided(base, after, "reject"))).toEqual(words(base));
        const accepted = decided(base, after, "accept");
        expect(mainXml(accepted)).not.toContain(shows);
        expect(notes(accepted)).toContain("The note.");
      }
    },
  );

  test.each(ATOMS.filter((a) => a[2] !== NOTE_REF))(
    "%s left out in direct mode, alone and with its paragraph, is gone and the draft passes the checks",
    (_kind, atom, shows) => {
      const { base, ops } = writesOf(atom);
      for (const op of ops) {
        const out = apply(base, [op], "direct");
        expect(out.ok ? null : out.reason).toBeNull();
        if (!out.ok) continue;
        expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
        expect(hardChecks(base, out.next, out.effect.parts, "direct")).toEqual([]);
        expect(words(out.next)[0]).toBe(op.op === "replace_text" ? "Before after." : "Other.");
        expect(mainXml(out.next)).not.toContain(shows);
      }
    },
  );

  test("a control the writer drops while its line keeps it fails honesty", () => {
    const control = ATOMS.find(([kind]) => kind === "an inline control")?.[1] ?? "";
    const { base, ops, anchor } = writesOf(control);
    const out = applied(base, ops.slice(0, 1), "direct");
    const kept = words(base)[0] ?? "";
    const ctx = {
      mode: "direct" as const,
      stamp: STAMP,
      limits: DEFAULT_LIMITS,
      declared: [{ anchor, text: kept }],
      parts: out.effect.parts,
      decisions: [],
      comments: [],
    };
    expect(kept).toContain("⟦control ");
    expect(checkHonesty(base, out.next, ctx).statements).toContainEqual({
      kind: "honesty.construct_undeclared",
      anchor,
      what: "control",
    });
  });
});

const inCell = (para: string): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para}</w:tc></w:tr></w:tbl>`;
const held = (atom: string): string => p(r("Before "), atom, r(" after."));
/** Each container whose last paragraph holds the atom, and where that paragraph and its part are. */
const LAST: readonly (readonly [string, (atom: string) => DocState, "body" | "fn"])[] = [
  ["the body", (a) => open({ body: p(r("Other.")) + held(a), footnotes: NOTE }), "body"],
  ["a cell", (a) => open({ body: inCell(held(a)) + p(r("End.")), footnotes: NOTE }), "body"],
  [
    "a note",
    (a) =>
      open({
        body: p(r("See "), '<w:r><w:footnoteReference w:id="1"/></w:r>', r(" here.")),
        footnotes: `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${r(" Before ")}${a}${r(" after.")}</w:p></w:footnote>`,
      }),
    "fn",
  ],
];
const LAST_CASES = LAST.flatMap(([place, make, scope]) =>
  ATOMS.filter(([kind]) => kind === "a picture" || kind === "a complex field").map(
    ([kind, atom, shows]) => [place, kind, make(atom), scope, shows] as const,
  ),
);

describe("a container's last paragraph that holds an atom, deleted", () => {
  test.each(LAST_CASES)(
    "in %s, with %s, is emptied with the atom marked deleted, and Reject restores it",
    (_place, _kind, base, scope, shows) => {
      const part = (s: DocState): string => (scope === "fn" ? notes(s) : mainXml(s));
      const target = texts(base, scope).find((b) => b.text.includes("Before"));
      if (target === undefined) throw new Error("no paragraph holds the atom");
      const op: DocOp = {
        op: "delete_blocks",
        targets: [{ anchor: target.anchor, expect: target.text }],
      };
      const out = applied(base, [op]);
      expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
      expect(hardChecks(base, out.next, out.effect.parts, "tracked")).toEqual([]);
      const left = texts(out.next, scope);
      expect([left.length, left.some((b) => b.text.includes("Before"))]).toEqual([
        texts(base, scope).length,
        false,
      ]);
      expect(part(out.next)).toContain(shows);
      expect(part(decided(base, out.next, "accept"))).not.toContain(shows);
      const back = decided(base, out.next, "reject");
      expect(texts(back, scope).map((b) => b.text)).toEqual(texts(base, scope).map((b) => b.text));
    },
  );
});
