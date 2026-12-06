// add_bookmark: a bookmark start before the words and its end after them, with the name the op gives and an id
// above every id of the package; no revision, and no change to the words a reader sees. Honesty takes it as the
// turn's declared write, as a link, and fails a bookmark no op declared. A name the file already has, in any case,
// is refused.
import { describe, expect, it } from "vitest";
import type { ApplyOutcome, CheckContext, DeclaredConstruct } from "@agentic-office/contracts";
import { citeBookmarkName, type DocOp } from "@agentic-office/types";
import { checkDraft } from "../checks/index.ts";
import {
  anchorIn,
  applyIn,
  OPEN_POLICY,
  partText,
  STAMP,
  textsOf,
} from "../comments/stories.fixture.ts";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { openTemplate } from "./template.fixture.ts";

const ID = "0193a0a0-0000-7000-8000-000000000001";
const NAME = citeBookmarkName(ID);

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

describe("add_bookmark", () => {
  const base = openTemplate({ styles: true });
  const rule = anchorIn(base, "body", "Clinics shall report");
  const mark = (name: string): DocOp => ({
    op: "add_bookmark",
    anchor: rule,
    expect: "Class A conditions",
    name,
  });

  it("puts a start before the words and an end after them, with an id above every id, and the words unchanged", () => {
    const out = ok(applyIn(base, [mark(NAME)], "tracked", OPEN_POLICY));
    expect(out.effect.revisions).toEqual([]);
    const xml = partText(out.next, "/word/document.xml") ?? "";
    const id = Number(
      new RegExp(`<w:bookmarkStart w:id="(\\d+)" w:name="${NAME}"/>`, "u").exec(xml)?.[1],
    );
    expect(id).toBeGreaterThan(maxPackageId(base.doc));
    expect(xml).toContain(
      `<w:bookmarkStart w:id="${id}" w:name="${NAME}"/><w:r><w:t xml:space="preserve">Class A conditions</w:t></w:r><w:bookmarkEnd w:id="${id}"/>`,
    );
    expect(textsOf(out.next, "body").map((b) => b.text)).toEqual(
      textsOf(base, "body").map((b) => b.text),
    );
  });

  it("goes before a note written on the same words, as a citation is written", () => {
    const ops: DocOp[] = [
      mark(NAME),
      {
        op: "insert_note",
        anchor: rule,
        expect: "Class A conditions",
        kind: "fn",
        blocks: [{ text: "Cite." }],
      },
    ];
    const xml =
      partText(ok(applyIn(base, ops, "direct", OPEN_POLICY)).next, "/word/document.xml") ?? "";
    expect(xml).toMatch(
      /Class A conditions<\/w:t><\/w:r><w:bookmarkEnd w:id="\d+"\/><w:r>.*?<w:footnoteReference /u,
    );
  });

  it("gives two bookmarks of one batch two ids", () => {
    const ops: DocOp[] = [
      mark(NAME),
      {
        op: "add_bookmark",
        anchor: anchorIn(base, "body", "Reports go"),
        expect: "telephone",
        name: "Phone",
      },
    ];
    const xml =
      partText(ok(applyIn(base, ops, "direct", OPEN_POLICY)).next, "/word/document.xml") ?? "";
    const ids = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)"/gu)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("passes honesty in tracked mode as the turn's declared write, and fails it when no op declared it", () => {
    const out = ok(applyIn(base, [mark(NAME)], "tracked", OPEN_POLICY));
    const texts = new Map(textsOf(out.next, "body").map((b) => [b.anchor, b.text]));
    const ctx = (constructs: readonly DeclaredConstruct[]): CheckContext => ({
      mode: "tracked",
      stamp: STAMP,
      limits: DEFAULT_LIMITS,
      declared: out.effect.changed.map((c) => ({
        anchor: c.anchor,
        text: texts.get(c.anchor) ?? null,
      })),
      parts: out.effect.parts,
      decisions: [],
      comments: [],
      constructs,
    });
    const failing = (c: CheckContext): string[] =>
      checkDraft(base, out.next, [], c).flatMap((r) =>
        r.state === "fail" ? r.statements.map((s) => s.kind) : [],
      );
    expect(failing(ctx([{ kind: "bookmark", on: rule, key: NAME }]))).toEqual([]);
    expect(failing(ctx([]))).toContain("honesty.properties_differ");
  });

  it("refuses a name a bookmark of the file has, whatever its case", () => {
    const out = applyIn(base, [mark("RULES")], "direct", OPEN_POLICY);
    expect(out.ok).toBe(false);
    expect(!out.ok && out.reason.code === "invalid_input" && out.reason.issues[0]?.path).toBe(
      "ops[0].name",
    );
  });
});
