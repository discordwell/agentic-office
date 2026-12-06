// set_link, set_control, set_custom_xml and add_bookmark: declared writes, not revisions.
// Each draft passes the hard checks, and a planted writer that changes a control or an entry no op declared fails
// honesty.
import { describe, expect, it } from "vitest";
import type { ApplyOutcome, CheckContext, DocState, OpEffect } from "@agentic-office/contracts";
import type { AnchorId, DocOp, PartName } from "@agentic-office/types";
import {
  anchorIn,
  applyIn,
  OPEN_POLICY,
  partText,
  reopened,
  STAMP,
  textsOf,
} from "../comments/stories.fixture.ts";
import { checkDraft } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { unzipSync, zipSync } from "fflate";
import { DEFAULT_LIMITS, replaceParts, savePackage } from "../opc/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { CITE_NS, openTemplate, templateDocx } from "./template.fixture.ts";
import { openStories } from "../comments/stories.fixture.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

function ctxFor(after: DocState, effect: OpEffect, mode: "tracked" | "direct"): CheckContext {
  const texts = new Map(textsOf(after, "body").map((b) => [b.anchor, b.text]));
  return {
    mode,
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared: [...effect.changed, ...effect.inserted].map((c) => ({
      anchor: c.anchor,
      text: texts.get(c.anchor) ?? null,
    })),
    parts: effect.parts,
    decisions: [],
    comments: [],
    constructs: effect.constructs.map((c) => ({ kind: c.kind, on: c.on, key: c.key })),
  };
}

function failing(base: DocState, after: DocState, ctx: CheckContext): string[] {
  return checkDraft(base, after, [], ctx).flatMap((r) =>
    r.state === "fail" ? r.statements.map((s) => s.kind) : [],
  );
}

const URL = "https://ao.example/sources/0193a0a0-0000-7000-8000-000000000001";

describe("set_link, set_control and set_custom_xml", () => {
  const base = openTemplate({ styles: true, custom: CITE_NS });
  const rule = (s: DocState): AnchorId => anchorIn(s, "body", "Clinics shall report");

  const cases: [string, (s: DocState) => DocOp[]][] = [
    [
      "a link to a url",
      (s) => [
        { op: "set_link", anchor: rule(s), expect: "Class A conditions", target: { url: URL } },
      ],
    ],
    [
      "a link to a bookmark",
      (s) => [
        { op: "set_link", anchor: rule(s), expect: "24 hours", target: { bookmark: "Rules" } },
      ],
    ],
    [
      "a new target",
      (s) => [
        {
          op: "set_link",
          anchor: anchorIn(s, "body", "See "),
          expect: "the portal",
          target: { url: URL },
        },
      ],
    ],
    [
      "an unlink",
      (s) => [
        { op: "set_link", anchor: anchorIn(s, "body", "See "), expect: "the portal", target: null },
      ],
    ],
    [
      "a control with a tag and a title",
      (s) => [
        {
          op: "set_control",
          anchor: rule(s),
          expect: "Class A",
          control: {
            tag: "ao:cite:0193a0a0-0000-7000-8000-000000000001",
            title: "Admin. Code § 1",
          },
        },
      ],
    ],
    [
      "a control unwrapped",
      (s) => [
        {
          op: "set_control",
          anchor: anchorIn(s, "body", "Case number"),
          expect: '⟦control "0000"⟧',
          control: null,
        },
      ],
    ],
    [
      "an entry added",
      () => [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-2", value: "second" }],
    ],
    [
      "an entry replaced",
      () => [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-1", value: "changed" }],
    ],
    [
      "an entry removed",
      () => [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-1", value: null }],
    ],
    [
      "an entry in a new part",
      () => [{ op: "set_custom_xml", namespace: "urn:example:other", key: "k", value: "v" }],
    ],
    [
      "a link inside a new control",
      (s) => [
        {
          op: "set_control",
          anchor: rule(s),
          expect: "report Class A conditions",
          control: { tag: "t" },
        },
        { op: "set_link", anchor: rule(s), expect: "Class A", target: { url: URL } },
      ],
    ],
    [
      "a bookmark around words",
      (s) => [
        {
          op: "add_bookmark",
          anchor: rule(s),
          expect: "Class A conditions",
          name: "bc0193a0a000007000800000000000000a",
        },
      ],
    ],
  ];
  for (const [name, make] of cases)
    for (const mode of ["tracked", "direct"] as const)
      it(`${name} passes the guard and the hard checks in ${mode} mode`, () => {
        const out = ok(applyIn(base, make(base), mode, OPEN_POLICY));
        expect(out.effect.revisions).toEqual([]);
        expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
        expect(failing(base, out.next, ctxFor(out.next, out.effect, mode))).toEqual([]);
      });

  it("a control wraps the words, and an unwrap leaves the words as text", () => {
    const wrapped = ok(applyIn(base, cases[4]?.[1](base) ?? [], "tracked", OPEN_POLICY));
    expect(textsOf(wrapped.next, "body").map((b) => b.text)).toContain(
      'Clinics shall report ⟦control "Class A"⟧ conditions within 24 hours.',
    );
    const xml = partText(wrapped.next, "/word/document.xml") ?? "";
    expect(xml).toContain(
      '<w:sdt><w:sdtPr><w:alias w:val="Admin. Code § 1"/><w:tag w:val="ao:cite:0193a0a0-0000-7000-8000-000000000001"/>',
    );
    const unwrapped = ok(applyIn(base, cases[5]?.[1](base) ?? [], "tracked", OPEN_POLICY));
    expect(textsOf(unwrapped.next, "body").map((b) => b.text)).toContain("Case number: 0000.");
  });

  it("a link to a url is related from the main part, and the bookmark link names its bookmark", () => {
    const url = ok(applyIn(base, cases[0]?.[1](base) ?? [], "direct", OPEN_POLICY));
    expect(partText(url.next, "/word/_rels/document.xml.rels")).toContain(
      `Target="${URL}" TargetMode="External"`,
    );
    const mark = ok(applyIn(base, cases[1]?.[1](base) ?? [], "direct", OPEN_POLICY));
    expect(partText(mark.next, "/word/document.xml")).toContain(
      '<w:hyperlink w:anchor="Rules" w:history="1"><w:r><w:t xml:space="preserve">24 hours</w:t></w:r></w:hyperlink>',
    );
  });

  it("an entry is written into the part found by its namespace, after the part was renamed by hand", () => {
    const bytes = templateDocx({ custom: CITE_NS });
    const renamed = openStories(rename(bytes));
    const out = ok(
      applyIn(
        renamed,
        [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-1", value: "after rename" }],
        "tracked",
        OPEN_POLICY,
      ),
    );
    expect(partText(out.next, "/customXml/data7.xml")).toContain(
      '<entry key="b-1">after rename</entry>',
    );
    expect(partText(out.next, "/customXml/item1.xml")).toBeUndefined();
  });

  it("a new entries part has its properties part, its relationships and its content type", () => {
    const plain = openTemplate();
    const out = ok(
      applyIn(
        plain,
        [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-9", value: "v" }],
        "tracked",
        OPEN_POLICY,
      ),
    );
    expect(partText(out.next, "/customXml/item1.xml")).toContain(
      `<entries xmlns="${CITE_NS}"><entry key="b-9">v</entry></entries>`,
    );
    expect(partText(out.next, "/customXml/itemProps1.xml")).toMatch(
      /ds:itemID="\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}"/u,
    );
    expect(partText(out.next, "/customXml/_rels/item1.xml.rels")).toContain(
      'Target="itemProps1.xml"',
    );
    expect(partText(out.next, "/word/_rels/document.xml.rels")).toContain(
      'Target="../customXml/item1.xml"',
    );
    expect(partText(out.next, "/[Content_Types].xml")).toContain(
      'PartName="/customXml/itemProps1.xml"',
    );
  });

  it("an undeclared control and an entry changed beyond the declared one fail honesty", () => {
    const out = ok(applyIn(base, cases[6]?.[1](base) ?? [], "tracked", OPEN_POLICY));
    const doc = (partText(out.next, "/word/document.xml") ?? "").replace(
      '<w:r><w:t xml:space="preserve">Reports go to the duty officer by telephone.</w:t></w:r>',
      '<w:sdt><w:sdtPr><w:tag w:val="planted"/></w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">Reports go to the duty officer by telephone.</w:t></w:r></w:sdtContent></w:sdt>',
    );
    const part = (partText(out.next, "/customXml/item1.xml") ?? "").replace(
      "first value",
      "tampered",
    );
    const r = replaceParts(out.next.doc, [
      { part: "/word/document.xml" as PartName, text: doc },
      { part: "/customXml/item1.xml" as PartName, text: part },
    ]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const planted = { doc: r.doc, anchors: out.next.anchors };
    const kinds = failing(base, planted, ctxFor(planted, out.effect, "tracked"));
    expect(kinds).toContain("honesty.construct_undeclared");
    expect(kinds).toContain("honesty.entry_undeclared");
  });

  it("rejecting a turn that wrapped words in a control and filled slots keeps only the declared control", () => {
    const ops: DocOp[] = [{ op: "fill_slot", by: "control", name: "caseno", text: "77" }];
    const out = ok(applyIn(base, ops, "tracked", OPEN_POLICY));
    const back = decideRevisions(out.next, out.effect.revisions, "reject");
    expect(back.ok && textsOf(back.state, "body").map((b) => b.text)).toEqual(
      textsOf(base, "body").map((b) => b.text),
    );
  });
});

/** The template with its custom XML part renamed, as a save may rename it: same relationships, new name. */
function rename(bytes: Uint8Array): Uint8Array {
  const state = openStories(bytes);
  const item = partText(state, "/customXml/item1.xml") ?? "";
  const rels = (partText(state, "/word/_rels/document.xml.rels") ?? "").replace(
    "../customXml/item1.xml",
    "../customXml/data7.xml",
  );
  const itemRels = partText(state, "/customXml/_rels/item1.xml.rels") ?? "";
  const r = replaceParts(state.doc, [
    { part: "/customXml/data7.xml" as PartName, text: item },
    { part: "/customXml/_rels/data7.xml.rels" as PartName, text: itemRels },
    { part: "/word/_rels/document.xml.rels" as PartName, text: rels },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return dropParts(r.doc, ["/customXml/item1.xml", "/customXml/_rels/item1.xml.rels"]);
}

function dropParts(doc: Parameters<typeof savePackage>[0], names: readonly string[]): Uint8Array {
  const files = unzipSync(savePackage(doc));
  for (const n of names) delete files[n.slice(1)];
  return zipSync(files);
}
