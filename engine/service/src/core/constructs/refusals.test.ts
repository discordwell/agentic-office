import { describe, expect, it } from "vitest";
import type { DocState, RefusalReason } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { anchorIn, applyIn, DEFAULT_POLICY, OPEN_POLICY } from "../comments/stories.fixture.ts";
import { strToU8, unzipSync, zipSync } from "fflate";
import { openStories } from "../comments/stories.fixture.ts";
import { savePackage } from "../opc/index.ts";
import { control, openTemplate, p, r, templateDocx } from "./template.fixture.ts";

const base = openTemplate({ styles: true });
const foreign = openTemplate({
  body:
    p(
      r("The hearing is on "),
      `<w:ins w:id="7" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z">${r("the first ")}</w:ins>`,
      r("Monday."),
    ) +
    p(
      r("Due: "),
      `<w:ins w:id="8" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"><w:sdt><w:sdtPr><w:tag w:val="due2"/></w:sdtPr><w:sdtContent>${r("soon")}</w:sdtContent></w:sdt></w:ins>`,
    ),
});
const at = (s: DocState, words: string) => anchorIn(s, "body", words);

function refused(state: DocState, ops: DocOp[], policy = OPEN_POLICY): RefusalReason {
  const before = savePackage(state.doc);
  const out = applyIn(state, ops, "tracked", policy);
  expect(savePackage(state.doc)).toEqual(before);
  if (out.ok) throw new Error("applied");
  return out.reason;
}

const fill = (name: string, text: string, by: "control" | "merge_field" = "control"): DocOp => ({
  op: "fill_slot",
  by,
  name,
  text,
});

describe("refusals of the construct ops", () => {
  it("slot_not_found lists the fillable names, nearest first", () => {
    const r1 = refused(base, [fill("clients", "x")]);
    expect(r1).toMatchObject({ code: "slot_not_found", name: "clients" });
    if (r1.code !== "slot_not_found") return;
    expect(r1.candidates[0]).toMatchObject({
      name: "client",
      kind: "rich_text",
      title: "client title",
    });
    expect(r1.candidates.map((c) => c.name)).toEqual(
      expect.arrayContaining([
        "caseno",
        "office",
        "priority",
        "signer",
        "FirstName",
        "amount",
        "summary",
        "due",
      ]),
    );
  });

  it("already_filled when every slot of the name already holds the value", () => {
    expect(refused(base, [fill("caseno", "0000")])).toEqual({
      code: "no_change",
      index: 0,
      why: "already_filled",
    });
  });

  it("a locked control, a drop-down value not in its list, and the unfilled kinds", () => {
    expect(refused(base, [fill("department", "x")])).toMatchObject({
      code: "protected_part",
      part: "locked_control",
    });
    expect(refused(base, [fill("priority", "Urgent")])).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].text", didYouMean: "Low" }],
    });
    expect(refused(base, [fill("due", "x")])).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].text" }],
    });
    expect(refused(base, [fill("approved", "x")])).toMatchObject({
      code: "unsupported_in_v1",
      capability: "fill_kind",
    });
    expect(refused(base, [fill("RefNo", "x", "merge_field")])).toMatchObject({
      code: "unsupported_in_v1",
      capability: "fill_kind",
    });
  });

  it("a picture control, a repeating section and a control bound to custom XML", () => {
    const kinds = openTemplate({
      body:
        p(r("Logo: "), control("logo", r("x"), "<w:picture/>")) +
        p(r("Rows: "), control("rows", r("Row"), "<w15:repeatingSection/>")) +
        p(
          r("Bound: "),
          control(
            "bound",
            r("old"),
            '<w:dataBinding w:xpath="/entries[1]/entry[1]" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/>',
          ),
        ),
    });
    for (const name of ["logo", "rows", "bound"])
      expect(refused(kinds, [fill(name, "x")])).toMatchObject({
        code: "unsupported_in_v1",
        capability: "fill_kind",
      });
  });

  it("a header the policy protects, and a note in a header", () => {
    expect(refused(base, [fill("hdrname", "x")], DEFAULT_POLICY)).toMatchObject({
      code: "protected_part",
      part: "header",
    });
    const hdr = anchorIn(base, "hdr1", "Memo for");
    expect(
      refused(
        base,
        [{ op: "set_link", anchor: hdr, expect: "Memo", target: { url: "https://x.example" } }],
        DEFAULT_POLICY,
      ),
    ).toMatchObject({ code: "protected_part" });
    expect(
      refused(base, [
        { op: "insert_note", anchor: hdr, expect: "Memo", kind: "fn", blocks: [{ text: "x" }] },
      ]),
    ).toMatchObject({ code: "invalid_input", issues: [{ path: "ops[0].anchor" }] });
  });

  it("words or a slot inside another author's pending change", () => {
    expect(
      refused(foreign, [
        {
          op: "set_link",
          anchor: at(foreign, "The hearing"),
          expect: "first Monday",
          target: { url: "https://x.example" },
        },
      ]),
    ).toMatchObject({ code: "overlaps_foreign_revision" });
    expect(refused(foreign, [fill("due2", "today")])).toMatchObject({
      code: "overlaps_foreign_revision",
    });
  });

  it("a bookmark the document lacks, words that cut an atom, and words across a link's edge", () => {
    const rule = at(base, "Clinics shall");
    expect(
      refused(base, [
        { op: "set_link", anchor: rule, expect: "Class A", target: { bookmark: "Rule" } },
      ]),
    ).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].target.bookmark", didYouMean: "Rules" }],
    });
    expect(
      refused(base, [
        {
          op: "set_control",
          anchor: at(base, "Case number"),
          expect: 'number: ⟦control "00',
          control: { tag: "t" },
        },
      ]),
    ).toMatchObject({ code: "invalid_input", issues: [{ path: "ops[0].expect" }] });
    expect(
      refused(base, [
        { op: "set_control", anchor: at(base, "See "), expect: "See the", control: { tag: "t" } },
      ]),
    ).toMatchObject({
      code: "invalid_input",
      issues: [{ problem: expect.stringContaining("cross the edge") }],
    });
    expect(
      refused(base, [
        {
          op: "set_link",
          anchor: at(base, "See "),
          expect: "See the portal for",
          target: { url: "https://x.example" },
        },
      ]),
    ).toMatchObject({
      code: "invalid_input",
      issues: [{ problem: "the words hold a whole link" }],
    });
  });

  it("an unlink of words that are not a link, and an unwrap of words that are no control", () => {
    const rule = at(base, "Clinics shall");
    expect(
      refused(base, [{ op: "set_link", anchor: rule, expect: "Class A", target: null }]),
    ).toMatchObject({ code: "invalid_input" });
    expect(
      refused(base, [{ op: "set_control", anchor: rule, expect: "Class A", control: null }]),
    ).toMatchObject({ code: "invalid_input" });
  });

  it("an entry whose namespace's part has another shape", () => {
    const files = unzipSync(templateDocx({ custom: "urn:example:other" }));
    files["customXml/item1.xml"] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><data xmlns="urn:example:other"><row>1</row></data>',
    );
    const other = openStories(zipSync(files));
    expect(
      refused(other, [
        { op: "set_custom_xml", namespace: "urn:example:other", key: "k", value: "v" },
      ]),
    ).toMatchObject({ code: "invalid_input" });
  });

  it("a construct and a format of one block in one batch", () => {
    const rule = at(base, "Clinics shall");
    expect(
      refused(base, [
        { op: "format_runs", anchor: rule, expect: "24 hours", bold: true },
        { op: "set_link", anchor: rule, expect: "Class A", target: { url: "https://x.example" } },
      ]),
    ).toMatchObject({ code: "batch_overlap", first: 0, second: 1 });
  });

  it("two constructs of one block that cannot be written together", () => {
    const rule = at(base, "Clinics shall");
    const caseNo = at(base, "Case number");
    const link = (words: string, url = "https://a.example"): DocOp => ({
      op: "set_link",
      anchor: rule,
      expect: words,
      target: { url },
    });
    const wrap = (anchor: typeof rule, words: string): DocOp => ({
      op: "set_control",
      anchor,
      expect: words,
      control: { tag: "t" },
    });
    const pairs: [string, DocOp[]][] = [
      ["links that overlap", [link("Class A"), link("A conditions", "https://b.example")]],
      ["a control and a link that overlap", [wrap(rule, "report Class"), link("Class A")]],
      ["a link in a link", [link("report Class A conditions"), link("Class A")]],
      ["a control in a control", [wrap(rule, "report Class A conditions"), wrap(rule, "Class A")]],
      [
        "a note inside a new control",
        [
          wrap(rule, "report Class A conditions"),
          {
            op: "insert_note",
            anchor: rule,
            expect: "Class A",
            kind: "fn",
            blocks: [{ text: "x" }],
          },
        ],
      ],
      [
        "a fill inside a new control",
        [wrap(caseNo, 'number: ⟦control "0000"⟧'), fill("caseno", "1")],
      ],
      [
        "a fill of a control the batch unwraps",
        [
          { op: "set_control", anchor: caseNo, expect: '⟦control "0000"⟧', control: null },
          fill("caseno", "1"),
        ],
      ],
    ];
    for (const [what, ops] of pairs)
      expect({ what, reason: refused(base, ops) }).toMatchObject({
        what,
        reason: { code: "batch_overlap", first: 0, second: 1 },
      });
  });

  it("two fills of one slot in one batch", () => {
    expect(refused(base, [fill("caseno", "1111"), fill("caseno", "2222")])).toMatchObject({
      code: "batch_overlap",
      first: 0,
      second: 1,
    });
  });

  it("a slot that holds the turn's own pending change", () => {
    const out = applyIn(base, [fill("caseno", "1111")], "tracked", OPEN_POLICY);
    if (!out.ok) throw new Error("fill refused");
    expect(refused(out.next, [fill("caseno", "2222")])).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].name", problem: "the slot holds your own pending change" }],
    });
  });

  it("a construct and a text edit of one block in one batch", () => {
    const rule = at(base, "Clinics shall");
    expect(
      refused(base, [
        { op: "replace_text", anchor: rule, expect: "24 hours", replace: "one day" },
        { op: "set_control", anchor: rule, expect: "Class A", control: { tag: "t" } },
      ]),
    ).toMatchObject({ code: "batch_overlap", first: 0, second: 1 });
  });

  it("a link inside the turn's own pending insertion", () => {
    const out = applyIn(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: at(base, "Clinics shall"),
          blocks: [{ text: "A new line of text." }],
        },
      ],
      "tracked",
      OPEN_POLICY,
    );
    if (!out.ok) throw new Error("insert refused");
    const line = anchorIn(out.next, "body", "A new line");
    expect(
      refused(out.next, [
        { op: "set_link", anchor: line, expect: "line of", target: { url: "https://x.example" } },
      ]),
    ).toMatchObject({
      code: "invalid_input",
      issues: [{ problem: expect.stringContaining("own pending insertion") }],
    });
  });
});
