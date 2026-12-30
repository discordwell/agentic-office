import { describe, expect, it } from "vitest";
import type { DocState, RefusalReason } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { anchorIn, applyIn, OPEN_POLICY } from "../comments/stories.fixture.ts";
import { savePackage } from "../opc/index.ts";
import { openTemplate, p, r } from "./template.fixture.ts";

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

  it("a bookmark the document lacks, and words that hold a whole link", () => {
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

  it("two links of one block that cannot be written together", () => {
    const rule = at(base, "Clinics shall");
    const link = (words: string, url = "https://a.example"): DocOp => ({
      op: "set_link",
      anchor: rule,
      expect: words,
      target: { url },
    });
    const pairs: [string, DocOp[]][] = [
      ["links that overlap", [link("Class A"), link("A conditions", "https://b.example")]],
      ["a link in a link", [link("report Class A conditions"), link("Class A")]],
    ];
    for (const [what, ops] of pairs)
      expect({ what, reason: refused(base, ops) }).toMatchObject({
        what,
        reason: { code: "batch_overlap", first: 0, second: 1 },
      });
  });
});
