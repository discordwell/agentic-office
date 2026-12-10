// retryFor and the calls a result names: a refusal carries a corrected call exactly for the four repairs that have
// one, and every call a result renders after "Send instead:", "next:" or "fix:" parses as a call on its surface and
// validates against the tool's input schema.
import { callRenderer, type CorrectedCall, type ToolManifest } from "@agentic-office/tools";
import type { AnchorId, DraftRev, FileId, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { z } from "zod";
import type { Projection } from "../projection.ts";
import { DOC_TOOLS, docFill, docFormat } from "../tools/index.ts";
import { renderProjection } from "../view/index.ts";
import { finishFix, renderRefusal, retryFor } from "./index.ts";
import { random, reasonOf, refusedOf } from "./samples.fixture.ts";

const A = "k3f9am" as AnchorId;
const B = "q8c2hv" as AnchorId;
const EDIT = { base: 1, edits: [{ anchor: "q8c2hw", expect: "$6.50", replace: "$6.75" }] };

describe("retryFor", () => {
  test("an anchor_malformed with one candidate is the same call on the candidate", () => {
    const one = retryFor(
      {
        code: "anchor_malformed",
        given: "q8c2hw",
        why: "bad_check_char",
        didYouMean: [{ anchor: B, text: "x", why: "typo" }],
      },
      "doc.edit",
      EDIT,
    );
    expect(one).toEqual({
      tool: "doc.edit",
      input: { base: 1, edits: [{ anchor: B, expect: "$6.50", replace: "$6.75" }] },
    });
    const two = retryFor(
      {
        code: "anchor_malformed",
        given: "q8c2hw",
        why: "bad_check_char",
        didYouMean: [
          { anchor: A, text: "x", why: "typo" },
          { anchor: B, text: "y", why: "typo" },
        ],
      },
      "doc.edit",
      EDIT,
    );
    expect(two).toBeNull();
  });

  test("an anchor_not_found with exactly one typo candidate is the same call on it", () => {
    const input = { base: 0, targets: [{ anchor: "{k3f9ab}", expect: "Lots" }] };
    expect(
      retryFor(
        {
          code: "anchor_not_found",
          anchor: "k3f9ab",
          fate: { fate: "never_issued", nearest: [A] },
          candidates: [{ anchor: A, text: "Lots", why: "typo" }],
        },
        "doc.delete",
        input,
      ),
    ).toEqual({
      tool: "doc.delete",
      input: { base: 0, targets: [{ anchor: A, expect: "Lots" }] },
    });
    expect(
      retryFor(
        {
          code: "anchor_not_found",
          anchor: "k3f9ab",
          fate: { fate: "never_issued", nearest: [A] },
          candidates: [{ anchor: A, text: "Lots", why: "nearby" }],
        },
        "doc.delete",
        input,
      ),
    ).toBeNull();
  });

  test("a revert_blocked is the same revert with the dependents added", () => {
    expect(
      retryFor({ code: "revert_blocked", op: 1 as OpId, dependents: [3 as OpId] }, "doc.revert", {
        base: 4,
        ops: [1],
      }),
    ).toEqual({
      tool: "doc.revert",
      input: { base: 4, ops: [1, 3] },
    });
  });

  test("a stale_target whose expect still occurs once is the same call on the current draft", () => {
    const stale = (textNow: string) => ({
      code: "stale_target" as const,
      anchor: A,
      base: 0 as DraftRev,
      current: 2 as DraftRev,
      textNow,
      by: { kind: "your_op" as const, op: 1 as OpId },
    });
    const input = { base: 0, edits: [{ anchor: A, expect: "30 days", replace: "45 days" }] };
    expect(retryFor(stale("Appeal within 30 days."), "doc.edit", input)).toEqual({
      tool: "doc.edit",
      input: { ...input, base: 2 },
    });
    expect(retryFor(stale("30 days, or 30 days more."), "doc.edit", input)).toBeNull();
    expect(retryFor(stale("Appeal within a month."), "doc.edit", input)).toBeNull();
  });

  test("doc.format's anchor, like and span take the same repairs as the other write tools'", () => {
    const typo = {
      code: "anchor_not_found" as const,
      anchor: "k3f9ab",
      fate: { fate: "never_issued" as const, nearest: [A] },
      candidates: [{ anchor: A, text: "Lots", why: "typo" as const }],
    };
    const style = { base: 0, formats: [{ action: "style", anchor: "k3f9ab", style: "Heading 2" }] };
    expect(retryFor(typo, "doc.format", style)?.input).toEqual({
      base: 0,
      formats: [{ action: "style", anchor: A, style: "Heading 2" }],
    });
    const list = { base: 0, formats: [{ action: "list", anchor: B, like: "k3f9ab" }] };
    expect(retryFor(typo, "doc.format", list)?.input).toEqual({
      base: 0,
      formats: [{ action: "list", anchor: B, like: A }],
    });
    const stale = (textNow: string) => ({
      code: "stale_target" as const,
      anchor: A,
      base: 0 as DraftRev,
      current: 2 as DraftRev,
      textNow,
      by: { kind: "your_op" as const, op: 1 as OpId },
    });
    const bold = {
      base: 0,
      formats: [{ action: "run", anchor: A, expect: "30 days", bold: true }],
    };
    expect(retryFor(stale("Appeal within 30 days."), "doc.format", bold)).toEqual({
      tool: "doc.format",
      input: { ...bold, base: 2 },
    });
    expect(retryFor(stale("30 days, or 30 days more."), "doc.format", bold)).toBeNull();
  });

  test("every other code has no corrected call", () => {
    for (const code of [
      "expected_text_mismatch",
      "would_drop_atom",
      "protected_part",
      "no_change",
      "core_fault",
    ] as const)
      expect(retryFor(reasonOf(code, random(2)), "doc.edit", EDIT)).toBeNull();
  });
});

/** The Word table's tools, doc.format and doc.fill among them, whose results name calls. */
const NAMED = [...DOC_TOOLS, docFormat, docFill];

/** The call a rendered line names, parsed back as its surface's client would. */
function parse(
  surface: "mcp" | "cli",
  line: string,
): { manifest: ToolManifest | undefined; input: unknown } {
  if (surface === "mcp") {
    const space = line.indexOf(" ");
    return {
      manifest: NAMED.find((m) => m.wireName === line.slice(0, space)),
      input: JSON.parse(line.slice(space + 1)),
    };
  }
  const m = /^ao (\S+) (\S+) --json '(.*)'$/su.exec(line);
  const manifest = NAMED.find((t) => t.cli.group === m?.[1] && t.cli.command === m?.[2]);
  return { manifest, input: JSON.parse((m?.[3] ?? "").replaceAll("'\\''", "'")) };
}

function calledAfter(text: string, marker: string): string[] {
  return text.split("\n").flatMap((l) => {
    const at = l.indexOf(marker);
    return at === -1 ? [] : [l.slice(at + marker.length).replace(/ · draft \d+$/u, "")];
  });
}

const corrected: CorrectedCall[] = [
  {
    tool: "doc.edit",
    input: { base: 1, edits: [{ anchor: B, expect: "it's $6.50", replace: "it's $6.75" }] },
  },
  { tool: "doc.delete", input: { base: 0, targets: [{ anchor: A, expect: "Lots" }] } },
  { tool: "doc.revert", input: { base: 4, ops: [1, 3] } },
  {
    tool: "doc.format",
    input: { base: 2, formats: [{ action: "run", anchor: A, expect: "Lots", bold: true }] },
  },
  finishFix([
    { anchor: A, now: "Iris's fee $7.40" },
    { anchor: B, now: "" },
  ]),
];

describe("every call a result names parses on its surface and validates against the tool's input schema", () => {
  test.each(["mcp", "cli"] as const)("%s", (surface) => {
    const r = callRenderer(surface, NAMED);
    const lines: string[] = [];
    corrected.forEach((sendInstead, i) => {
      const refused = {
        ...refusedOf(reasonOf("anchor_malformed", random(i)), random(i)),
        next: "send_corrected_call" as const,
        sendInstead,
      };
      lines.push(
        ...calledAfter(renderRefusal(refused, sendInstead.tool, 16_000, r), "Send instead: "),
      );
      lines.push(r.call(sendInstead.tool, sendInstead.input));
    });
    const window: Projection = {
      header: {
        doc: "notice.docx",
        file: "file-1" as FileId,
        draft: 0 as DraftRev,
        mode: "tracked",
        editAuthor: "ao agent",
        changedSinceBase: [],
      },
      blocks: [],
      footer: { complete: false, first: 1, last: 14, total: 38, next: { from: A } },
    };
    lines.push(...calledAfter(renderProjection(window, r), "next: "));
    expect(lines.length).toBe(corrected.length * 2 + 1);
    const invalid = lines.filter((line) => {
      const { manifest, input } = parse(surface, line);
      return manifest === undefined || !z.safeParse(manifest.input, input).success;
    });
    expect(invalid).toEqual([]);
  });
});
