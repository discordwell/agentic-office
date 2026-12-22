// For any result, either surface and any budget of 400 characters or more, the rendered text starts and ends with
// the outcome and keeps every anchor, actor, place, displaced operation and the ledger line. The surface lines name
// what a person knows.
import { callRenderer } from "@agentic-office/tools";
import type { PartName, StoryScope } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { REFUSAL_CODES } from "../codes.ts";
import type { SurfaceFact, WriteResult } from "../receipt.ts";
import { DOC_TOOLS, docFormat } from "../tools/index.ts";
import { changedSinceLines, turnLine } from "../view/lines.ts";
import { placeText, reasonLines, renderWriteResult } from "./index.ts";
import { formatResultOf } from "./format-samples.fixture.ts";
import { appliedOf, random, reasonOf, resultOf } from "./samples.fixture.ts";

const RUNS = 400;
/** What Word keeps no tracked change of. */
const UNTRACKED: ReadonlySet<string> = new Set(["review_revisions", "add_comment", "reply_comment", "resolve_comment", "delete_comment"]);

/** What a text must keep: every anchor, actor and place the result holds, its displaced ops and its ledger line. */
function essentials(r: WriteResult): string[] {
  if (r.outcome === "unknown") return [];
  const out: string[] = [turnLine(r.turn), ...changedSinceLines(r.changedSinceBase)];
  for (const d of r.turn.displaced) out.push(`op ${d.op} on {${d.anchor}}`, d.actor.author);
  for (const o of r.turn.openRefusals) if (o.anchor !== null) out.push(`{${o.anchor}}`);
  if (r.outcome === "applied") {
    // Who wrote is named where the file holds the name, on a tracked change; another's change always is.
    const own = r.mode === "tracked" && r.asked.some((a) => !UNTRACKED.has(a.kind));
    if (own) out.push(r.actor.author);
    for (const a of r.asked) for (const x of a.anchors) out.push(`{${x}}`);
    for (const u of r.changed) out.push(`{${u.anchor}}`, placeText(u.place));
    for (const { actor } of r.changed) if (own || actor.author !== r.actor.author) out.push(actor.author);
  } else {
    const reason = r.reason as Record<string, unknown>;
    if (typeof reason["anchor"] === "string") out.push(`{${reason["anchor"]}}`);
    for (const key of ["didYouMean", "candidates", "elsewhere", "headings"]) {
      const list = reason[key];
      if (Array.isArray(list))
        for (const c of list)
          if (typeof c === "object" && c !== null && "anchor" in c)
            out.push(`{${String(c.anchor)}}`);
    }
    if (r.reason.code === "stale_target" && r.reason.by.kind === "person")
      out.push(r.reason.by.actor.author);
    if (r.reason.code === "reapply_displaced")
      out.push(r.reason.displaced.actor.author, `{${r.reason.displaced.anchor}}`);
  }
  return out;
}

describe("a result keeps its outcome, anchors, actors, places, displaced ops and ledger under any budget", () => {
  // doc.format's results are held to the same property.
  test.each([
    ["doc.edit", resultOf],
    ["doc.format", formatResultOf],
  ] as const)(`${RUNS} seeded %s results on both surfaces`, (tool, sample) => {
    const problems: string[] = [];
    for (let seed = 0; seed < RUNS; seed++) {
      const rnd = random(seed);
      const result = sample(rnd);
      const surface = rnd() < 0.5 ? "mcp" : "cli";
      const budget = 400 + Math.floor(rnd() * 3000);
      const render = callRenderer(surface, [...DOC_TOOLS, docFormat]);
      const text = renderWriteResult(result, tool, budget, render);
      const lines = text.split("\n");
      const outcome = result.outcome.toUpperCase();
      if (!lines[0]?.startsWith(`${outcome} `))
        problems.push(`seed ${seed}: first line ${lines[0]}`);
      if (!lines.at(-1)?.startsWith(`END ${result.outcome}`))
        problems.push(`seed ${seed}: last line ${lines.at(-1)}`);
      for (const e of essentials(result))
        if (!text.includes(e)) problems.push(`seed ${seed} (budget ${budget}): lost ${e}`);
    }
    expect(problems).toEqual([]);
  });

  test("a tight budget drops proven-unchanged surfaces first, then notes, then before text", () => {
    const r = callRenderer("mcp", DOC_TOOLS);
    const result = appliedOf(random(4));
    const full = renderWriteResult(result, "doc.edit", 1_000_000, r);
    const has = (t: string) => ({
      unchanged: t.includes("proven unchanged:"),
      notes: t.includes("\nnote: "),
      before: t.includes("  before: "),
    });
    expect(has(full)).toEqual({ unchanged: true, notes: true, before: true });
    expect(has(renderWriteResult(result, "doc.edit", full.length - 5, r))).toEqual({
      unchanged: false,
      notes: true,
      before: true,
    });
    const tierTwo = /^(proven |not proven|note: |  landed as: )/u;
    const noNotes = full
      .split("\n")
      .filter((l) => !tierTwo.test(l))
      .join("\n");
    expect(has(renderWriteResult(result, "doc.edit", noNotes.length + 2, r))).toEqual({
      unchanged: false,
      notes: false,
      before: true,
    });
  });

  test("every refusal code has a sentence that names it", () => {
    const unnamed = REFUSAL_CODES.filter(
      (code) => reasonLines(reasonOf(code, random(1)))[0]?.text.startsWith(`${code}: `) !== true,
    );
    expect(unnamed).toEqual([]);
  });
});

describe("a write result's surfaces", () => {
  const story = (s: StoryScope, state: "proven_changed" | "proven_unchanged"): SurfaceFact =>
    state === "proven_changed"
      ? { surface: { story: s }, state, proof: "block_diff" }
      : { surface: { story: s }, state, proof: "bytes_equal" };
  const part = (p: string, state: "proven_unchanged" | "not_proven"): SurfaceFact =>
    state === "proven_unchanged"
      ? { surface: { part: p as PartName }, state, proof: "bytes_equal" }
      : { surface: { part: p as PartName }, state };
  const surfaceLines = (surfaces: readonly SurfaceFact[]): string[] =>
    renderWriteResult(
      { ...appliedOf(random(4)), surfaces },
      "doc.edit",
      1_000_000,
      callRenderer("mcp", DOC_TOOLS),
    )
      .split("\n")
      .filter((l) => /^(not )?proven /u.test(l));

  test("proven unchanged names what a person knows and counts the other parts; not proven names each part", () => {
    const parts = [
      "/[Content_Types].xml",
      "/_rels/.rels",
      "/docProps/core.xml",
      "/docProps/app.xml",
      "/word/_rels/document.xml.rels",
      "/word/styles.xml",
      "/word/numbering.xml",
      "/word/settings.xml",
    ];
    expect(
      surfaceLines([
        story("body", "proven_changed"),
        story("hdr1", "proven_unchanged"),
        story("ftr1", "proven_unchanged"),
        story("fn", "proven_unchanged"),
        story("cmt", "proven_unchanged"),
        ...parts.map((p) => part(p, "proven_unchanged")),
        part("/word/fontTable.xml", "not_proven"),
      ]),
    ).toEqual([
      "proven changed: body",
      "not proven unchanged: /word/fontTable.xml",
      "proven unchanged: headers and footers, footnotes, comments, styles, numbering, settings, and 5 other parts of the file",
    ]);
  });

  test("headers and footers are named together only when none of them changed", () => {
    expect(
      surfaceLines([
        story("body", "proven_unchanged"),
        story("hdr1", "proven_changed"),
        story("ftr1", "proven_unchanged"),
        part("/word/styles.xml", "proven_unchanged"),
      ]),
    ).toEqual(["proven changed: header 1", "proven unchanged: body, footer 1, and styles"]);
  });
});
