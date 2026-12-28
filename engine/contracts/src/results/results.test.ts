// For any refusal, either surface and any budget of 400 characters or more, the rendered text starts and ends with the
// outcome and keeps every anchor, actor, displaced operation and the ledger line.
import { callRenderer } from "@agentic-office/tools";
import { describe, expect, test } from "vitest";
import { REFUSAL_CODES } from "../codes.ts";
import type { Refused } from "../receipt.ts";
import { DECK_TABLE } from "../deck/arms.ts";
import { PDF_TABLE } from "../pdf/arms.ts";
import { changedSinceLines, turnLine } from "../view/lines.ts";
import { reasonLines, renderRefusal } from "./index.ts";
import { pick, random, reasonOf, refusedOf } from "./samples.fixture.ts";

const RUNS = 400;

/** What a text must keep: every anchor and actor the refusal holds, its displaced ops and its ledger line. */
function essentials(r: Refused): string[] {
  const out: string[] = [turnLine(r.turn), ...changedSinceLines(r.changedSinceBase)];
  for (const d of r.turn.displaced) out.push(`op ${d.op} on {${d.anchor}}`, d.actor.author);
  for (const o of r.turn.openRefusals) if (o.anchor !== null) out.push(`{${o.anchor}}`);
  const reason = r.reason as Record<string, unknown>;
  if (typeof reason["anchor"] === "string") out.push(`{${reason["anchor"]}}`);
  for (const key of ["didYouMean", "candidates", "elsewhere", "headings"]) {
    const list = reason[key];
    if (Array.isArray(list))
      for (const c of list)
        if (typeof c === "object" && c !== null && "anchor" in c) out.push(`{${String(c.anchor)}}`);
  }
  if (r.reason.code === "stale_target" && r.reason.by.kind === "person")
    out.push(r.reason.by.actor.author);
  if (r.reason.code === "reapply_displaced")
    out.push(r.reason.displaced.actor.author, `{${r.reason.displaced.anchor}}`);
  return out;
}

describe("a refusal keeps its outcome, anchors, actors, displaced ops and ledger under any budget", () => {
  test(`${RUNS} seeded refusals on both surfaces`, () => {
    const problems: string[] = [];
    for (let seed = 0; seed < RUNS; seed++) {
      const rnd = random(seed);
      const result = refusedOf(reasonOf(pick(rnd, REFUSAL_CODES), rnd), rnd);
      const surface = rnd() < 0.5 ? "mcp" : "cli";
      const budget = 400 + Math.floor(rnd() * 3000);
      const text = renderRefusal(result, "doc.edit", budget, callRenderer(surface, [...DECK_TABLE, ...PDF_TABLE]));
      const lines = text.split("\n");
      if (!lines[0]?.startsWith("REFUSED ")) problems.push(`seed ${seed}: first line ${lines[0]}`);
      if (!lines.at(-1)?.startsWith("END refused"))
        problems.push(`seed ${seed}: last line ${lines.at(-1)}`);
      for (const e of essentials(result))
        if (!text.includes(e)) problems.push(`seed ${seed} (budget ${budget}): lost ${e}`);
    }
    expect(problems).toEqual([]);
  });

  test("every refusal code has a sentence that names it", () => {
    const unnamed = REFUSAL_CODES.filter(
      (code) => reasonLines(reasonOf(code, random(1)))[0]?.text.startsWith(`${code}: `) !== true,
    );
    expect(unnamed).toEqual([]);
  });
});
