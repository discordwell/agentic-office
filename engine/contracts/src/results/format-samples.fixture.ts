// Seeded doc.format results for the budget property in results.test.ts: format ops, and a format unit on each block
// they change.
import type { FormatFacts, WriteResult } from "../receipt.ts";
import { appliedOf, int, pick, resultOf, text, type Rnd } from "./samples.fixture.ts";

function facts(rnd: Rnd): FormatFacts {
  const level = int(rnd, 9);
  return {
    style: pick(rnd, ["Normal", "Heading 2", "Body Text", "List Paragraph"]),
    list:
      rnd() < 0.5
        ? null
        : { listId: 1 + int(rnd, 4), level, label: rnd() < 0.2 ? null : `${level + 1}.` },
    runs: Array.from({ length: int(rnd, 4) }, () => ({
      text: text(rnd, 40),
      marks: rnd() < 0.5 ? (["b"] as const) : [],
      characterStyle: rnd() < 0.3 ? "Strong" : null,
    })),
  };
}

/** A doc.format result: format ops, and a format unit on each block, some on blocks no op names. */
export function formatResultOf(rnd: Rnd): WriteResult {
  if (rnd() >= 0.5) return resultOf(rnd);
  const a = appliedOf(rnd);
  return {
    ...a,
    asked: a.asked.map((x) => ({
      ...x,
      kind: pick(rnd, ["set_style", "set_list", "format_runs"] as const),
    })),
    changed: a.changed.map((u) => ({
      change: "format",
      anchor: u.anchor,
      place: u.place,
      what: [pick(rnd, ["style", "list", "run"] as const)],
      text: text(rnd, 60),
      before: facts(rnd),
      after: facts(rnd),
      actor: u.actor,
    })),
  };
}
