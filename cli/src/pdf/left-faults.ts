// The values of a PDF's form that saves wrote into boxes that do not show them whole, as faults of the file: each
// stands until a save writes the field again. A save looks at the fields it writes, so the record keeps the others'.
// What Preview alone draws over a rule or over printed words can still be read, and is left to the receipt.
import type { StillFault } from "@agentic-office/service/ao/found";
import { named, pageGone } from "./field-lines.ts";
import type { SaveFacts } from "./receipt.ts";

const KIND = "cut";
const FIX = "Write it shorter there where that keeps every date, amount and name it gives; else say in your reply what is cut off";

/** This save's, and those `stood` lists that it left. */
export function pdfLeft(f: SaveFacts, stood: readonly StillFault[]): StillFault[] {
  const applied = f.fills.applied;
  const wrote = new Set<string>((applied?.fields ?? []).filter((x) => !x.skipped).map((x) => x.anchor));
  const fresh = (applied?.cut ?? [])
    .filter((c) => wrote.has(c.anchor))
    .map((c): StillFault => ({
      ...{ key: `${KIND} ${c.anchor}`, at: "", seen: c.what, fix: FIX, rank: 1, named: true, line: "Left to fix: " },
      watch: { kind: KIND, sheet: "", cells: [c.anchor], found: c.what },
    }));
  const left = stood.filter((s) => s.watch?.kind === KIND && !wrote.has(s.watch.cells[0] ?? ""));
  return [...left, ...fresh].flatMap((s) => {
    const anchor = s.watch?.cells[0] ?? "";
    const there = f.entries.some((x) => x.anchor === anchor) && pageGone(f, anchor) === null;
    return there ? [{ ...s, at: named(f, anchor) }] : [];
  });
}
