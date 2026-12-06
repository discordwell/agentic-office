// The coverage table as code. The projection asks levelOf for every construct it meets and shows it only as that
// level says, so a row changed in COVERAGE changes what the agent sees, and nothing else can.
import {
  COVERAGE,
  type AtomKind,
  type ConstructId,
  type CoverageLevel,
} from "@agentic-office/contracts";

const LEVELS: ReadonlyMap<ConstructId, CoverageLevel> = new Map(
  COVERAGE.map((row) => [row.construct, row.level]),
);

export function levelOf(construct: ConstructId): CoverageLevel {
  const level = LEVELS.get(construct);
  if (level === undefined) throw new Error(`the coverage table has no row for ${construct}`);
  return level;
}

const ATOM_KINDS: Partial<Record<ConstructId, AtomKind>> = {
  "note.reference": "note_ref",
  "field.simple": "field",
  "field.complex": "field",
  "drawing.inline": "picture",
  "run.hidden": "hidden",
  "break.page": "page_break",
  "control.inline": "control",
  symbol: "symbol",
};

/** The atom kind a construct shows as when its level is atom. A construct with no kind of its own is a control. */
export function atomKindOf(construct: ConstructId): AtomKind {
  return ATOM_KINDS[construct] ?? "control";
}

/** The whole token: "⟦fn 2⟧", '⟦field PAGE: "4"⟧'. */
export function atomToken(label: string): string {
  return `⟦${label}⟧`;
}

/** Text quoted inside a token, as stored: look-alike spaces and dashes stay what they are. */
export function quote(text: string): string {
  return `"${text}"`;
}

/** The opaque units whose text search cannot read in v1 (SearchOutput.notSearched). */
export const UNSEARCHED: ReadonlySet<ConstructId> = new Set(
  COVERAGE.filter((row) => row.level === "opaque_unit").map((row) => row.construct),
);
