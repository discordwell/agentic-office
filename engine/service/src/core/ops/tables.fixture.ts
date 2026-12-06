// What the table edits' tests share: hand-written tables with spans, merges and header rows, the blocks and
// rows a reader sees, and the hard checks of a draft against its base with what its effect declared.
import type {
  CheckResult,
  DocState,
  OpEffect,
  ProjectedBlock,
  RowBlock,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import type { DocOp, DraftRev, FileId } from "@agentic-office/types";
import { byAnchor, checkDraft, differences, shownStories, tableBlocks } from "../checks/index.ts";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { project } from "../projection/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { ACTOR, applied, POLICY, reopen, STAMP } from "./ops.fixture.ts";

/** A cell holding one paragraph; `pr`: its w:tcPr children. */
export const tc = (text: string, pr = ""): string =>
  `<w:tc>${pr === "" ? "" : `<w:tcPr>${pr}</w:tcPr>`}${p(r(text))}</w:tc>`;
/** A row of cells; `pr`: its w:trPr children. */
export const tr = (cells: readonly string[], pr = ""): string =>
  `<w:tr>${pr === "" ? "" : `<w:trPr>${pr}</w:trPr>`}${cells.join("")}</w:tr>`;
/** A table with a grid of these widths. */
export const tbl = (rows: readonly string[], widths: readonly number[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${widths
    .map((w) => `<w:gridCol w:w="${w}"/>`)
    .join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
export const HEADER = "<w:tblHeader/>";
export const span = (n: number): string => `<w:gridSpan w:val="${n}"/>`;
export const RESTART = '<w:vMerge w:val="restart"/>';
export const CONTINUE = "<w:vMerge/>";

const VIEW: ViewContext = {
  file: "f" as FileId,
  name: "tables.docx",
  draft: 0 as DraftRev,
  mode: "tracked",
  viewer: ACTOR,
  policy: POLICY,
  changedSinceBase: [],
};

/** Every block of the body as a read shows it, whole, as grids. */
export function blocksOf(state: DocState): readonly ProjectedBlock[] {
  return project(state, { scope: "body", limit: 500, budgetChars: 1_000_000, grid: true }, VIEW)
    .blocks;
}

export const rowsOf = (state: DocState): RowBlock[] =>
  blocksOf(state).filter((b): b is RowBlock => b.kind === "row");

/** Each row's cells' texts, as the grid names them. */
export function grid(state: DocState): string[][] {
  const blocks = blocksOf(state);
  const text = new Map(
    blocks
      .filter((b): b is TextBlock => b.kind !== "row" && "text" in b)
      .map((b) => [b.anchor, b.text]),
  );
  return rowsOf(state).map((row) =>
    row.cells.map((c) => c.map((a) => text.get(a) ?? "").join(" ")),
  );
}

/** The hard checks of a draft whose receipts declared what the session declares (session/write.ts). */
export function failures(
  base: DocState,
  out: { readonly next: DocState; readonly effect: OpEffect },
  mode: "tracked" | "direct",
): CheckResult[] {
  const draft = out.next;
  const declared = new Map(
    differences(byAnchor(shownStories(base) ?? []), byAnchor(shownStories(draft) ?? [])).map(
      (d) => [d.anchor, d.after?.text ?? null] as const,
    ),
  );
  const reshaped = new Set((out.effect.reshaped ?? []).map((x) => x.anchor));
  for (const b of tableBlocks(draft, reshaped, STAMP))
    if (!declared.has(b.anchor)) declared.set(b.anchor, b.text);
  const results = checkDraft(base, draft, [], {
    mode,
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared: [...declared].map(([anchor, text]) => ({ anchor, text })),
    parts: ["/word/document.xml" as never],
    decisions: [],
    comments: [],
  });
  return results.filter((x) => x.state === "fail");
}

/** An applied batch, reopened as the session reopens it. */
export function write(
  base: DocState,
  ops: readonly DocOp[],
  mode: "tracked" | "direct" = "tracked",
): { readonly next: DocState; readonly effect: OpEffect } {
  const out = applied(base, ops, mode);
  return { next: reopen(out.next), effect: out.effect };
}
