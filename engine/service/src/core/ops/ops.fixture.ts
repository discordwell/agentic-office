// What the operations' tests share: hand-written packages opened with anchors, one turn's context, the blocks a
// reader sees, and a write saved and reopened as DocSession.apply does before it calls the guard.
import type {
  ApplyContext,
  ApplyOutcome,
  DocPolicy,
  DocState,
  EffectDiff,
  OpEffect,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  DocOp,
  DraftRev,
  FileId,
  OpId,
  ProposalId,
  ToolActor,
  TurnStamp,
} from "@agentic-office/types";
import { mintInitialAnchors } from "../anchors/index.ts";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  packagePart,
  savePackage,
} from "../opc/index.ts";
import { project } from "../projection/index.ts";
import { docx, type FixtureParts } from "../wml/docx.fixture.ts";
import { entropy } from "../wml/seeded.fixture.ts";
import { atOnce } from "@agentic-office/contracts/turns";
import { storyPieces } from "../checks/structure.ts";
import { verifySteps } from "../guard/index.ts";
import { applyNumbered } from "./apply.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

export const STAMP: TurnStamp = {
  author: "ao agent (Mara Holtby)",
  date: "2026-11-20T09:00:00Z",
};
export const ACTOR: ToolActor = { principal: "user-dana", kind: "agent", author: STAMP.author };
export const POLICY: DocPolicy = {
  modeOf: () => "tracked",
  protectedParts: () => ["header", "footer"],
  docArm: () => CONTROL_SWITCHES,
  sheetView: () => CONTROL_SHEET_VIEW,
  sheetArm: () => CONTROL_SHEET_ARM,
  deckView: () => CONTROL_DECK_VIEW,
  deckArm: () => CONTROL_DECK_ARM,
  pdfView: () => CONTROL_PDF_VIEW,
  pdfArm: () => CONTROL_PDF_ARM,
  maxOpsPerTurn: 1000,
};

export function context(mode: "tracked" | "direct", firstOp = 1): ApplyContext {
  return {
    actor: ACTOR,
    mode,
    stamp: STAMP,
    proposal: "proposal-1" as ProposalId,
    firstOp: firstOp as OpId,
    policy: POLICY,
    displaced: [],
    draft: 1 as DraftRev,
  };
}

const VIEW: ViewContext = {
  file: "f" as FileId,
  name: "ops.docx",
  draft: 0 as DraftRev,
  mode: "tracked",
  viewer: ACTOR,
  policy: POLICY,
  changedSinceBase: [],
};

export function openBytes(bytes: Uint8Array): DocState {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(11)) };
}

export const open = (parts: FixtureParts): DocState => openBytes(docx(parts));

/** The text blocks of a story, in order. */
export function texts(state: DocState, scope: "body" | "fn" = "body"): TextBlock[] {
  return project(state, { scope, limit: 500, budgetChars: 1_000_000 }, VIEW).blocks.filter(
    (b): b is TextBlock => "text" in b,
  );
}

export function anchorOf(state: DocState, text: string): AnchorId {
  const hit = texts(state).find((b) => b.text.includes(text));
  if (hit === undefined) throw new Error(`no block holds ${JSON.stringify(text)}`);
  return hit.anchor;
}

export function apply(
  state: DocState,
  ops: readonly DocOp[],
  mode: "tracked" | "direct" = "tracked",
): ApplyOutcome {
  const ctx = context(mode);
  return applyNumbered(state, ops.map((op, k) => ({ op, id: (ctx.firstOp + k) as OpId })), ctx).outcome;
}

export function applied(
  state: DocState,
  ops: readonly DocOp[],
  mode: "tracked" | "direct" = "tracked",
): Extract<ApplyOutcome, { ok: true }> {
  const r = apply(state, ops, mode);
  if (!r.ok) throw new Error(`refused: ${JSON.stringify(r.reason)}`);
  return r;
}

/** The draft saved and opened again, with the anchors the write declared. */
export function reopen(state: DocState): DocState {
  const opened = openPackage(savePackage(state.doc), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: state.anchors };
}

/** What the effect guard finds in a write opened again. */
export const undeclared = (before: DocState, next: DocState, effect: OpEffect): readonly EffectDiff[] => atOnce(verifySteps(before, next, effect));

/** Each story's paragraphs, runs and properties as the honesty check reads them, without the token indexes a split run moves. */
export const prints = (state: DocState): string[][] =>
  storyPieces(state).map((s) => s.pieces.flatMap(s.printsOf).map((y) => `${y.what}:${y.text}`));

export function mainXml(state: DocState): string {
  return packagePart(state.doc, mainDocumentPart(state.doc))?.xml?.text ?? "";
}
