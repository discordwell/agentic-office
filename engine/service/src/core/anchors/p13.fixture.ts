// The anchor properties as functions of their run counts. Each returns what went wrong; an empty list is a pass.
import type { OpEffect } from "@agentic-office/contracts";
import {
  checkAnchor,
  type AnchorEntry,
  type AnchorId,
  type AnchorMap,
  type DraftRev,
  type Entropy,
  type OpId,
  type ProposalId,
} from "@agentic-office/types";
import { entropy, random } from "../wml/seeded.fixture.ts";
import { anchorFate, drawAnchor, inheritAnchors, issuedBy, mintForOp } from "./index.ts";

/** `mints` draws from one seeded source: every one fresh and valid. */
export function drawProblems(mints: number): string[] {
  const issued = new Set<AnchorId>();
  const e = entropy(20261120);
  const out: string[] = [];
  for (let k = 0; k < mints; k++) {
    const a = drawAnchor(e, issued);
    if (issued.has(a)) out.push(`draw ${k} repeated ${a}`);
    if (!checkAnchor(a).ok) out.push(`draw ${k} gave ${a}, which fails its check`);
    issued.add(a);
  }
  return out;
}

const PROPOSAL = "proposal-7" as ProposalId;
const opOf = (k: number): OpId => (Math.floor(k / 10) + 1) as OpId;

/** `mints` blocks of operations: every anchor fresh and valid, and a replay mints the same ones. */
export function opMintProblems(mints: number): string[] {
  const issued = new Set<AnchorId>();
  const minted: AnchorId[] = [];
  const out: string[] = [];
  for (let k = 0; k < mints; k++) {
    const a = mintForOp(PROPOSAL, opOf(k), k % 10, issued);
    if (issued.has(a) || !checkAnchor(a).ok) out.push(`op mint ${k} gave ${a}`);
    issued.add(a);
    minted.push(a);
  }
  const again = new Set<AnchorId>();
  for (let k = 0; k < Math.min(mints, 1_000); k++) {
    const a = mintForOp(PROPOSAL, opOf(k), k % 10, again);
    again.add(a);
    if (a !== minted[k]) out.push(`the replay of op mint ${k} gave ${a}, not ${minted[k]}`);
  }
  return out;
}

/** A random story: paragraphs, and tables whose cells hold paragraphs, with logical paths. */
export function randomMap(r: () => number, e: Entropy): AnchorMap {
  const issued = new Set<AnchorId>();
  const entries: AnchorEntry[] = [];
  const add = (path: number[], kind: AnchorEntry["kind"]): void => {
    const anchor = drawAnchor(e, issued);
    issued.add(anchor);
    entries.push({ anchor, scope: "body", path, kind });
  };
  const top = 3 + Math.floor(r() * 12);
  for (let k = 0; k < top; k++) {
    if (r() < 0.2) {
      add([k], "table");
      for (let row = 0; row < 2; row++) {
        add([k, row], "row");
        for (let c = 0; c < 2; c++)
          for (let j = 0; j < 1 + Math.floor(r() * 2); j++) add([k, row, c, j], "paragraph");
      }
    } else add([k], r() < 0.2 ? "heading" : "paragraph");
  }
  return { entries, retired: [] };
}

function batch(
  r: () => number,
  parent: AnchorMap,
  run: number,
): { effect: OpEffect; deleted: Set<AnchorId> } {
  const texts = parent.entries.filter((x) => x.kind === "paragraph" || x.kind === "heading");
  const deleted = new Set(texts.filter(() => r() < 0.2).map((x) => x.anchor));
  const issued = issuedBy(parent);
  // An insert may follow a block the same batch deletes.
  const inserted = texts
    .filter(() => r() < 0.2)
    .map((x, i) => ({
      op: 2 as OpId,
      anchor: mintForOp(`p${run}` as ProposalId, 2 as OpId, i, issued),
      afterAnchor: x.anchor,
      text: "new",
    }));
  const effect: OpEffect = {
    changed: [],
    inserted,
    deleted: [...deleted].map((anchor) => ({ op: 1 as OpId, anchor, text: "" })),
    revisions: [],
    comments: [],
    formatted: [],
    constructs: [],
    parts: [],
  };
  return { effect, deleted };
}

function pathProblems(next: AnchorMap): string[] {
  const siblings = new Map<string, number[]>();
  for (const x of next.entries) {
    const up = x.path.slice(0, -1).join(".");
    siblings.set(up, [...(siblings.get(up) ?? []), x.path.at(-1) ?? -1]);
  }
  return [...siblings]
    .filter(([, ix]) => [...ix].sort((a, b) => a - b).some((v, i) => v !== i))
    .map(([up]) => `the blocks under [${up}] are not numbered 0 to n-1`);
}

/**
 * `runs` random batches: untouched blocks keep their anchors, deleted ones retire, and the map's order is the
 * document's, each inserted block right after the block it follows, or in its place when the batch deleted that one.
 */
export function inheritProblems(runs: number): string[] {
  const r = random(7);
  const out: string[] = [];
  for (let run = 0; run < runs; run++) {
    const parent = randomMap(r, entropy(run));
    const { effect, deleted } = batch(r, parent, run);
    const next = inheritAnchors(parent, effect, 3 as DraftRev);
    const live = new Map(next.entries.map((x) => [x.anchor, x]));
    for (const x of parent.entries) {
      const fate = anchorFate(x.anchor, next, new Map());
      if (
        deleted.has(x.anchor) &&
        JSON.stringify(fate) !== '{"fate":"deleted","byOp":1,"inDraft":3}'
      )
        out.push(`run ${run}: deleted {${x.anchor}} has fate ${JSON.stringify(fate)}`);
      if (!deleted.has(x.anchor) && live.get(x.anchor)?.kind !== x.kind)
        out.push(`run ${run}: untouched {${x.anchor}} lost its anchor`);
    }
    // randomMap writes the entries in document order.
    const follows = new Map(effect.inserted.map((ins) => [ins.afterAnchor, ins.anchor]));
    const document = parent.entries
      .flatMap((x) => {
        const ins = follows.get(x.anchor);
        return ins === undefined ? [x.anchor] : [x.anchor, ins];
      })
      .filter((a) => !deleted.has(a));
    const order = next.entries.map((x) => x.anchor);
    if (order.join() !== document.join())
      out.push(
        `run ${run}: the map's order ${order.join()} is not the document's ${document.join()}`,
      );
    out.push(...pathProblems(next).map((p) => `run ${run}: ${p}`));
  }
  return out;
}
