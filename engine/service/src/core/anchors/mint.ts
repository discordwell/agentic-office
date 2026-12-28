// Minting anchors. A document's first version gets them from its units' names (named.ts), and one read only for a
// compare draws them from Entropy; a block an operation creates gets one derived from the proposal, the operation and
// the block's index, so a replay mints it again. Either way a mint redraws until it misses every anchor the document
// has ever had.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  ANCHOR_ALPHABET,
  anchorWithCheck,
  type AnchorEntry,
  type AnchorId,
  type AnchorMap,
  type AnyAnchorEntry,
  type Entropy,
  type OpId,
  type ProposalId,
} from "@agentic-office/types";
import { pathKey } from "../projection/model.ts";
import { entriesAt } from "./bind.ts";
import { viewOf } from "../projection/view.ts";

/** A mint that misses this many times in a row has a broken source, not bad luck: 25 bits hold 33 million. */
const MAX_DRAWS = 1_000;

/** Five anchor characters from the low 25 bits. */
function body(bits: number): string {
  let out = "";
  for (let k = 4; k >= 0; k--) out += ANCHOR_ALPHABET[(bits >>> (5 * k)) & 31] ?? "0";
  return out;
}

/** The first of `bits`' draws that is none of `issued`. */
export function fresh(bits: (draw: number) => number, issued: ReadonlySet<AnchorId>): AnchorId {
  for (let draw = 0; draw < MAX_DRAWS; draw++) {
    const a = anchorWithCheck(body(bits(draw) & 0x1ffffff));
    if (!issued.has(a)) return a;
  }
  throw new Error(`no fresh anchor after ${MAX_DRAWS} draws: the source repeats`);
}

/** One anchor from Entropy, never one in `issued`. */
export function drawAnchor(entropy: Entropy, issued: ReadonlySet<AnchorId>): AnchorId {
  return fresh(() => {
    const b = entropy.bytes(4);
    return (((b[0] ?? 0) << 24) | ((b[1] ?? 0) << 16) | ((b[2] ?? 0) << 8) | (b[3] ?? 0)) >>> 0;
  }, issued);
}

/** Every anchor the map has ever issued: live and retired. */
export function issuedBy(map: AnchorMap<AnyAnchorEntry>): Set<AnchorId> {
  return new Set([...map.entries.map((e) => e.anchor), ...map.retired.map((r) => r.anchor)]);
}

/** One anchor drawn from Entropy for every block of every story: for a read that keeps none. */
export function mintInitialAnchors(doc: OpenDocument, entropy: Entropy): AnchorMap {
  const issued = new Set<AnchorId>();
  const entries: AnchorEntry[] = [];
  for (const story of viewOf(doc).stories) {
    for (const b of story.blocks) {
      const anchor = drawAnchor(entropy, issued);
      issued.add(anchor);
      entries.push({ anchor, scope: b.scope, path: b.path, kind: b.kind });
    }
  }
  return { entries, retired: [] };
}

/** FNV-1a over UTF-16 code units, then MurmurHash3's finalizer, so nearby inputs spread over all 32 bits. */
export function hash32(text: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  h ^= h >>> 16;
  h = Math.imul(h, 0x85ebca6b);
  h ^= h >>> 13;
  h = Math.imul(h, 0xc2b2ae35);
  h ^= h >>> 16;
  return h >>> 0;
}

/** The anchor of the index-th block that operation `op` of `proposal` creates. The same inputs give the same anchor. */
export function mintForOp(
  proposal: ProposalId,
  op: OpId,
  index: number,
  issued: ReadonlySet<AnchorId>,
): AnchorId {
  return fresh((draw) => hash32(`${proposal}\u0000${op}\u0000${index}\u0000${draw}`), issued);
}

/**
 * A map bound before cells had anchors with an anchor for each cell its document shows, derived from the cell's
 * row's anchor and its place, so every load of the map gives the same ones. Every anchor it had stays.
 */
export function withCellAnchors(doc: OpenDocument, map: AnchorMap): AnchorMap {
  const blocks = viewOf(doc).stories.flatMap((s) => s.blocks);
  const named = entriesAt(map.entries, blocks);
  if (blocks.every((b, k) => b.kind !== "cell" || named[k] !== undefined)) return map;
  const byPath = new Map(map.entries.map((e) => [pathKey(e.scope, e.path), e.anchor]));
  const missing = viewOf(doc).stories.flatMap((s) =>
    s.blocks.filter((b) => b.kind === "cell" && !byPath.has(pathKey(b.scope, b.path))),
  );
  if (missing.length === 0) return map;
  const issued = issuedBy(map);
  const added = missing.map((b): AnchorEntry => {
    const row = byPath.get(pathKey(b.scope, b.path.slice(0, -1))) ?? "";
    const anchor = mintForOp(`cells:${row}` as ProposalId, 0 as OpId, b.path.at(-1) ?? 0, issued);
    issued.add(anchor);
    return { anchor, scope: b.scope, path: b.path, kind: "cell" };
  });
  return { entries: [...map.entries, ...added], retired: map.retired };
}
