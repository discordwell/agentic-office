// T1 edit-by-text: an edit with no anchor names its block by `expect`, through the one search path, search() of
// core/projection, folded as doc.search folds unless `exact`, over every part doc.search reads. Exactly one
// occurrence in the whole document fills the anchor; none and several are refused, since only the agent can choose.
// It does not go through doc.search's handler, which would record its refusals under doc.search.
import type {
  DocState,
  ReceiptNote,
  RefusalReason,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import { closestMiss, foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId } from "@agentic-office/types";
import { search } from "../../core/projection/index.ts";

export type Found =
  | {
      readonly ok: true;
      readonly anchor: AnchorId;
      readonly note: Extract<ReceiptNote, { note: "found_by_text" }>;
    }
  | { readonly ok: false; readonly reason: RefusalReason };

/** How many folded characters of `expect` a miss's text holds from either end. */
function matched(text: string, expect: string): number {
  const a = foldMap(text).folded;
  const b = foldMap(expect).folded;
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
  let suf = 0;
  while (suf < a.length && suf < b.length && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
  return Math.max(pre, suf);
}

/** The block text nearest to `expect` in the searched blocks, as expected_text_mismatch gives it; the first on a tie. */
function closestIn(
  blocks: readonly TextBlock[],
  expect: string,
): Extract<RefusalReason, { code: "text_not_found" }>["closest"] {
  let best: { anchor: AnchorId; text: string; differs: string; score: number } | null = null;
  for (const b of blocks) {
    const miss = closestMiss(b.text, expect);
    if (miss === null) continue;
    const score = matched(miss.text, expect);
    if (best === null || score > best.score) best = { anchor: b.anchor, ...miss, score };
  }
  return best === null ? null : { anchor: best.anchor, text: best.text, differs: best.differs };
}

/** The block of edit `index`, which names no anchor, by its expect. `blocks`: every block search reads. */
export function findByText(
  state: DocState,
  view: ViewContext,
  blocks: () => readonly TextBlock[],
  item: { readonly expect: string; readonly exact?: boolean },
  index: number,
): Found {
  if (item.expect === "")
    return {
      ok: false,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: `edits[${index}].expect`,
            problem: "empty, with no anchor",
            expected: "the text the user quoted, which must occur once in the document",
            didYouMean: null,
          },
        ],
      },
    };
  const query = { text: item.expect, ...(item.exact === true ? { exact: true } : {}) };
  const out = search(state, query, { limit: Number.MAX_SAFE_INTEGER }, view);
  const [only] = out.hits;
  if (out.total === 1 && only !== undefined)
    return {
      ok: true,
      anchor: only.anchor,
      note: { note: "found_by_text", expect: item.expect, anchor: only.anchor, place: only.place },
    };
  if (out.total === 0)
    return {
      ok: false,
      reason: {
        code: "text_not_found",
        index,
        expect: item.expect,
        closest: closestIn(blocks(), item.expect),
        notSearched: out.notSearched.reduce((n, u) => n + u.count, 0),
      },
    };
  return {
    ok: false,
    reason: {
      code: "text_matches_several",
      index,
      expect: item.expect,
      candidates: out.hits.map((h) => ({
        anchor: h.anchor,
        occurrence: h.occurrence,
        place: h.place,
        text: `${h.before}${h.match}${h.after}`,
      })),
    },
  };
}
