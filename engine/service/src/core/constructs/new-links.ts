// Links on words of a new block (NewBlock.links), found in the block's own text: each `expect` once, or the
// occurrence it names, apart from the others. A bookmark target must exist. And a note's or a fill's new blocks,
// which are paragraphs: `text` alone, since a NewBlock may also hold a table's `cells` or `rows`.
import type { RefusalReason } from "@agentic-office/contracts";
import type { LinkTarget, NewBlock } from "@agentic-office/types";
import { occurrences } from "../projection/span.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import { markupIn } from "../ops/text.ts";
import { bookmarkNames, nearest } from "./bookmarks.ts";
import { issue } from "./words.ts";

export type TextBlock = NewBlock & { readonly text: string };

/** Each block a paragraph whose text holds no token, or the first refusal. `path`: the blocks' path. */
export function textBlocks(
  blocks: readonly NewBlock[],
  index: number,
  path: string,
): Found<readonly TextBlock[]> {
  const out: TextBlock[] = [];
  for (const [k, b] of blocks.entries()) {
    if (b.text === undefined || b.cells !== undefined || b.rows !== undefined)
      return refuse(issue(`${path}[${k}]`, "is not a paragraph's `text`", "`text` alone"));
    const markup = markupIn(b.text, index, `${path}[${k}].text`, false, "");
    if (markup !== null) return refuse(markup);
    out.push({ ...b, text: b.text });
  }
  return found(out);
}

export interface LinkSpan {
  readonly from: number;
  readonly to: number;
  readonly target: LinkTarget;
}

function spanOf(
  text: string,
  expect: string,
  occurrence: number | undefined,
  path: string,
): LinkSpan["from"] | RefusalReason {
  const hits = occurrences(text, expect);
  if (hits.length === 0)
    return issue(
      `${path}.expect`,
      `"${expect}" is not in the block's text`,
      "words of the block's own text",
    );
  if (hits.length > 1 && occurrence === undefined)
    return issue(
      `${path}.occurrence`,
      `"${expect}" occurs ${hits.length} times`,
      "occurrence, 1-based",
    );
  const at = hits[(occurrence ?? 1) - 1];
  return at === undefined
    ? issue(`${path}.occurrence`, `there are ${hits.length} occurrences`, `1 to ${hits.length}`)
    : at;
}

/** Each block's link spans, in text order, or the first refusal. `path`: the blocks' path, "ops[0].blocks". */
export function resolveNewLinks(
  c: Context,
  blocks: readonly NewBlock[],
  path: string,
): { ok: true; spans: LinkSpan[][] } | { ok: false; reason: RefusalReason } {
  const names = bookmarkNames(c.wdoc);
  const spans: LinkSpan[][] = [];
  for (const [k, b] of blocks.entries()) {
    const out: LinkSpan[] = [];
    for (const [j, link] of (b.links ?? []).entries()) {
      const at = `${path}[${k}].links[${j}]`;
      const from = spanOf(b.text ?? "", link.expect, link.occurrence, at);
      if (typeof from !== "number") return { ok: false, reason: from };
      if ("bookmark" in link.target && !names.includes(link.target.bookmark))
        return {
          ok: false,
          reason: issue(
            `${at}.target.bookmark`,
            `the document has no bookmark named "${link.target.bookmark}"`,
            "the name of one of its bookmarks",
            nearest(link.target.bookmark, names),
          ),
        };
      const span = { from, to: from + link.expect.length, target: link.target };
      if (out.some((o) => o.from < span.to && span.from < o.to))
        return {
          ok: false,
          reason: issue(
            `${at}.expect`,
            "it overlaps another link of the block",
            "words apart from every other link",
          ),
        };
      out.push(span);
    }
    spans.push(out.sort((a, b) => a.from - b.from));
  }
  return { ok: true, spans };
}
