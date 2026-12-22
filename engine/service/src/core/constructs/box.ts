// set_box resolved: the text box's paragraphs that show words, those the op names, and the word regions that turn each
// into its new words, in every form the file holds the box in (projection/box-words.ts). A link there keeps its place
// among the words and takes new words and another address; one is neither made nor taken off. A paragraph that holds
// more than text and links, as a field or a picture, is refused: the box's line shows its words, not what they stand
// in. So are words another author's pending change holds. A header or footer that holds a drawing alone, as a letterhead, is
// closed to other edits, and its box's words can change.
import type { ReceiptNote } from "@agentic-office/contracts";
import { linkedWords, targetsIn, wordsAlone, type LinkedWords } from "@agentic-office/contracts/marks";
import type { BoxWords, LinkTarget, OpId, SetBox } from "@agentic-office/types";
import { wordDiff, type Region } from "../ops/diff.ts";
import { layoutOf, type Layout } from "../ops/layout.ts";
import { regionProblem } from "../ops/regions.ts";
import { found, notEditable, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import { boxForms, plainParts, UNQUOTABLE, type BoxPart } from "../projection/box-words.ts";
import { shutBox } from "../projection/policy.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import type { Named, WPara } from "../wml/index.ts";
import { targetOf, type LinkPiece } from "./link-tags.ts";
import { issue } from "./words.ts";
import { targetProblem } from "./wrap.ts";

/** One paragraph of one form of the box, and what turns it into its new words. */
export interface BoxEdit {
  readonly para: WPara;
  readonly layout: Layout;
  readonly regions: readonly Region[];
  /** Its links that lead elsewhere then. */
  readonly led: readonly { readonly link: LinkPiece; readonly target: LinkTarget }[];
}

export interface BoxPlan {
  readonly k: "box";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  readonly edits: readonly BoxEdit[];
  /** The box's words before and after, a line each. */
  readonly before: string;
  readonly after: string;
}

/** The words outside every link and in each, in turn: outside, a link's, outside, the next link's, …, outside. */
function inTurn(text: string): LinkedWords[] {
  const none: LinkedWords = { words: "", target: null };
  const out = [none];
  for (const s of linkedWords(text))
    if (s.target === null) out[out.length - 1] = s;
    else out.push(s, none);
  return out;
}

/** The regions that turn the words `was`, which start at `lead`, into `now`, each link's words staying in it. */
function regionsOf(was: string, now: string, lead: number): Region[] {
  const to = inTurn(now);
  let end = lead;
  return inTurn(was).flatMap(({ words, target }, k) => {
    const from = end;
    end += words.length;
    const text = to[k]?.words ?? "";
    const { regions } = wordDiff(words, from, text, true);
    // Words put in at a link's edge would stand beside it.
    const edge = regions.some((r) => r.from === r.to && (r.from === from || r.to === end));
    return target !== null && edge ? [{ from, to: end, text }] : regions;
  });
}

const startOf = (text: string): number => text.length - text.trimStart().length;

function editOf(c: Context, t: Target, n: Named, part: BoxPart, text: string): Found<BoxEdit> {
  const layout = layoutOf(part.para, c.wdoc, (el) => n.name[el] === "w:t");
  const shown = layout?.text.replace(/[⇥↵]/gu, " ") ?? "";
  const words = wordsAlone(part.words);
  if (layout === null || shown.trim() !== words.trim())
    return refuse({ code: "core_fault", guard: "post_write_check", id: `box ${t.anchor}` });
  const regions = regionsOf(part.words, text, startOf(shown) - startOf(words));
  const problem = regionProblem(t, layout, regions, c.stamp);
  if (problem !== null) return refuse(problem);
  const to = targetsIn(text);
  const led = part.links.flatMap((link, k) => {
    const target = to[k];
    return target === undefined || target === link.target ? [] : [{ link, target: targetOf(target) }];
  });
  return found({ para: part.para, layout, regions, led });
}

/** Why the op cannot write these words, or null. `at`: their path in the op. */
function wordsProblem(c: Context, w: BoxWords, part: BoxPart | undefined, plain: boolean, at: string) {
  if (part === undefined || part.words !== w.was)
    return issue(
      `${at}.was`,
      `the text box's paragraph ${w.paragraph} reads ${part === undefined ? "nothing: it has fewer" : `"${part.words}"`}`,
      "the words of that paragraph as its line quotes them",
    );
  if (!plain)
    return issue(
      `${at}.paragraph`,
      `"${part.words}" stands with a field, a picture or a table in the text box`,
      "a paragraph of the box that is text and links alone",
    );
  if (UNQUOTABLE.test(w.text))
    return issue(`${at}.text`, "it holds a tab, a line break or a sign the line writes otherwise", "words in one line");
  const [had, has] = [targetsIn(w.was), targetsIn(w.text)];
  if (w.text !== "" && had.length !== has.length)
    return issue(
      `${at}.text`,
      `it holds ${has.length} links, and the paragraph ${had.length}`,
      "each link of the paragraph, as [words](address), and no other",
    );
  const led = has.filter((x, k) => x !== had[k]).map((x) => targetProblem(c, targetOf(x), at));
  return led.find((x) => x !== null) ?? null;
}

export function resolveBox(c: Context, op: SetBox, index: number, id: OpId): Found<BoxPlan> {
  const at = c.bound.at.get(op.anchor);
  const story = at === undefined ? undefined : c.bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  const source = block?.source;
  if (at === undefined || story === undefined || block === undefined || source?.k !== "object")
    return refuse(issue(`ops[${index}].anchor`, `{${op.anchor}} is no text box`, "a text box's anchor"));
  const t: Target = { anchor: op.anchor, story, index: at.block, block };
  const stop = shutBox(t.story.story, c.parts) ? notEditable(c, t) : unsafeShape(c.state, op.anchor);
  if (stop !== null) return refuse(stop);
  const held = c.wdoc.stories.find((x) => x.scope === block.scope);
  if (held === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `box ${op.anchor}` });
  const n = held.named;
  const forms = boxForms(held, c.wdoc, source.piece);
  const plain = new Set(plainParts(forms));
  const words = (forms[0] ?? []).map((p) => p.words);
  const now = [...words];
  const edits: BoxEdit[] = [];
  for (const [i, w] of op.words.entries()) {
    const k = w.paragraph - 1;
    const problem = wordsProblem(c, w, forms[0]?.[k], plain.has(k), `ops[${index}].words[${i}]`);
    if (problem !== null) return refuse(problem);
    now[k] = w.text.trim();
    for (const parts of forms) {
      const edit = editOf(c, t, n, parts[k] as BoxPart, w.text.trim());
      if (!edit.ok) return edit;
      if (edit.value.regions.length + edit.value.led.length > 0) edits.push(edit.value);
    }
  }
  if (edits.length === 0) return refuse({ code: "no_change", index, why: "same_text" });
  return found({
    k: "box",
    index,
    op: id,
    notes: [],
    target: t,
    n,
    edits,
    before: words.map(wordsAlone).join("\n"),
    after: now
      .map(wordsAlone)
      .filter((x) => x !== "")
      .join("\n"),
  });
}
