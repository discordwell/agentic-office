// set_box resolved: the text box's paragraphs that show words, those the op names, and the word regions that turn each
// into its new words, in every form the file holds the box in (projection/box-words.ts). A paragraph that holds more
// than text, as a field, a link or a picture, is refused: the box's line shows its words, not what they stand in. So
// are words another author's pending change holds. A header or footer that holds a drawing alone, as a letterhead, is
// closed to other edits, and its box's words can change.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { BoxWords, OpId, SetBox } from "@agentic-office/types";
import { wordDiff, type Region } from "../ops/diff.ts";
import { layoutOf, type Layout } from "../ops/layout.ts";
import { regionProblem } from "../ops/regions.ts";
import { found, notEditable, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import { boxForms, plainParts, UNQUOTABLE, type BoxPart } from "../projection/box-words.ts";
import { shutBox } from "../projection/policy.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import type { Named, WPara } from "../wml/index.ts";
import { issue, namedOf } from "./words.ts";

/** One paragraph of one form of the box, and what turns it into its new words. */
export interface BoxEdit {
  readonly para: WPara;
  readonly layout: Layout;
  readonly regions: readonly Region[];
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

function editOf(c: Context, t: Target, n: Named, part: BoxPart, text: string): Found<BoxEdit> {
  const layout = layoutOf(part.para, c.wdoc, (el) => n.name[el] === "w:t");
  const shown = layout?.text.replace(/[⇥↵]/gu, " ") ?? "";
  const lead = shown.length - shown.trimStart().length;
  if (layout === null || shown.trim() !== part.words)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `box ${t.anchor}` });
  const { regions } = wordDiff(part.words, lead, text, true);
  const problem = regionProblem(t, layout, regions, c.stamp);
  return problem === null ? found({ para: part.para, layout, regions }) : refuse(problem);
}

/** Why the op cannot write these words, or null. `at`: their path in the op. */
function wordsProblem(w: BoxWords, part: BoxPart | undefined, plain: boolean, at: string) {
  if (part === undefined || part.words !== w.was)
    return issue(
      `${at}.was`,
      `the text box's paragraph ${w.paragraph} reads ${part === undefined ? "nothing: it has fewer" : `"${part.words}"`}`,
      "the words of that paragraph as its line quotes them",
    );
  if (!plain)
    return issue(
      `${at}.paragraph`,
      `"${part.words}" stands with a field, a link, a picture or a table in the text box`,
      "a paragraph of the box that is text alone",
    );
  return UNQUOTABLE.test(w.text)
    ? issue(`${at}.text`, "it holds a tab, a line break or a sign the line writes otherwise", "words in one line")
    : null;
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
  const n = namedOf(c, t);
  if (n === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `box ${op.anchor}` });
  const forms = boxForms(n, c.wdoc, source.piece);
  const plain = new Set(plainParts(forms));
  const words = (forms[0] ?? []).map((p) => p.words);
  const now = [...words];
  const edits: BoxEdit[] = [];
  for (const [i, w] of op.words.entries()) {
    const k = w.paragraph - 1;
    const problem = wordsProblem(w, forms[0]?.[k], plain.has(k), `ops[${index}].words[${i}]`);
    if (problem !== null) return refuse(problem);
    now[k] = w.text.trim();
    for (const parts of forms) {
      const edit = editOf(c, t, n, parts[k] as BoxPart, w.text.trim());
      if (!edit.ok) return edit;
      if (edit.value.regions.length > 0) edits.push(edit.value);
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
    before: words.join("\n"),
    after: now.filter((x) => x !== "").join("\n"),
  });
}
