// Content controls of a Word form that show one answer and store another, as a script leaves them that writes their words
// alone: a tick box by its sign and its state, a choice that its list does not offer, a date by its words and the day
// it stores, and an answer that the control still takes for its own prompt.
import type { OpenDocument } from "@agentic-office/contracts";
import { child, controlProps, viewOf, wVal, type ControlProps, type Named } from "../../core/index.ts";
import { dateOf } from "../../core/constructs/date.ts";
import { answerAt } from "./word-answers.ts";
import { allWords, over, tokensOf, wordsAt } from "./word-tokens.ts";

/** The signs of a ticked and of an empty box that people and programs write, whatever the control's own are. */
const TICKED = /^[☑☒✓✔✗✘🗹🗷]$/u;
const EMPTY = /^[☐□◻]$/u;
const SIGNS = /[☑☒✓✔✗✘🗹🗷☐□◻]/u;

export interface ControlOff {
  /** What tells the control from the others of its file. */
  readonly key: string;
  readonly what: "box" | "choice" | "day" | "prompt";
  readonly shows: string;
  /** What asks for it; "" where nothing does. */
  readonly asked: string;
  /** What it stores in the place of what it shows: a box's state, a list's choices, a line each, a date's day as 2026-03-04, the prompt. */
  readonly holds: string;
}

/** What a tick box stands by: the words after it in its line up to the next box, or those before it. */
function byBox(n: Named, at: number): string {
  const line = over(n, at, "w:p");
  if (line < 0) return "";
  const parts = wordsAt(n, line).split(SIGNS).map((w) => w.trim());
  const nth = tokensOf(n, "w:sdt", line).filter((s) => s < at && controlProps(n, s).box !== null).length;
  return [parts[nth + 1], parts[nth]].find((w) => w !== undefined && /\p{L}/u.test(w)) ?? "";
}

function boxOff(n: Named, at: number, { box, content }: ControlProps): Pick<ControlOff, "what" | "shows" | "asked" | "holds"> | null {
  if (box === null || content < 0) return null;
  const sign = allWords(n, content).trim();
  const shown = sign === box.on || TICKED.test(sign) ? true : sign === box.off || EMPTY.test(sign) ? false : null;
  // A control whose two signs are one, or whose sign for "empty" is a tick, shows what its maker meant by them.
  if (shown === null || box.on === box.off || shown === box.checked || (sign === box.off && TICKED.test(sign))) return null;
  return { what: "box", shows: sign, asked: byBox(n, at), holds: box.checked ? "ticked" : "not ticked" };
}

function answerOff(n: Named, at: number, props: ControlProps): Pick<ControlOff, "what" | "shows" | "asked" | "holds"> | null {
  const answer = answerAt(n, at);
  if (answer === null || answer.open) return null;
  const { shows, asked } = answer;
  if (props.kind === "drop_down") {
    const choices = props.items.map((i) => i.display.trim()).filter((w) => w !== "");
    return choices.length === 0 || choices.includes(shows.trim()) ? null : { what: "choice", shows, asked, holds: choices.join("\n") };
  }
  const { date } = props;
  if (date === null || date.full === null || date.format === null) return null;
  const control = { format: date.format, lid: date.lid };
  const [read, stored] = [dateOf(shows, control), /^\d{4}-\d{2}-\d{2}/u.exec(date.full)?.[0]];
  if (read === null || stored === undefined || read.full.startsWith(stored)) return null;
  return { what: "day", shows, asked, holds: stored };
}

const keyOf = (n: Named, props: ControlProps): string => {
  const id = props.pr < 0 ? -1 : child(n, props.pr, "w:id");
  return (id < 0 ? null : wVal(n, id)) ?? props.tag ?? props.title ?? "";
};

const controls = (doc: OpenDocument): { readonly n: Named; readonly at: number; readonly props: ControlProps }[] =>
  viewOf(doc).wdoc.stories.flatMap(({ named: n, scope }) => (scope === "cmt" ? [] : tokensOf(n, "w:sdt").map((at) => ({ n, at, props: controlProps(n, at) }))));

const offIn = (doc: OpenDocument): ControlOff[] =>
  controls(doc).flatMap(({ n, at, props }) => {
    const off = boxOff(n, at, props) ?? answerOff(n, at, props);
    return off === null ? [] : [{ key: keyOf(n, props), ...off }];
  });

/** The answers that took the place of a control's prompt and that the control still takes for it. */
function asPrompts(was: OpenDocument, now: OpenDocument): ControlOff[] {
  const prompts = new Map(controls(was).flatMap(({ n, at, props }) => {
    const a = answerAt(n, at);
    return a === null || !a.open || keyOf(n, props) === "" ? [] : [[a.key, a.shows] as const];
  }));
  return controls(now).flatMap(({ n, at }) => {
    const a = answerAt(n, at);
    const prompt = a === null ? undefined : prompts.get(a.key);
    return a === null || !a.open || prompt === undefined || prompt === a.shows ? [] : [{ key: a.key, what: "prompt" as const, shows: a.shows, asked: a.asked, holds: prompt }];
  });
}

/** The controls that show one thing and store another, those left out that did so in the file as it was. */
export function controlsOff(was: OpenDocument | null, now: OpenDocument): ControlOff[] {
  const sign = (o: ControlOff): string => [o.key, o.what, o.shows, o.holds].join("\n");
  const had = new Set(was === null ? [] : offIn(was).map(sign));
  return [...offIn(now).filter((o) => !had.has(sign(o))), ...(was === null ? [] : asPrompts(was, now))];
}
