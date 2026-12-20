// A deck write's texts in the one notation of contracts/src/marks: a quote is read as its match text, new text as its
// match text with the spans it marks. A link the quote does not hold is refused, as a write adds no link. The marks a
// line leaves unprinted are the view's own (core/pieces).
import type { InlineToken, Mark, RefusalReason } from "@agentic-office/contracts";
import { dropOf, quoteOf, writtenOf } from "@agentic-office/contracts/marks";
import type { MarkSpan } from "@agentic-office/types";
import { textClasses } from "../pieces/classes.ts";
import { shapeClasses } from "../pieces/shapes.ts";
import { paragraphTokens } from "../pieces/text.ts";
import { givenMarks, unitKey, type ViewEnv } from "../pieces/views.ts";
import { effectiveRun, type ParagraphModel } from "../pml/index.ts";
import type { BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

export interface Written {
  readonly text: string;
  /** Spans covering all of the text when any mark was sent, else none. */
  readonly marks: readonly MarkSpan[];
}

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

export function quote(
  text: string,
  path: string,
): { ok: true; text: string } | { ok: false; reason: RefusalReason } {
  const q = quoteOf(text, path);
  return q.ok
    ? { ok: true, text: q.value }
    : { ok: false, reason: { code: "invalid_input", issues: [q.issue] } };
}

function exactly(text: string, spans: readonly MarkSpan[]): MarkSpan[] {
  const out: MarkSpan[] = [];
  let at = 0;
  for (const s of spans) {
    if (s.from > at) out.push({ from: at, to: s.from, marks: [] });
    out.push(s);
    at = s.to;
  }
  if (at < text.length) out.push({ from: at, to: text.length, marks: [] });
  return out;
}

/** New text with its spans; `quoted` is the quote it replaces, whose marks and links count too. */
export function written(
  text: string,
  path: string,
  quoted: string | null,
): { ok: true; value: Written } | { ok: false; reason: RefusalReason } {
  const w = writtenOf(text, path);
  if (!w.ok) return { ok: false, reason: { code: "invalid_input", issues: [w.issue] } };
  const q = quoted === null ? null : writtenOf(quoted, path);
  const links = q?.ok === true ? q.value.links : [];
  const added = w.value.links.find((l) => !links.includes(l));
  if (added !== undefined)
    return {
      ok: false,
      reason: invalid(
        path,
        `a link to ${added} that the text it replaces does not hold`,
        "the text without new links: a write keeps the links it replaces and adds none",
      ),
    };
  const marked = w.value.marks.length > 0 || (q?.ok === true && q.value.marks.length > 0);
  // ⇥ is the sign a read prints for a tab; a deck's text holds the tab itself, one character for one.
  const tabbed = w.value.text.replaceAll("⇥", "\t");
  return {
    ok: true,
    value: { text: tabbed, marks: marked ? exactly(tabbed, w.value.marks) : [] },
  };
}

const envs = new WeakMap<DeckWork, ViewEnv>();

/** The view's environment for the marks a line leaves unprinted, without its departures. */
function envOf(w: DeckWork): ViewEnv {
  const hit = envs.get(w);
  if (hit !== undefined) return hit;
  const classes = textClasses(w.state.deck);
  const env: ViewEnv = {
    state: w.state,
    bound: w.bound,
    classesOn: w.ctx.classes,
    geometry: "flags",
    classes,
    shapes: w.ctx.classes
      ? shapeClasses(w.state.deck, new Set(classes.classes.map((c) => c.id)))
      : [],
    departures: [],
    members: new Map(
      classes.members.map((m) => [unitKey(m.slideIndex, m.at, m.paragraph), m] as const),
    ),
    twins: new Map(),
  };
  envs.set(w, env);
  return env;
}

/** The paragraph's tokens as the line prints them, and the marks the line leaves unprinted. */
export function lineOf(
  w: DeckWork,
  loc: BodyLoc,
  p: number,
  para: ParagraphModel,
): { inline: InlineToken[]; drop: Mark[] } {
  const inline = paragraphTokens(w.state.doc, w.state.deck, loc.slide, loc.at, p, para);
  return { inline, drop: dropOf(inline, givenMarks(envOf(w), loc.index, loc.at, p)) };
}

/** The marks the line of paragraph `p` of the body leaves unprinted; null past its last paragraph. */
export function givenAt(w: DeckWork, loc: BodyLoc, p: number): Mark[] | null {
  const para = loc.body.paragraphs[p];
  return para === undefined ? null : lineOf(w, loc, p, para).drop;
}

/** The six marks run `run` of paragraph `p` shows; a run index past the last names the end mark. */
export function runMarks(
  w: DeckWork,
  loc: BodyLoc,
  p: number,
  para: ParagraphModel,
  run: number | null,
): Mark[] {
  const i = run ?? para.runs.length;
  const look = effectiveRun(w.state.deck, loc.slide, loc.at, p, i);
  const r = para.runs[i];
  const props = r !== undefined && "props" in r ? r.props : (para.end ?? {});
  const out: Mark[] = [];
  if (look.bold) out.push("b");
  if (look.italic) out.push("i");
  if (props.underline !== undefined && props.underline !== "none") out.push("u");
  if (props.strike !== undefined && props.strike !== "noStrike") out.push("s");
  if ((props.baseline ?? 0) > 0) out.push("sup");
  if ((props.baseline ?? 0) < 0) out.push("sub");
  return out;
}
