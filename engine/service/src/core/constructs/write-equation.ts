// An EquationPlan written. In place, each m:t whose text changed takes its new text, every other element of the
// equation as it was: in direct mode, and in the turn's own insertion. Tracked, Word marks only the changed characters
// inside an equation, so a changed run is cut at the words that changed (ops/diff.ts, as body text is): its old words
// go in a w:del and its new ones in a w:ins, each in a run with the run's properties, inside the equation (ECMA-376
// Part 1 17.13.5.14: a w:ins or w:del holds math runs), and a deleted math run keeps m:t, as Word reads it. In another
// author's insertion, our deletion nests in theirs and our insertion goes between its two halves or beside it, as body
// text does (revisions/write/paragraph.ts); a direct save there is refused (equation.ts). The block's text takes the
// equation's new token.
import type { TurnStamp } from "@agentic-office/types";
import { equationLabel } from "@agentic-office/contracts/marks";
import { wordRegions } from "../ops/diff.ts";
import { layoutOf } from "../ops/layout.ts";
import { ownBy } from "../ops/targets.ts";
import { atomToken } from "../projection/coverage.ts";
import type { RevisionIds } from "../revisions/write/ids.ts";
import { closeRevision, openRevision, reopenTags, wAt, type W } from "../revisions/write/xml.ts";
import { formOf } from "../wml/math.ts";
import type { Named, Revision } from "../wml/index.ts";
import { text } from "../wml/names.ts";
import {
  childElements,
  elementRange,
  escapeText,
  tagName,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import type { EquationPlan } from "./equation.ts";
import type { ConstructState } from "./host.ts";

const textXml = (tag: string, words: string): string =>
  `<${tag} xml:space="preserve">${escapeText(words)}</${tag}>`;

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

const isProps = (n: Named, el: number): boolean => (n.name[el] ?? "").endsWith("rPr");

const TEXTS = new Set(["m:t", "w:t", "w:delText"]);

/** True when element `el` or anything in it holds text. */
function holdsText(n: Named, el: number): boolean {
  for (let i = el; i <= (n.t.pair[el] ?? el); i++)
    if (TEXTS.has(n.name[i] ?? "") && n.t.kind[i] === TOKEN.start && text(n, i) !== "") return true;
  return false;
}

/** What one run's tracked edit writes: the run's new markup, and insertions that go just outside theirs. */
interface RunEdit {
  readonly xml: string;
  readonly before: string[];
  readonly after: string[];
}

interface RunContext {
  readonly n: Named;
  readonly w: W;
  readonly ids: RevisionIds;
  readonly stamp: TurnStamp;
  /** Another author's insertion the run is in, or null. */
  readonly theirs: Revision | null;
}

/** Whether their insertion holds text in siblings before and after the run. */
function theirSides(c: RunContext, run: number): { before: boolean; after: boolean } {
  if (c.theirs === null) return { before: false, after: false };
  const kids = childElements(c.n.t, c.theirs.at);
  const at = kids.indexOf(run);
  return {
    before: kids.slice(0, at).some((k) => holdsText(c.n, k)),
    after: kids.slice(at + 1).some((k) => holdsText(c.n, k)),
  };
}

/**
 * The run with each changed text cut at its changed words: kept words in runs as they were, old ones deleted, new ones
 * inserted, each run with the run's start tag and properties. `now`: the new text of each changed m:t. New words in
 * their insertion close it before them and open its second half after them, or go beside it where none of it is on one
 * side.
 */
function trackedRun(c: RunContext, run: number, now: ReadonlyMap<number, string>): RunEdit {
  const { n, w, ids, stamp, theirs } = c;
  const t = n.t;
  const kids = childElements(t, run);
  const props = kids.filter((k) => isProps(n, k)).map((k) => source(n, k));
  const body = (inner: string): string =>
    `${tokenText(t, run)}${props.join("")}${inner}${tokenText(t, t.pair[run] ?? run)}`;
  const wrap = (tag: "ins" | "del", inner: string): string =>
    `${openRevision(w, tag, ids, stamp)}${body(inner)}${closeRevision(w, tag)}`;
  const content = kids.filter((k) => !isProps(n, k));
  const sides = theirSides(c, run);
  const out: string[] = [];
  const edit: RunEdit = { xml: "", before: [], after: [] };
  let plain = "";
  const flush = (): void => {
    if (plain !== "") out.push(body(plain));
    plain = "";
  };
  content.forEach((el, k) => {
    const next = now.get(el);
    if (next === undefined) {
      plain += source(n, el);
      return;
    }
    const old = text(n, el);
    const tag = tagName(t, el);
    let at = 0;
    for (const r of wordRegions(old, 0, next, true)) {
      if (r.from > at) plain += textXml(tag, old.slice(at, r.from));
      flush();
      if (r.to > r.from) out.push(wrap("del", textXml(tag, old.slice(r.from, r.to))));
      at = r.to;
      if (r.text === "") continue;
      const ins = wrap("ins", textXml(tag, r.text));
      const before = sides.before || r.to > 0 || content.slice(0, k).some((x) => holdsText(n, x));
      const after =
        sides.after || r.to < old.length || content.slice(k + 1).some((x) => holdsText(n, x));
      if (theirs === null) out.push(ins);
      else if (!after) edit.after.push(ins);
      else if (!before) edit.before.push(ins);
      else
        out.push(
          `</${tagName(t, theirs.at)}>${ins}${reopenTags(t, [theirs.at], () => ids.unrecorded())}`,
        );
    }
    if (at < old.length) plain += textXml(tag, old.slice(at));
  });
  flush();
  return { ...edit, xml: out.join("") };
}

export function writeEquation(s: ConstructState, plan: EquationPlan): void {
  const { n, piece, para, target } = plan;
  const part = target.story.story.part;
  const { ids, ctx } = s.host;
  const own = ownBy(ctx.stamp);
  const splices = s.host.part(part).splices;
  const runs = new Map<number, { theirs: Revision | null; now: Map<number, string> }>();
  plan.parts.forEach((p, k) => {
    const next = plan.texts[k] ?? p.text;
    if (p.sign || next === p.text) return;
    const theirs = p.revs.find((r) => !own(r)) ?? null;
    if (plan.own || (theirs === null && (ctx.mode !== "tracked" || p.revs.length > 0))) {
      splices.push({ ...elementRange(n.t, p.el), text: textXml(tagName(n.t, p.el), next) });
      return;
    }
    const run = n.t.parent[p.el] ?? p.el;
    const r = runs.get(run) ?? { theirs, now: new Map<number, string>() };
    r.now.set(p.el, next);
    runs.set(run, r);
  });
  const w = wAt(n.t, para.at);
  const edges = new Map<number, string[]>();
  for (const [run, { theirs, now }] of runs) {
    const edit = trackedRun({ n, w, ids, stamp: ctx.stamp, theirs }, run, now);
    splices.push({ ...elementRange(n.t, run), text: edit.xml });
    if (theirs === null) continue;
    for (const [at, xml] of [
      [n.t.start[theirs.at] ?? 0, edit.before],
      [elementRange(n.t, theirs.at).to, edit.after],
    ] as const)
      if (xml.length > 0) edges.set(at, [...(edges.get(at) ?? []), ...xml]);
  }
  for (const [at, xml] of edges) splices.push({ from: at, to: at, text: xml.join("") });
  const layout = layoutOf(para, s.host.wdoc, (el) => n.name[el] === "w:t");
  const seg = layout?.segments.find((x) => x.k === "atom" && x.first === piece.run);
  const before = target.block.body.k === "text" ? target.block.body.text : "";
  const form = formOf(plan.parts.map((p, k) => ({ ...p, text: plan.texts[k] ?? p.text })));
  s.region(
    target.anchor,
    plan.op,
    before,
    seg === undefined ? null : { from: seg.from, to: seg.to, text: atomToken(equationLabel(form)) },
  );
}
