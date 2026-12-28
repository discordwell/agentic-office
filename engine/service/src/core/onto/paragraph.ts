// One paragraph in three versions made one: what `theirs` did to its words, to their looks, to the tracked changes and
// links they stand in, and to the paragraph's own look, put onto `now`'s, whose every other run stays as it is.
import type { TurnStamp } from "@agentic-office/types";
import type { PartName } from "@agentic-office/types";
import { atomsOf, paraOf, type Atom, type Rev, type Run, type Wrap } from "../bring/atoms.ts";
import { Writer } from "../bring/emit.ts";
import { keyOf as lookKey, turnsOf, type Look, type Turn } from "../compare/look.ts";
import type { Named } from "../wml/index.ts";
import type { Carrying } from "./carry.ts";
import { elementsOf, patched, propsIn, withProp, wrapped, type Prop } from "./props.ts";
import { boxesOf, diffOf, planOf, revsKey, revsOf, rowOf, type Token } from "./words.ts";

/** A paragraph of one version: its element, the looks of its runs, and what its objects are. */
export interface Version {
  readonly n: Named;
  readonly el: number;
  readonly part: PartName;
  /** The look of a run by its element. */
  readonly look: (run: number) => Look;
  readonly own: Look;
  /** What an object is, so that another picture reads otherwise. */
  readonly object: (xml: string, key: string) => string;
}
export interface Asking {
  readonly prefer: "now" | "theirs";
  /** Whose tracked changes what `theirs` did directly becomes; null: it is written as it is. */
  readonly stamp: TurnStamp | null;
  /** A program did this to every line, and no person to this one. */
  readonly habit: (t: Turn) => boolean;
  /** The revisions asked for alone, by their w:id in `base` or in `theirs`; null: everything. */
  readonly only: ReadonlySet<string> | null;
}
export interface MergedParagraph {
  /** The paragraph as `now` holds it then; null where nothing of it changes. */
  readonly xml: string | null;
  readonly clash: boolean;
  readonly beside: boolean;
}

type CharOrItem = Extract<Atom, { k: "char" | "item" }>;
const runEl = (r: Run): number => Number(r.key.slice(r.key.indexOf(":") + 1));
const boxKey = (a: Atom): string => boxesOf(a).map((w) => w.name).join("|");
const NO_LOOK: Look = new Map();

export function mergedParagraph(base: Version, theirs: Version, now: Version, carry: Carrying, ask: Asking): MergedParagraph {
  const row = (v: Version, side: string) => rowOf(atomsOf(v.n, v.el, side), (a) => v.object(a.xml, a.key));
  const [B, T, N] = [row(base, "b"), row(theirs, "t"), row(now, "n")];
  const [toTheirs, toNow] = [diffOf(B.tokens, T.tokens), diffOf(B.tokens, N.tokens)];
  const { only, stamp } = ask;
  const revised = (some: readonly Token[], from: number, to: number): boolean =>
    only === null || some.slice(from, to).some((t) => t.atoms.some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? ""))));
  const plan = planOf({ base: B.tokens, theirs: T.tokens, now: N.tokens }, toTheirs, toNow, ask.prefer, (e) => revised(B.tokens, e.from, e.to) || revised(T.tokens, e.a, e.b));
  let clash = plan.clashes > 0;
  let changed = plan.gone.size > 0 || plan.put.size > 0;

  const lookAt = (v: Version, a: Atom): Look => (a.k === "split" || a.run === null ? NO_LOOK : v.look(runEl(a.run)));
  const boxes = new Map<string, Wrap>();
  const fresh = new Map<string, Wrap>();
  /** A revision of `theirs`, new in `now`; words between two of its own stand in one. */
  const revision = (key: string, name: string, rev: Rev): Wrap => {
    const had = fresh.get(key) ?? { name, open: "", close: `</${name}>`, key: `0|${key}`, rev };
    fresh.set(key, had);
    return had;
  };
  const chained = (a: Atom): Wrap[] =>
    a.chain.map((w) => {
      if (w.rev !== null) return revision(w.key, w.name, w.rev);
      const had = boxes.get(w.key) ?? { ...w, open: carry.loose(w.open, theirs.part, now.part), key: `t|${w.key}` };
      boxes.set(w.key, had);
      return had;
    });
  const mine = (kind: "ins" | "del"): Wrap[] =>
    stamp === null ? [] : [revision(`own ${kind}`, `w:${kind}`, { kind, author: stamp.author, date: stamp.date, id: "" })];
  const runs = new Map<string, Run>();
  const mapped = (p: Prop): string => carry.loose(p.xml, theirs.part, now.part);
  /** A run of `now` with what differs between two runs of the other versions. */
  const runAs = (n: Run, from: { rPr: string; look: Look }, to: { rPr: string; look: Look }, prefer: "now" | "theirs"): Run => {
    const turns = turnsOf(from.look, to.look).filter((t) => t.name !== "link to" && !ask.habit(t));
    if (turns.length === 0) return n;
    const key = `${n.key}/${from.rPr}/${to.rPr}/${prefer}`;
    const had = runs.get(key);
    if (had !== undefined) return had;
    const p = patched("rPr", { base: from.rPr, theirs: to.rPr, now: n.rPr }, elementsOf("rPr", turns), prefer, mapped);
    if (p.clash) clash = true;
    const made = !p.changed ? n : { ...n, key: `${n.key}/${String(runs.size)}`, rPr: stamp === null ? p.xml : recorded(n.rPr, p.xml, stamp, () => carry.next()) };
    runs.set(key, made);
    return made;
  };

  // By token of `theirs` that `now` has: that one.
  const kept = new Map<number, number>();
  B.tokens.forEach((_, i) => {
    const [j, k] = [toTheirs.at[i] ?? -1, toNow.at[i] ?? -1];
    if (j < 0 || k < 0) return;
    kept.set(j, k);
    const [t, n] = [T.tokens[j]?.atoms[0], N.tokens[k]?.atoms[0]];
    if (t === undefined || n === undefined || boxKey(t) !== boxKey(n)) return;
    const [bt, bn] = [boxesOf(t), boxesOf(n)];
    bt.forEach((w, d) => boxes.set(w.key, bn[d] as Wrap));
  });

  /** The words `theirs` put in, each like the words beside it there where those are alike. */
  const brought = (a: number, b: number): Atom[] => {
    let near = -1;
    for (let d = 1; near < 0 && (a - d >= 0 || b - 1 + d < T.tokens.length); d++) near = kept.has(a - d) ? a - d : kept.has(b - 1 + d) ? b - 1 + d : -1;
    const beside = T.tokens[near]?.atoms.find((x): x is CharOrItem => (x.k === "char" || x.k === "item") && x.run !== null);
    const like = N.tokens[kept.get(near) ?? -1]?.atoms.find((x): x is CharOrItem => (x.k === "char" || x.k === "item") && x.run !== null);
    const run = (r: Run): Run => {
      if (beside?.run == null || like?.run == null) return { ...r, key: `t|${r.key}`, open: "<w:r>", rPr: carry.loose(r.rPr, theirs.part, now.part) };
      const made = runAs(like.run, { rPr: beside.run.rPr, look: lookAt(theirs, beside) }, { rPr: r.rPr, look: theirs.look(runEl(r)) }, "theirs");
      return made;
    };
    return T.tokens.slice(a, b).flatMap((t) =>
      t.atoms.flatMap((x): Atom[] => {
        if (x.k === "split" || x.k === "mark") return [];
        const chain = [...chained(x), ...(revsOf(x).length === 0 ? mine("ins") : [])];
        if (x.k === "char") return [{ ...x, chain, run: run(x.run) }];
        return [{ ...x, chain, xml: carry.piece(x.xml, theirs.n, theirs.part, now.part), run: x.run === null ? null : run(x.run) }];
      }),
    );
  };

  const baseOf = new Map<number, number>();
  toNow.at.forEach((k, i) => void (k >= 0 && baseOf.set(k, i)));
  const out: Atom[] = [];
  const lay = (k: number): void => {
    for (const [a, b] of plan.put.get(k) ?? []) out.push(...brought(a, b));
  };
  N.tokens.forEach((token, k) => {
    out.push(...token.marks);
    lay(k);
    const i = baseOf.get(k) ?? -1;
    if (plan.gone.has(k)) {
      const pending = B.tokens[i]?.atoms.some((a) => revsOf(a).length > 0) === true;
      const own = token.atoms.some((a) => revsOf(a).some((w) => w.rev?.kind === "ins" && w.rev.author === stamp?.author));
      if (stamp !== null && !pending && !own) out.push(...token.atoms.map((a) => (revsOf(a).some((w) => w.rev?.kind === "del") ? a : { ...a, chain: [...a.chain, ...mine("del")] })));
      return;
    }
    const [b, t] = [B.tokens[i], T.tokens[i < 0 ? -1 : (toTheirs.at[i] ?? -1)]];
    if (b === undefined || t === undefined) return void out.push(...token.atoms);
    const states = b.atoms[0] !== undefined && t.atoms[0] !== undefined && token.atoms[0] !== undefined ? [revsKey(b.atoms[0]), revsKey(t.atoms[0]), revsKey(token.atoms[0])] : ["", "", ""];
    const linked = b.atoms[0] !== undefined && t.atoms[0] !== undefined && (boxKey(b.atoms[0]) !== boxKey(t.atoms[0]) || linkOf(lookAt(base, b.atoms[0]), base, b.atoms[0]) !== linkOf(lookAt(theirs, t.atoms[0]), theirs, t.atoms[0]));
    const decided = states[0] !== states[1] && states[1] !== states[2] && (only === null || [...revsOf(b.atoms[0] as Atom), ...revsOf(t.atoms[0] as Atom)].some((w) => only.has(w.rev?.id ?? "")));
    token.atoms.forEach((a, c) => {
      const [x, y] = [b.atoms[c], t.atoms[c]];
      let made: Atom = a;
      if (y !== undefined && decided) made = { ...made, chain: [...boxesOf(made), ...revsOf(y).map((w) => revision(w.key, w.name, w.rev as Rev))] };
      if (y !== undefined && linked && only === null) made = { ...made, chain: [...chained({ ...y, chain: boxesOf(y) } as Atom), ...revsOf(made)] };
      if (x !== undefined && y !== undefined && only === null && made.k !== "split" && made.run !== null && x.k !== "split" && y.k !== "split" && x.run !== null && y.run !== null) {
        const run = runAs(made.run, { rPr: x.run.rPr, look: lookAt(base, x) }, { rPr: y.run.rPr, look: lookAt(theirs, y) }, ask.prefer);
        if (run !== made.run) made = { ...made, run } as Atom;
      }
      if (made !== a) changed = true;
      out.push(made);
    });
  });
  lay(N.tokens.length);
  out.push(...N.tail);

  const [pb, pt, pn] = [paraOf(base.n, base.el), paraOf(theirs.n, theirs.el), paraOf(now.n, now.el)];
  let { pPr } = pn;
  if (only === null) {
    const turns = turnsOf(base.own, theirs.own).filter((t) => !ask.habit(t));
    const p = patched("pPr", { base: pb.pPr, theirs: pt.pPr, now: pPr }, elementsOf("pPr", turns), ask.prefer, mapped);
    if (p.clash) clash = true;
    if (p.changed) pPr = stamp === null ? p.xml : recordedPara(pPr, p.xml, stamp, () => carry.next());
  }
  const marked = markKey(pb.mark) !== markKey(pt.mark) && markKey(pt.mark) !== markKey(pn.mark) && (only === null || only.has(pb.mark?.id ?? "") || only.has(pt.mark?.id ?? ""));
  if (marked) pPr = withMark(pPr, pt.mark, () => carry.next());
  if (pPr !== pn.pPr) changed = true;
  if (!changed) return { xml: null, clash, beside: plan.beside };
  const writer = new Writer({ next: () => carry.next() });
  const name = /^<([^\s/>]+)/u.exec(pn.open)?.[1] ?? "w:p";
  return { xml: `${pn.open.replace(/\s*\/>$/u, ">")}${pPr}${writer.content(out)}</${name}>`, clash, beside: plan.beside };
}

const linkOf = (look: Look, _v: Version, a: Atom): string => look.get("link to") ?? boxesOf(a).map((w) => w.name).join("|");
const markKey = (r: Rev | null): string => (r === null ? "" : [r.kind, r.author, r.date].join("\u0001"));

/** A paragraph's properties with its mark inserted or deleted as `rev` says, or as neither. */
export function withMark(pPr: string, rev: Rev | null, next: () => number): string {
  const rPr = propsIn(pPr).find((p) => p.name === "w:rPr");
  const kept = propsIn(rPr?.xml ?? "").filter((p) => !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(p.name));
  const mark = rev === null ? [] : [{ name: `w:${rev.kind}`, xml: `<w:${rev.kind} w:id="${String(next())}" w:author="${escaped(rev.author)}" w:date="${escaped(rev.date)}"/>` }];
  const props = [...mark, ...kept];
  if (props.length === 0) return wrapped("pPr", propsIn(pPr).filter((p) => p.name !== "w:rPr"), pPr);
  return withProp("pPr", pPr, { name: "w:rPr", xml: `<w:rPr>${props.map((p) => p.xml).join("")}</w:rPr>` });
}
export const escaped = (s: string): string => s.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/"/gu, "&quot;");

/** New run properties with the old ones recorded as a tracked change of format; one pending already stays. */
function recorded(was: string, now: string, stamp: TurnStamp, next: () => number): string {
  if (now.includes("<w:rPrChange")) return now;
  const old = propsIn(was).filter((p) => !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(p.name));
  const xml = `<w:rPrChange w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"><w:rPr>${old.map((p) => p.xml).join("")}</w:rPr></w:rPrChange>`;
  return `${now === "" ? "<w:rPr>" : now.replace(/<\/w:rPr>$/u, "")}${xml}</w:rPr>`;
}
function recordedPara(was: string, now: string, stamp: TurnStamp, next: () => number): string {
  if (now.includes("<w:pPrChange")) return now;
  const old = propsIn(was).filter((p) => p.name !== "w:rPr" && p.name !== "w:sectPr");
  const xml = `<w:pPrChange w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"><w:pPr>${old.map((p) => p.xml).join("")}</w:pPr></w:pPrChange>`;
  return `${now === "" ? "<w:pPr>" : now.replace(/<\/w:pPr>$/u, "")}${xml}</w:pPr>`;
}
export { lookKey };
