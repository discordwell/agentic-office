// Equations of a Word file that lost their build: a program that writes an equation's new figures as one text leaves
// "Zs = Ze + (R1 + R2) / 1000" in the equation where the file had a fraction and subscripts.
import type { OpenDocument } from "@agentic-office/contracts";
import { outermost, viewOf, type Named } from "../../core/index.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";

const FRACTION = "m:f";
const SCRIPTS: ReadonlySet<string> = new Set(["m:sSub", "m:sSup", "m:sSubSup", "m:sPre"]);
const BUILT: ReadonlySet<string> = new Set([FRACTION, ...SCRIPTS, "m:rad", "m:nary", "m:m", "m:eqArr", "m:limLow", "m:limUpp"]);
/** What parts an equation's left side, which tells which one it is, from the rest. */
const RELATION = /[=≤≥≈<>≠]/u;
const LONGEST_SIDE = 40;

interface Equation {
  readonly text: string;
  /** Its left side without its spaces; "" for one that has none to tell it by. */
  readonly side: string;
  readonly fractions: number;
  readonly scripts: number;
  readonly built: boolean;
  /** Whether a letter of its left side is raised or lowered. */
  readonly scripted: boolean;
}

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
function sideOf(text: string): string {
  const at = text.search(RELATION);
  const side = at < 0 ? "" : text.slice(0, at).replace(/\s+/gu, "");
  return side.length <= LONGEST_SIDE && /\p{L}/u.test(side) ? side : "";
}

function equationOf(n: Named, el: number): Equation {
  const text = spaced(textContent(n.t, el));
  const relation = outermost(n, el, "m:t").find((t) => RELATION.test(textContent(n.t, t))) ?? el;
  const names: { readonly name: string; readonly at: number }[] = [];
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) if (n.t.kind[i] === TOKEN.start) names.push({ name: n.name[i] ?? "", at: i });
  const scripts = names.filter(({ name }) => SCRIPTS.has(name));
  return {
    ...{ text, side: sideOf(text), fractions: names.filter(({ name }) => name === FRACTION).length, scripts: scripts.length },
    built: names.some(({ name }) => BUILT.has(name)),
    scripted: scripts.some(({ at }) => at < relation),
  };
}

function equationsOf(doc: OpenDocument): Equation[] {
  const n = viewOf(doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  return n === undefined ? [] : outermost(n, n.t.root, "m:oMath").map((el) => equationOf(n, el));
}

export interface FlatEquation {
  readonly text: string;
  /** What the equation of that left side had. */
  readonly fractions: number;
  readonly scripts: number;
}

/**
 * The equations of `now` with no build where the file had one of the same left side with a build that the new one writes
 * out: a raised or lowered letter there, or a fraction where it has a slash.
 */
export function flatEquations(was: OpenDocument, now: OpenDocument): FlatEquation[] {
  const [old, own] = [equationsOf(was), equationsOf(now)];
  const stood = new Set(old.map((e) => e.text));
  return [...Map.groupBy(own, (e) => e.side)].flatMap(([side, all]): FlatEquation[] => {
    const had = side === "" ? [] : old.filter((e) => e.built && e.side === side);
    const gone = had.length - all.filter((e) => e.built).length;
    const slashed = had.some((e) => e.fractions > 0 && !e.text.includes("/"));
    const flat = all.filter((e) => !e.built && !stood.has(e.text) && (had.some((o) => o.scripted) || (slashed && e.text.includes("/"))));
    const of = had.toSorted((a, b) => b.fractions + b.scripts - a.fractions - a.scripts)[0];
    return of === undefined || gone <= 0 ? [] : flat.slice(0, gone).map(({ text }) => ({ text, fractions: of.fractions, scripts: of.scripts }));
  });
}
