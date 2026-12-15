// An equation as a line shows it: ⟦equation (P)/(U_0 · cos φ)⟧, Word's linear form, its structure as signs between the
// texts of its runs. A line changes the texts in place: the old form and the agent's are aligned character by
// character, so a ( ) or / that is the equation's own text is never read as structure. An equation the form cannot
// show is the bare ⟦equation⟧, read only.
import { isOperand } from "./equation-form.ts";

/** A sign of the equation's structure, which a line keeps as it is; or the text of one of its runs. */
export interface EquationPart {
  readonly sign: boolean;
  readonly text: string;
  /** The argument a text is in, 0 the equation itself, and how deep it sits; -1 for a sign. */
  readonly arg: number;
  readonly depth: number;
  /**
   * Set where the argument is a script's or a function's part of one run: true when it shows bare, which it does
   * only while its text is a name or a number (isOperand), false when its brackets show.
   */
  readonly bare?: boolean;
}

/** The token's words for an equation, with its form when the form can show it. */
export const equationLabel = (form: string | null): string =>
  form === null ? "equation" : `equation ${form}`;

const FORM = /^⟦equation (.+)⟧$/su;

/** The form a token shows, or null when it is not an equation's or shows none. */
export function equationForm(token: string): string | null {
  return FORM.exec(token)?.[1] ?? null;
}

/** A token of an equation, with a form or without. */
export const isEquation = (token: string): boolean =>
  token === "⟦equation⟧" || token.startsWith("⟦equation ");

/** Why a changed form cannot be written: a sign changed, a new one typed, words where no run is, a part emptied. */
export type EquationWhy = "sign" | "new_sign" | "between" | "emptied";

export type EquationEdit =
  /** `kept`: how many characters of the old texts the new form keeps. */
  | { readonly ok: true; readonly texts: readonly string[]; readonly kept: number }
  | { readonly ok: false; readonly why: EquationWhy };

/** Typed text that would read as new structure: a fraction, a script, a root, an n-ary body. */
const NEW_SIGN = /\)\/\(|[_^√▒]/u;

type Step =
  | { readonly k: "keep"; readonly i: number }
  | { readonly k: "drop"; readonly i: number }
  | { readonly k: "add"; readonly ch: string };

/** The old characters aligned with the new: the most signs kept, then the most text. */
function aligned(
  old: readonly string[],
  signs: readonly boolean[],
  now: readonly string[],
): Step[] {
  const [n, m] = [old.length, now.length];
  const big = n + m + 1;
  const w = m + 1;
  const best = new Float64Array((n + 1) * w);
  for (let i = 1; i <= n; i++)
    for (let j = 1; j <= m; j++) {
      const here = Math.max(best[(i - 1) * w + j] ?? 0, best[i * w + j - 1] ?? 0);
      const match =
        old[i - 1] === now[j - 1]
          ? (best[(i - 1) * w + j - 1] ?? 0) + (signs[i - 1] === true ? big : 1)
          : -1;
      best[i * w + j] = Math.max(here, match);
    }
  const out: Step[] = [];
  let [i, j] = [n, m];
  while (i > 0 || j > 0) {
    const at = best[i * w + j] ?? 0;
    const weight = signs[i - 1] === true ? big : 1;
    if (
      i > 0 &&
      j > 0 &&
      old[i - 1] === now[j - 1] &&
      at === (best[(i - 1) * w + j - 1] ?? 0) + weight
    ) {
      out.push({ k: "keep", i: i - 1 });
      i--;
      j--;
    } else if (j > 0 && (i === 0 || at === (best[i * w + j - 1] ?? 0))) {
      out.push({ k: "add", ch: now[j - 1] ?? "" });
      j--;
    } else {
      out.push({ k: "drop", i: i - 1 });
      i--;
    }
  }
  return out.reverse();
}

/**
 * The texts each part takes when the form `parts` show is written as `next`, or why it cannot be: a sign must stay,
 * typed text goes into the run whose characters it replaces, else into the run beside it (the outer one where two runs
 * meet), and no argument may be left empty.
 */
export function equationEdit(parts: readonly EquationPart[], next: string): EquationEdit {
  const owner: number[] = [];
  const old: string[] = [];
  parts.forEach((p, k) => {
    for (const ch of Array.from(p.text)) {
      old.push(ch);
      owner.push(k);
    }
  });
  const signs = owner.map((k) => parts[k]?.sign === true);
  const steps = aligned(old, signs, Array.from(next));
  if (steps.some((s) => s.k === "drop" && signs[s.i] === true)) return { ok: false, why: "sign" };
  const texts = parts.map((p) => (p.sign ? p.text : ""));
  let kept = 0;
  let last = -1;
  /** The step before typed text dropped a character, which is a text's: the typed text takes its place. */
  let replaces = false;
  for (let s = 0; s < steps.length;) {
    const step = steps[s] as Step;
    if (step.k !== "add") {
      if (step.k === "keep" && !(signs[step.i] ?? false)) {
        texts[owner[step.i] ?? 0] += old[step.i] ?? "";
        kept++;
      }
      last = step.i;
      replaces = step.k === "drop";
      s++;
      continue;
    }
    let typed = "";
    for (let a = steps[s]; a?.k === "add"; a = steps[++s]) typed += a.ch;
    const right = steps[s];
    const into = replaces
      ? (owner[last] ?? null)
      : beside(parts, owner, signs, last, right === undefined || right.k === "add" ? -1 : right.i);
    if (into === null) return { ok: false, why: "between" };
    if (NEW_SIGN.test(typed)) return { ok: false, why: "new_sign" };
    texts[into] += typed;
  }
  if (emptied(parts, texts)) return { ok: false, why: "emptied" };
  return unwrapped(parts, texts) ? { ok: false, why: "sign" } : { ok: true, texts, kept };
}

/** True when a part that shows bare would need brackets, or one in brackets would show bare (EquationPart.bare). */
function unwrapped(parts: readonly EquationPart[], texts: readonly string[]): boolean {
  const args = new Map<number, { readonly bare: boolean; text: string }>();
  parts.forEach((p, k) => {
    if (p.bare === undefined) return;
    const arg = args.get(p.arg) ?? { bare: p.bare, text: "" };
    arg.text += texts[k] ?? "";
    args.set(p.arg, arg);
  });
  return [...args.values()].some((a) => isOperand(a.text) !== a.bare);
}

/** The run typed text goes into between old characters `left` and `right`: a text's, the outer where two meet. */
function beside(
  parts: readonly EquationPart[],
  owner: readonly number[],
  signs: readonly boolean[],
  left: number,
  right: number,
): number | null {
  const of = (i: number): number | null => (i < 0 || signs[i] === true ? null : (owner[i] ?? null));
  const [l, r] = [of(left), of(right)];
  if (l === null || r === null) return l ?? r;
  return (parts[r]?.depth ?? 0) < (parts[l]?.depth ?? 0) ? r : l;
}

/** True when an argument that held text holds none: Word would show an empty box in its place. */
function emptied(parts: readonly EquationPart[], texts: readonly string[]): boolean {
  const had = new Map<number, [number, number]>();
  parts.forEach((p, k) => {
    if (p.sign) return;
    const [was, now] = had.get(p.arg) ?? [0, 0];
    had.set(p.arg, [was + p.text.length, now + (texts[k] ?? "").length]);
  });
  return [...had.values()].some(([was, now]) => was > 0 && now === 0);
}
