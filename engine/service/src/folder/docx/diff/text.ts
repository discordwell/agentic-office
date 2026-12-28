// One block's text against its base: v1's word diff over the match texts, each atom a word. A kept word keeps the
// document's characters where the agent typed their plain form, counted, and takes a dash or another look-alike the
// agent typed for one of them as an edit (lookalike.ts); a changed stretch that types, changes or
// moves an atom is refused, and one that only leaves atoms out deletes them; marks and links moved on kept
// words are format operations; new words take the core's marks, the first run they replace or the run on their left
// (revisions/write/paragraph.ts), noted.
import type { FoldKind, InlineToken, Mark } from "@agentic-office/contracts";
import { foldChar, foldMap } from "@agentic-office/contracts/fold";
import { type EquationPart, tokensIn } from "@agentic-office/contracts/marks";
import type { FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, TypedSpan } from "@agentic-office/types";
import { atomWrites } from "./atom-writes.ts";
import type { Makes } from "./copies.ts";
import { keepsGuidance } from "./guidance-kept.ts";
import { keptChars } from "./lookalike.ts";
import { spanOps, type Kept } from "./marks.ts";
import { readsOther } from "./link-reads.ts";
import { asLinked, given, linkOps } from "./links.ts";
import { typedRefs } from "./typed-refs.ts";
import { sidesOf, typedSpans } from "./typed-spans.ts";
import { atomRefusal, linkRefusal, oneLinkRefusal, type Refusal } from "./problems.ts";
import {
  align,
  sameText,
  textOf,
  tokensOfUnits,
  unitsOf,
  unitsOfWord,
  type Alignment,
  type Stretch,
  type Unit,
} from "./units.ts";

export interface TextDiff {
  /** null: the text is the base's. */
  readonly text: { readonly after: string; readonly exact: boolean } | null;
  /** format_runs and set_link on kept words, in the order of their spans. */
  readonly ops: readonly DocOp[];
  /** The spans of the text's new words with the marks the line gives them, where those differ from the core's. */
  readonly marks: readonly TypedSpan[];
  readonly refused: readonly Refusal[];
  readonly notes: readonly FolderNote[];
  /** The agent's text with every refused part as the base had it. */
  readonly instead: readonly InlineToken[];
  /** The field tokens the text holds more often than its base: each more is a copy (TextInput.copies). */
  readonly fields: readonly string[];
  /** What the text has in ⟦ ⟧ as words, which look like an object's token (ReplaceText.words). */
  readonly words: readonly string[];
}
export interface TextInput {
  readonly anchor: AnchorId;
  readonly at: LineAt;
  readonly base: readonly InlineToken[];
  readonly now: readonly InlineToken[];
  readonly expressible: ReadonlySet<DocOp["op"]>;
  /** Atoms the agent's lines hold as often as the base's (atomRefusal). */
  readonly elsewhere: ReadonlySet<string>;
  /**
   * The tokens a save makes here: one typed where the base has none is a field's copy or a new equation, not a
   * refusal, and an equation whose changed form cannot be written in place is made anew from it.
   */
  readonly copies: Makes;
  /** The block's equations in order, as the parts of their forms (FolderBase.equations); empty where none. */
  readonly equations: readonly (readonly EquationPart[] | null)[];
  /** New words carry the marks the line gives them (FolderSwitches.newWordMarks). */
  readonly typedMarks: boolean;
}

function nfcToken(t: InlineToken): InlineToken {
  if (t.t === "text") return { ...t, text: t.text.normalize("NFC") };
  if (t.t === "link") return { ...t, children: t.children.map(nfcToken) };
  return t;
}

/** The agent's text in the base's Unicode form, with trailing spaces the base lacks taken off. */
function normalized(base: readonly Unit[], now: readonly InlineToken[]): Unit[] {
  const text = textOf(base);
  const out = unitsOf(text === text.normalize("NFC") ? now.map(nfcToken) : now);
  const keepsSpace = base.at(-1)?.ch === " ";
  while (!keepsSpace && out.at(-1)?.ch === " ") out.pop();
  return out;
}

/**
 * A changed text with the block's own trailing spaces on it that its line does not show (`shown`, the base line's
 * text): a file is read with each line's trailing spaces off (read.ts), so an edit of a line that ends in a space
 * would otherwise delete it. A space the line shows, as [ ]{highlight yellow}, is the agent's to keep or delete (and
 * the receipt said it changed).
 */
export const withTrail = (before: string, after: string, shown = ""): string => {
  if (after === "") return "";
  const hidden = (/ +$/u.exec(before)?.[0].length ?? 0) - (/ +$/u.exec(shown)?.[0].length ?? 0);
  return hidden <= 0 ? after : `${after.replace(/ +$/u, "")}${" ".repeat(hidden)}`;
};

const isWord = (u: Unit): boolean => u.kind === "text" && !/^\s$/u.test(u.ch);
const sameMarks = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length && a.every((m) => b.includes(m));
/** A new tab underlined otherwise than the run the core copies for it. */
const tabDiffers = (u: Unit, marks: readonly Mark[]): boolean =>
  u.kind === "tab" && u.marks.includes("u") !== marks.includes("u");

/** Look-alike characters the agent typed in a kept word, which the document's own replace (lookalike.ts). */
class Folds {
  count = 0;
  readonly kinds = new Set<FoldKind>();

  /** `chars`: the characters the word is written in (keptChars). */
  add(b: readonly Unit[], n: readonly Unit[], chars: readonly string[]): void {
    if (textOf(b) === textOf(n)) return;
    if (b.length !== n.length) {
      this.count++;
      for (const u of [...b, ...n]) {
        const k = foldChar(u.ch)?.kind;
        if (k !== undefined) this.kinds.add(k);
      }
      return;
    }
    b.forEach((u, i) => {
      const t = n[i]?.ch ?? "";
      if (u.ch === t || chars[i] !== u.ch) return;
      this.count++;
      const k = foldChar(u.ch)?.kind ?? foldChar(t)?.kind;
      if (k !== undefined) this.kinds.add(k);
    });
  }
}

class TextWalk {
  readonly fills: DocOp[] = [];
  readonly spans: TypedSpan[] = [];
  readonly refused: Refusal[] = [];
  readonly notes: FolderNote[] = [];
  readonly kept: Kept[] = [];
  readonly after: Unit[] = [];
  /** The link each unit of `after` stands in once the text is written. */
  readonly has: (string | null)[] = [];
  readonly instead: Unit[] = [];
  readonly folds = new Folds();
  /** A kept word holds a look-alike the agent typed that is an edit (lookalike.ts): the core compares exactly. */
  typed = false;
  /** A typed atom the save refused, and the base's, which the agent's text takes back. */
  private readonly back = new Map<Unit, Unit>();
  private readonly a: Alignment;
  private readonly input: TextInput;

  constructor(a: Alignment, input: TextInput) {
    this.a = a;
    this.input = input;
  }

  private span(s: Stretch): {
    readonly was: Unit[];
    readonly typed: Unit[];
    readonly from: number;
  } {
    const b = this.a.base;
    const n = this.a.now;
    const from = b.from[s.b0] ?? b.units.length;
    return {
      was: b.units.slice(from, b.from[s.b1] ?? b.units.length),
      typed: n.units.slice(n.from[s.n0] ?? n.units.length, n.from[s.n1] ?? n.units.length),
      from,
    };
  }

  /** The stretch's text with the atoms its own operations change as the file has them (atom-writes.ts), or null. */
  private filled(was: readonly Unit[], typed: readonly Unit[], from: number): Unit[] | null {
    const r = atomWrites(this.input, {
      before: this.a.base.units.slice(0, from),
      was,
      after: this.after,
      typed,
    });
    if (r === null) return null;
    this.fills.push(...r.ops);
    this.refused.push(...r.refused);
    for (const [now, had] of r.back) this.back.set(now, had);
    return r.typed;
  }

  stretch(s: Stretch): void {
    const { was, typed: asTyped, from } = this.span(s);
    const core = given(this.a.base.units, from, from + was.length);
    const linked = this.input.expressible.has("set_link");
    const filled = this.filled(was, asTyped, from);
    const wasAtoms = was.filter((u) => u.kind === "atom").map((u) => u.ch);
    const copy = (a: string): boolean => this.input.copies.has(a) && !wasAtoms.includes(a);
    const atoms =
      filled === null
        ? atomRefusal(
            wasAtoms,
            asTyped.filter((u) => u.kind === "atom" && !copy(u.ch)).map((u) => u.ch),
            this.input.elsewhere,
          )
        : null;
    if (atoms !== null) {
      this.refused.push(atoms);
      for (const u of was) this.instead.push(u);
      return;
    }
    const typed = filled ?? asTyped;
    const marks = core.copied?.marks ?? [];
    const shown = linked ? typed.map((u) => asLinked(u, core.copied)) : typed;
    const words = shown.filter(isWord);
    const at = { units: this.a.base.units, from, to: from + was.length, copied: core.copied };
    const sides = this.input.typedMarks ? sidesOf(shown, at, s.slid === true) : null;
    const differ =
      sides !== null ||
      words.some((u) => !sameMarks(u.marks, marks)) ||
      shown.some((u) => tabDiffers(u, marks));
    // A rewritten line's bold lands on its new words too, not only on the few characters the rewrite kept.
    if (differ && this.input.typedMarks)
      this.spans.push(...typedSpans(shown, textOf(this.after).length, sides));
    // New words given a link go back without it in the line to write; new words of a link given another address go
    // back to the words they replaced, since the old address under the new words would read as another place. Those
    // are refused whatever their face, so they are not compared for it, and the line to write keeps its slots.
    const relinked = !linked && words.some((u) => u.link !== null && u.link !== core.link);
    const moved = relinked && core.link !== null;
    const unlinked = (u: Unit): Unit => (relinked && u.kind === "text" ? { ...u, link: null } : u);
    if (!moved) this.fresh(typed, (i) => (sides?.[i] === "after" ? at.units[from] : core.copied));
    // One by one: a paragraph may have more letters than a call takes arguments.
    if (moved) for (const u of was) this.instead.push(u);
    else for (const u of asTyped) this.instead.push(unlinked(this.back.get(u) ?? u));
    for (const u of typed) {
      this.after.push(u);
      this.has.push(core.link);
    }
    if (differ && !this.input.typedMarks)
      this.notes.push({
        note: "marks_given",
        at: this.input.at,
        words: textOf(typed).trim(),
        marks,
      });
    const said = textOf(typed).trim();
    if (moved) this.refused.push(linkRefusal(`The link on "${said}" was given another address.`));
    else if (relinked) this.refused.push(linkRefusal(`"${said}" was given a link.`));
  }

  /**
   * New words take the face their line gives them: each character is compared with the run the core copies for
   * it, so a filled placeholder loses the highlight its line no longer shows.
   */
  private fresh(typed: readonly Unit[], copiedAt: (i: number) => Unit | null | undefined): void {
    const at = this.after.length;
    const slot = this.instead.length;
    typed.forEach((u, i) => {
      if (u.kind !== "text" && u.kind !== "tab") return;
      const { look: _drop, ...plain } = u;
      const copied = copiedAt(i);
      const core = { link: copied?.link ?? null, ...(copied?.look && { look: copied.look }) };
      this.kept.push({
        at: at + i,
        slot: slot + i,
        base: { ...plain, ...core },
        now: u,
        fresh: true,
      });
    });
  }

  pair(bk: number, nk: number): void {
    const bu = unitsOfWord(this.a.base, bk);
    const nu = unitsOfWord(this.a.now, nk);
    const chars = keptChars(bu, nu);
    const written = chars === null ? nu : bu;
    if (chars === null) this.typed = true;
    else this.folds.add(bu, nu, chars);
    written.forEach((u, i) => {
      const base = chars === null ? (bu[Math.min(i, bu.length - 1)] ?? u) : u;
      const typed = nu[Math.min(i, nu.length - 1)] ?? u;
      const ch = chars?.[i] ?? typed.ch;
      if (ch !== u.ch) this.typed = true;
      this.kept.push({ at: this.after.length, slot: this.instead.length, base, now: typed });
      this.after.push({ ...typed, ch });
      this.has.push(base.link);
      this.instead.push({ ...typed, ch });
    });
  }
}

/** The diff of a text that is its base's, as nearly every line's of a save is: nothing to write, refuse or say. */
const unchanged = (base: readonly InlineToken[]): TextDiff => ({
  text: null,
  ops: [],
  marks: [],
  refused: [],
  notes: [],
  get instead() {
    return tokensOfUnits(unitsOf(base));
  },
  fields: [],
  words: [],
});

export function diffText(input: TextInput): TextDiff {
  if (sameText(input.base, input.now)) return unchanged(input.base);
  const base = unitsOf(input.base);
  const typed = normalized(base, input.now);
  const refs = input.expressible.has("set_ref") ? typedRefs(input.anchor, base, typed) : null;
  const now = refs?.now ?? typed;
  const bT = textOf(base);
  const nT = textOf(now);
  const a = align(base, now, input.typedMarks);
  const w = new TextWalk(a, input);
  const stretches = [...a.stretches];
  const flush = (upTo: number): void => {
    while (stretches.length > 0 && (stretches[0]?.n0 ?? 0) <= upTo) {
      const s = stretches.shift();
      if (s !== undefined) w.stretch(s);
    }
  };
  for (const [bk, nk] of a.pairs) {
    flush(nk);
    w.pair(bk, nk);
  }
  flush(Number.POSITIVE_INFINITY);
  const exact = bT !== nT && foldMap(bT).folded === foldMap(nT).folded;
  const spans = spanOps(input.anchor, w.after, w.kept, input.expressible);
  const links = input.expressible.has("set_link") ? linkOps(input.anchor, w.after, w.has) : [];
  const instead = [...w.instead];
  for (const r of spans.revert) instead[r.slot] = { ...(instead[r.slot] as Unit), ...r.to };
  const notes = [...w.notes];
  const refused = oneLinkRefusal([...w.refused, ...spans.refused]);
  if (refused.length === 0 && readsOther(base, w.after))
    notes.push({ note: "link_reads_other", at: input.at });
  if (refused.length === 0 && keepsGuidance(a))
    notes.push({ note: "guidance_colour", at: input.at });
  if (!exact && w.folds.count > 0)
    notes.push({
      note: "folded",
      at: input.at,
      count: w.folds.count,
      kinds: [...w.folds.kinds].sort(),
    });
  const after = exact ? nT : textOf(w.after);
  const count = (units: readonly Unit[], a: string): number =>
    units.filter((u) => u.kind === "atom" && u.ch === a).length;
  const atoms = new Set(w.after.flatMap((u) => (u.kind === "atom" ? [u.ch] : [])));
  const fields = [...atoms].filter(
    (a) => input.copies.has(a) && count(w.after, a) > count(base, a),
  );
  return {
    text: after === bT ? null : { after, exact: exact || w.typed },
    ops: [...spans.ops, ...links, ...w.fills, ...(refs?.ops ?? [])],
    marks: exact ? [] : w.spans,
    refused,
    notes,
    instead: tokensOfUnits(refs?.typed(instead) ?? instead),
    fields,
    words: [...new Set(tokensIn(w.after.map((u) => (u.kind === "atom" ? " " : u.ch)).join("")))],
  };
}
