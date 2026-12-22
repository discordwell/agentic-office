// One block's text against its base: v1's word diff over the match texts, each atom a word. A kept word keeps the
// document's characters where the agent typed their plain form, counted, and takes a dash or another look-alike the
// agent typed for one of them as an edit (lookalike.ts); a changed stretch that types, changes or
// moves an atom is refused, and one that only leaves atoms out deletes them; marks and links moved on kept
// words are format operations; new words take the core's marks, the first run they replace or the run on their left
// (revisions/write/paragraph.ts), noted.
import type { FoldKind, InlineToken, Mark } from "@agentic-office/contracts";
import { foldChar, foldMap } from "@agentic-office/contracts/fold";
import { boxState, isEquation, type EquationPart } from "@agentic-office/contracts/marks";
import type { FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, MarkSpan } from "@agentic-office/types";
import type { Makes } from "./copies.ts";
import { equationWrite } from "./equations.ts";
import { keepsGuidance } from "./guidance-kept.ts";
import { keptChars } from "./lookalike.ts";
import { spanOps, type Kept } from "./marks.ts";
import { readsOther } from "./link-reads.ts";
import { Addresses, asLinked, given, linkOps, type Given } from "./links.ts";
import { atomRefusal, linkRefusal, oneLinkRefusal, type Refusal } from "./problems.ts";
import {
  align,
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
  readonly marks: readonly MarkSpan[];
  readonly refused: readonly Refusal[];
  readonly notes: readonly FolderNote[];
  /** The agent's text with every refused part as the base had it. */
  readonly instead: readonly InlineToken[];
  /** The field tokens the text holds more often than its base: each more is a copy (TextInput.copies). */
  readonly fields: readonly string[];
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
  /** The block's content controls by tag, in order, where a save can fill one; empty where it cannot. */
  readonly controls: readonly string[];
  /** The block's equations in order, as the parts of their forms (FolderBase.equations); empty where none. */
  readonly equations: readonly (readonly EquationPart[] | null)[];
  /** New words carry the marks the line gives them (FolderSwitches.newWordMarks). */
  readonly typedMarks: boolean;
  /** Every address a link of the document leads to (links.ts linkTargets). */
  readonly targets: ReadonlySet<string>;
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

const CONTROL = /^⟦control "(.*)"⟧$/u;
const isControl = (u: Unit): boolean => u.kind === "atom" && CONTROL.test(u.ch);
const isBox = (u: Unit): boolean => u.kind === "atom" && boxState(u.ch) !== null;
const isEq = (u: Unit): boolean => u.kind === "atom" && isEquation(u.ch);

/** Each run of text and tab units with one set of marks, plain ones too, by offset in the text from `at`. */
function spansOf(units: readonly Unit[], at: number): MarkSpan[] {
  const out: MarkSpan[] = [];
  let pos = at;
  for (const u of units) {
    const last = out.at(-1);
    const marks = u.kind === "text" || u.kind === "tab" ? [...u.marks].sort() : null;
    if (marks !== null && last !== undefined && last.to === pos && sameMarks(last.marks, marks))
      out[out.length - 1] = { ...last, to: pos + u.ch.length };
    else if (marks !== null) out.push({ from: pos, to: pos + u.ch.length, marks });
    pos += u.ch.length;
  }
  return out;
}

class TextWalk {
  readonly fills: DocOp[] = [];
  readonly spans: MarkSpan[] = [];
  readonly refused: Refusal[] = [];
  readonly notes: FolderNote[] = [];
  readonly kept: Kept[] = [];
  readonly after: Unit[] = [];
  /** The link each unit of `after` stands in once the text is written. */
  readonly has: (string | null)[] = [];
  readonly instead: Unit[] = [];
  readonly folds = new Folds();
  readonly links: Addresses;
  /** A kept word holds a look-alike the agent typed that is an edit (lookalike.ts): the core compares exactly. */
  typed = false;
  /** A typed atom the save refused, and the base's, which the agent's text takes back. */
  private readonly back = new Map<Unit, Unit>();
  private readonly a: Alignment;
  private readonly input: TextInput;

  constructor(a: Alignment, input: TextInput) {
    this.a = a;
    this.input = input;
    this.links = new Addresses(input.targets);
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

  /**
   * A stretch whose only change among its atoms is a content control's words, a box's state or an equation's form:
   * each such control filled by its tag (fill_slot), box ticked (set_check) or equation rewritten (set_equation), and
   * the stretch's text with those atoms as the file has them, which the op then writes. An equation whose new form has
   * a new structure keeps its new token, a new equation in its place (TextInput.copies); one whose form a line cannot
   * write is refused, and the agent's text takes it back as it was. null when it is none of these.
   */
  private filled(was: readonly Unit[], typed: readonly Unit[], from: number): Unit[] | null {
    const w = was.filter((u) => u.kind === "atom");
    const t = typed.filter((u) => u.kind === "atom");
    if (w.length !== t.length) return null;
    const changed = w.flatMap((u, i) => (t[i]?.ch === u.ch ? [] : [i]));
    const fills = (i: number): boolean =>
      this.input.controls.length > 0 && isControl(w[i] as Unit) && isControl(t[i] as Unit);
    const ticks = (i: number): boolean =>
      this.input.expressible.has("set_check") && isBox(w[i] as Unit) && isBox(t[i] as Unit);
    const writes = (i: number): boolean =>
      this.input.expressible.has("set_equation") && isEq(w[i] as Unit) && isEq(t[i] as Unit);
    if (changed.length === 0 || changed.some((i) => !fills(i) && !ticks(i) && !writes(i)))
      return null;
    const before = this.a.base.units.slice(0, from);
    const ops: DocOp[] = [];
    const refused: Refusal[] = [];
    /** Equations whose new form only a new equation writes: the old one is left out, so deleted, and the new made. */
    const remade = new Set<number>();
    for (const i of changed) {
      const now = (t[i] as Unit).ch;
      if (writes(i)) {
        const shape = before.filter(isEq).length + w.slice(0, i).filter(isEq).length;
        const number = this.after.filter(isEq).length + t.slice(0, i).filter(isEq).length + 1;
        const parts = this.input.equations[shape];
        const r = equationWrite(this.input.anchor, parts, now, number);
        if ("op" in r) ops.push(r);
        else if (parts !== null && parts !== undefined && this.input.copies.has(now)) remade.add(i);
        else {
          refused.push(r);
          this.back.set(t[i] as Unit, w[i] as Unit);
        }
        continue;
      }
      if (ticks(i)) {
        const box = before.filter(isBox).length + w.slice(0, i).filter(isBox).length + 1;
        ops.push({
          op: "set_check",
          anchor: this.input.anchor,
          box,
          checked: boxState(now) === true,
        });
        continue;
      }
      const name =
        this.input.controls[
          before.filter(isControl).length + w.slice(0, i).filter(isControl).length
        ];
      if (name === undefined) return null;
      ops.push({ op: "fill_slot", by: "control", name, text: CONTROL.exec(now)?.[1] ?? "" });
    }
    this.fills.push(...ops);
    this.refused.push(...refused);
    return typed.map((u) =>
      u.kind === "atom" && !remade.has(t.indexOf(u)) ? (w[t.indexOf(u)] ?? u) : u,
    );
  }

  stretch(s: Stretch): void {
    const { was, typed: wrote, from } = this.span(s);
    const core = given(this.a.base.units, from, from + was.length);
    const linked = this.input.expressible.has("set_link");
    const asTyped = linked ? wrote.map((u) => this.links.settled(u, core.link)) : wrote;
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
      this.instead.push(...was);
      return;
    }
    const typed = filled ?? asTyped;
    const marks = core.copied?.marks ?? [];
    const shown = linked ? typed.map((u) => asLinked(u, core.copied)) : typed;
    const words = shown.filter(isWord);
    const differ =
      words.some((u) => !sameMarks(u.marks, marks)) || shown.some((u) => tabDiffers(u, marks));
    // A rewritten line's bold lands on its new words too, not only on the few characters the rewrite kept.
    if (differ && this.input.typedMarks)
      this.spans.push(...spansOf(shown, textOf(this.after).length));
    // New words given a link go back without it in the line to write; new words of a link given another address go
    // back to the words they replaced, since the old address under the new words would read as another place. Those
    // are refused whatever their face, so they are not compared for it, and the line to write keeps its slots.
    const relinked = !linked && words.some((u) => u.link !== null && u.link !== core.link);
    const moved = relinked && core.link !== null;
    const unlinked = (u: Unit): Unit => (relinked && u.kind === "text" ? { ...u, link: null } : u);
    if (!moved) this.fresh(typed, core);
    this.instead.push(...(moved ? was : asTyped.map((u) => unlinked(this.back.get(u) ?? u))));
    this.after.push(...typed);
    this.has.push(...typed.map(() => core.link));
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
  private fresh(typed: readonly Unit[], { copied }: Given): void {
    const at = this.after.length;
    const slot = this.instead.length;
    const core = { link: copied?.link ?? null, ...(copied?.look && { look: copied.look }) };
    typed.forEach((u, i) => {
      if (u.kind !== "text" && u.kind !== "tab") return;
      const { look: _drop, ...plain } = u;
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
      const wrote = nu[Math.min(i, nu.length - 1)] ?? u;
      const typed = this.input.expressible.has("set_link")
        ? this.links.settled(wrote, base.link)
        : wrote;
      const ch = chars?.[i] ?? typed.ch;
      if (ch !== u.ch) this.typed = true;
      this.kept.push({ at: this.after.length, slot: this.instead.length, base, now: typed });
      this.after.push({ ...typed, ch });
      this.has.push(base.link);
      this.instead.push({ ...typed, ch });
    });
  }
}

export function diffText(input: TextInput): TextDiff {
  const base = unitsOf(input.base);
  const now = normalized(base, input.now);
  const bT = textOf(base);
  const nT = textOf(now);
  const a = align(base, now);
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
  const refused = oneLinkRefusal([...w.refused, ...spans.refused, ...w.links.refused]);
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
    ops: [...spans.ops, ...links, ...w.fills],
    marks: exact ? [] : w.spans,
    refused,
    notes,
    instead: tokensOfUnits(instead),
    fields,
  };
}
