// A paragraph's pieces as the agent reads them: the accepted view with every pending change applied, each
// construct at its coverage level, hidden text as an atom, and the pending changes and comment ranges it
// holds.
import type {
  BlockFact,
  InlineToken,
  Mark,
  RevisionKind,
  RunLook,
} from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import { marksOf, otherSignature, textSlot } from "../styles/index.ts";
import { firstRead, type ObjectPiece, type Piece, type Revision, type WDoc } from "../wml/index.ts";
import { altLabel, boxLabel, scriptsTold, type Script } from "@agentic-office/contracts/marks";
import { atomKindOf, atomToken, levelOf, quote } from "./coverage.ts";
import { fieldToken } from "./field-code.ts";
import { ownsFace, runLook, Styled, type LookBase } from "./looks.ts";

export interface RawPending {
  readonly key: RevisionKey;
  readonly kind: RevisionKind;
  readonly author: string;
  readonly date: string;
  text: string;
  /** PendingChange.parts. */
  readonly parts?: readonly RevisionKey[];
  /** PendingChange.carried. */
  readonly carried?: true;
  /** PendingChange.at, set on an insertion or a deletion of the paragraph's own words. */
  at?: number;
}
export interface Presented {
  readonly inline: readonly InlineToken[];
  readonly text: string;
  /** Opaque units the paragraph holds, shown as lines of their own. */
  readonly units: readonly ObjectPiece[];
  readonly facts: readonly BlockFact[];
  readonly pending: readonly RawPending[];
  /** Comments whose range starts here, or whose reference is here, with the text they cover in this block. */
  readonly comments: readonly { readonly id: string; readonly quote: string }[];
  /** True when the paragraph shows anything in its text. */
  readonly content: boolean;
}

const KIND: Readonly<Record<Revision["kind"], RevisionKind>> = {
  ins: "insertion",
  del: "deletion",
  moveFrom: "move",
  moveTo: "move",
  format: "format",
};

export function pendingOf(r: Revision, text: string): RawPending {
  return {
    key: `rev:${r.change}` as RevisionKey,
    kind: KIND[r.kind],
    author: r.author ?? "",
    date: r.date ?? "",
    text,
  };
}

type Leaf = Extract<Piece, { k: "text" | "tab" | "break" | "object" }>;

class Presenter {
  private readonly wdoc: WDoc;
  private list: InlineToken[] = [];
  readonly root: InlineToken[] = this.list;
  private hidden: string | null = null;
  private pos = 0;
  private readonly parts: string[] = [];
  readonly units: ObjectPiece[] = [];
  readonly pending = new Map<number, RawPending>();
  private readonly halves = new Map<string, number>();
  private readonly starts = new Map<string, number>();
  private readonly ends = new Map<string, number>();
  private readonly order: string[] = [];
  /** The words of a comment that stands inside one token, as a control's; the comments that end inside the next one. */
  private readonly within = new Map<string, string>();
  private late: string[] = [];
  /** Each comment range's words as Reject gives them back, and whether it holds deleted or inserted words. */
  private readonly readings = new Map<
    string,
    { struck: string; deleted: boolean; inserted: boolean; open: boolean }
  >();
  private readonly signatures = new Set<string>();
  private visible = false;
  private hasHidden = false;
  /** Whether it shows a note's number, which other notes change. */
  numbered = false;

  /** Set when the caller asks for each text's own face (the folder). */
  private readonly styled: Styled | null;
  private readonly scripts: readonly Script[] | undefined;

  constructor(wdoc: WDoc, looks: LookBase | null = null) {
    this.wdoc = wdoc;
    this.styled = looks === null ? null : new Styled(looks);
    this.scripts = looks?.scripts;
  }

  private lookOf(p: Leaf): RunLook | null {
    if (this.styled === null || !ownsFace(p.direct)) return null;
    const text = p.k === "text" ? p.text : "";
    const scripts = this.scripts ?? scriptsTold(text, p.props);
    return runLook(p.props, this.styled.of(p.rStyle), scripts, textSlot(text));
  }

  /** A field's face where faces show: its result's first words', as Word draws its result. */
  private resultLook(result: readonly Piece[]): RunLook | null {
    const first = result.find((x): x is Extract<Piece, { k: "text" }> => x.k === "text");
    return first === undefined ? null : this.lookOf(first);
  }

  private append(token: InlineToken, shown: string): void {
    this.flushHidden();
    this.push(token, shown);
  }

  private push(token: InlineToken, shown: string): void {
    const last = this.list.at(-1);
    if (
      token.t === "text" &&
      last?.t === "text" &&
      sameMarks(last.marks, token.marks) &&
      JSON.stringify(last.look) === JSON.stringify(token.look)
    )
      this.list[this.list.length - 1] = { ...last, text: last.text + token.text };
    else this.list.push(token);
    this.parts.push(shown);
    this.pos += shown.length;
    for (const id of this.late.splice(0)) this.ends.set(id, this.pos);
  }

  private flushHidden(): void {
    if (this.hidden === null) return;
    const token = atomToken(`hidden text: ${quote(this.hidden)}`);
    this.hidden = null;
    this.push({ t: "atom", atom: "hidden", token }, token);
  }

  /** `place`: where `shown` starts in the text, for a leaf's own words, which the text shows next or left out there. */
  private record(revs: readonly Revision[], shown: string, place: number | null = null): void {
    for (const r of revs) {
      // The halves of one revision split in two are one change, as in Word.
      const at = this.pending.has(r.at) ? r.at : (this.halves.get(`${r.kind}:${r.change}`) ?? r.at);
      const p = this.pending.get(at);
      if (p === undefined) {
        const made = pendingOf(r, shown);
        const placed = (r.kind === "ins" || r.kind === "del") && place !== null;
        this.pending.set(at, placed ? { ...made, at: place } : made);
        this.halves.set(`${r.kind}:${r.change}`, at);
      } else {
        p.text += shown;
        // Deleted words with kept or new ones between them have no one place.
        if (r.kind === "del" && p.at !== place) delete p.at;
      }
    }
  }

  pieces(pieces: readonly Piece[]): void {
    for (const p of pieces) this.piece(p);
  }

  private piece(p: Piece): void {
    switch (p.k) {
      case "mark":
        this.mark(p.mark, p.id);
        return;
      case "field":
        this.field(p);
        return;
      case "link":
        this.link(p.target, p.children);
        return;
      case "control":
        // A control inside a pending deletion shows nothing, as Word deletes one.
        if (removes(p.revs)) this.plain(p.children);
        else if (p.props.box !== null) this.box(p.props.box.checked, p.children);
        else this.wrapper("control.inline", "control", p.children);
        return;
      case "text":
      case "tab":
      case "break":
      case "object":
        this.leaf(p);
    }
  }

  private mark(mark: "comment_start" | "comment_end" | "comment_ref", id: string): void {
    if (mark === "comment_end") {
      this.ends.set(id, this.pos);
      const r = this.readings.get(id);
      if (r !== undefined) r.open = false;
      return;
    }
    if (mark === "comment_start" && !this.readings.has(id))
      this.readings.set(id, { struck: "", deleted: false, inserted: false, open: true });
    if (!this.starts.has(id)) {
      this.starts.set(id, this.pos);
      this.order.push(id);
    }
  }

  /** A leaf's words in each open comment range's Reject reading. */
  private read(p: Leaf, shown: string): void {
    if (p.k === "object") return;
    const gone = p.revs.length > 0 && p.revs.every((r) => r.kind === "del");
    const added = p.revs.some((r) => r.kind === "ins" || r.kind === "moveTo");
    for (const r of this.readings.values()) {
      if (!r.open) continue;
      if (added) r.inserted = true;
      else if (gone || !removes(p.revs)) r.struck += shown;
      if (gone) r.deleted = true;
    }
  }

  private shownOf(p: Leaf): string {
    if (p.k === "text") return p.text;
    if (p.k === "tab") return "⇥";
    if (p.k === "break") return "↵";
    return atomToken(this.objectLabel(p));
  }

  private objectLabel(p: ObjectPiece): string {
    if (p.note !== null) {
      this.numbered = true;
      const n = this.wdoc.noteNumbers.get(`${p.note.kind}:${p.note.id}`);
      return `${p.note.kind} ${n ?? p.note.id}`;
    }
    return p.alt === null ? p.label : `${p.label}, ${altLabel(p.alt)}`;
  }

  private leaf(p: Leaf): void {
    const shown = this.shownOf(p);
    // Hidden words before it go into an atom first, so the text's length now is not its place.
    this.record(p.revs, shown, p.k === "object" || this.hidden !== null ? null : this.pos);
    this.read(p, shown);
    // An equation's own pending changes are the paragraph's, listed and decided as any other.
    if (p.k === "object") for (const x of p.within ?? []) this.record(x.revs, x.text);
    if (removes(p.revs)) return;
    if (p.k === "object") {
      this.object(p);
      return;
    }
    if (p.props.vanish === true && levelOf("run.hidden") === "atom") {
      this.hidden = (this.hidden ?? "") + (p.k === "text" ? p.text : " ");
      this.hasHidden = true;
      return;
    }
    this.visible = true;
    if (p.k === "text") {
      this.signatures.add(otherSignature(p.direct));
      const look = this.lookOf(p);
      const marks = marksOf(p.props);
      this.append({ t: "text", text: p.text, marks, ...(look === null ? {} : { look }) }, p.text);
    } else if (p.k === "tab") {
      const look = this.lookOf(p);
      const lined = marksOf(p.props).includes("u") ? { marks: ["u" as const] } : {};
      this.append({ t: "tab", ...(look === null ? {} : { look }), ...lined }, shown);
    } else this.append({ t: "line_break" }, shown);
  }

  private object(p: ObjectPiece): void {
    const level = levelOf(p.construct);
    const label = this.objectLabel(p);
    if (level === "opaque_unit") this.units.push(p);
    else if (level === "atom") {
      this.visible = true;
      const token = atomToken(label);
      this.append({ t: "atom", atom: atomKindOf(p.construct), token }, token);
    } else if (level === "text") {
      this.visible = true;
      this.append({ t: "text", text: label, marks: [] }, label);
    }
  }

  /**
   * The accepted text of pieces that become part of one atom, recording their pending changes and hidden text, and
   * whether they show anything that is not hidden.
   */
  private plain(pieces: readonly Piece[]): { readonly text: string; readonly visible: boolean } {
    const sub = new Presenter(this.wdoc);
    sub.pieces(pieces);
    sub.flushHidden();
    // Their words stand inside the atom's token, not as the text shows words: they have no place in it.
    for (const [k, { at: _place, ...p }] of sub.pending) if (!this.pending.has(k)) this.pending.set(k, p);
    for (const u of sub.units) this.units.push(u);
    if (sub.hasHidden) this.hasHidden = true;
    if (sub.numbered) this.numbered = true;
    for (const { id, quote: words } of sub.result().comments) {
      if (this.starts.has(id)) {
        if (sub.ends.has(id) && !this.ends.has(id)) this.late.push(id);
        continue;
      }
      this.order.push(id);
      this.starts.set(id, this.pos);
      if (sub.ends.has(id) || !sub.readings.has(id)) this.within.set(id, words);
    }
    return { text: sub.parts.join(""), visible: sub.visible };
  }

  /**
   * A check box, a control's or a form field's, as its state: Word reads the state, and the glyph a control shows is
   * only its content. Its pending changes are recorded as an atom's are.
   */
  private box(checked: boolean, kids: readonly Piece[]): void {
    this.plain(kids);
    const token = atomToken(boxLabel(checked));
    this.visible = true;
    this.append({ t: "atom", atom: "control", token }, token);
  }

  private field(p: Extract<Piece, { k: "field" }>): void {
    if (p.box !== undefined && !removes(p.revs)) {
      this.record(p.revs, atomToken(boxLabel(p.box)));
      this.box(p.box, p.result);
      return;
    }
    const words = this.plain(p.result).text;
    const list = p.form?.k === "list" ? p.form : undefined;
    const token = fieldToken(p.instr, list === undefined ? words : (list.entries[list.chosen] ?? ""));
    this.record(p.revs, token);
    if (removes(p.revs)) return;
    if (levelOf(p.construct) !== "atom") {
      this.pieces(p.result);
      return;
    }
    this.visible = true;
    const look = this.resultLook(p.result);
    this.append({ t: "atom", atom: "field", token, ...(look === null ? {} : { look }) }, token);
  }

  private link(target: string, kids: readonly Piece[]): void {
    if (levelOf("hyperlink") !== "text") {
      this.wrapper("hyperlink", "link", kids);
      return;
    }
    this.flushHidden();
    const outer = this.list;
    const inner: InlineToken[] = [];
    this.list = inner;
    this.pieces(kids);
    this.flushHidden();
    this.list = outer;
    if (inner.length > 0) this.list.push({ t: "link", target, children: inner });
  }

  private wrapper(
    construct: "control.inline" | "hyperlink",
    word: string,
    kids: readonly Piece[],
  ): void {
    if (levelOf(construct) !== "atom") {
      this.pieces(kids);
      return;
    }
    const inner = this.plain(kids);
    const token = atomToken(`${word} ${quote(inner.text)}`);
    // A wrapper shows only what its runs show, so a block whose only words are a control's hidden ones is all hidden.
    if (inner.visible) this.visible = true;
    this.append({ t: "atom", atom: atomKindOf(construct), token }, token);
  }

  result(): Presented {
    this.flushHidden();
    const text = this.parts.join("");
    const facts: BlockFact[] = [];
    if (this.hasHidden) facts.push(this.visible ? "hidden_text" : "all_hidden");
    if (this.signatures.size > 1) facts.push("mixed_formatting");
    else if (this.signatures.size === 1 && !this.signatures.has("")) facts.push("other_formatting");
    // A range that holds deleted words and no inserted ones quotes them, as Reject gives them back: the agent's quote.
    const comments = this.order.map((id) => {
      const from = this.starts.get(id) ?? 0;
      const to = this.ends.get(id) ?? text.length;
      const r = this.readings.get(id);
      const struck = r !== undefined && r.deleted && !r.inserted;
      return { id, quote: struck ? r.struck : (this.within.get(id) ?? text.slice(from, Math.max(from, to))) };
    });
    return {
      inline: this.root,
      text,
      units: this.units,
      facts,
      pending: [...this.pending.values()],
      comments,
      content: this.root.length > 0,
    };
  }
}

function sameMarks(a: readonly Mark[], b: readonly Mark[]): boolean {
  return a.length === b.length && a.every((m, i) => m === b[i]);
}

/** What pieces say, for those that name no place in the part and no note: it stays as it is in every later draft. */
const SAID = new WeakMap<readonly Piece[], Presented>();

/** A paragraph's pieces as the agent reads them; with `looks`, each text carries its own face (looks.ts). */
export function present(
  pieces: readonly Piece[],
  wdoc: WDoc,
  looks: LookBase | null = null,
): Presented {
  const first = firstRead(pieces);
  const had = looks === null ? SAID.get(first) : undefined;
  if (had !== undefined) return had;
  const p = new Presenter(wdoc, looks);
  p.pieces(pieces);
  const said = p.result();
  if (looks === null && !p.numbered && said.units.length === 0) SAID.set(first, said);
  return said;
}
