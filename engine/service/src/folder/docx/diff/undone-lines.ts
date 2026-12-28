// Whole lines typed as a reject beside them leaves them. A reject puts a deleted paragraph back as a line of its own,
// takes a new one out, and joins two lines a reviewer parted: a save that also wrote the same from the lines, as the
// agent typed them, would do it twice. Such lines are read as the document had them, so the reject alone acts. Where the
// lines say something else besides, they and the reject wait together, with what to write.
import type { PendingChange } from "@agentic-office/contracts";
import type { FolderLine, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { pendingLine } from "@agentic-office/contracts/view";
import type { AnchorId } from "@agentic-office/types";
import { readAttach } from "../parse/attach.ts";
import { authorless } from "./attach-lines.ts";
import { asItWas, type BaseEntry, type BaseView } from "./base.ts";
import { lineText, sameList } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import { alike, leftBy } from "./reject-reading.ts";
import { wordsOut } from "./reject-edit.ts";

type Block = Extract<FolderLine, { kind: "block" }>;

export interface UndoneLines {
  readonly lines: ReadonlyMap<string, readonly FolderLine[]>;
  /** The lines that say something else besides: each gives no change. */
  readonly problems: readonly FolderProblem[];
  /** The lines each of those waits with: the ↳ lines of its rejects. */
  readonly joined: readonly (readonly LineAt[])[];
  /** The paragraphs whose lines are gone as the rejects take them out. */
  readonly spared: ReadonlySet<AnchorId>;
}

/** The changes the ↳ lines reject under a paragraph, and those lines' places. */
interface Rejects {
  readonly all: PendingChange[];
  readonly at: LineAt[];
}

const said = (s: string): Refusal => ({ code: "not_expressible", capability: "review_accept_reject", said: s });
const flat = (s: string): string => s.replace(/\s+/gu, " ").trim();
const cut = (s: string): string => (flat(s).length > 60 ? `${flat(s).slice(0, 60)}…` : flat(s));
const wordsIn = (l: Block): string => tokensMatchText(l.text);

/** Every rejected change by the paragraph that lists it: under its own line first, else the first listed so. */
function rejectsOf(view: BaseView, lines: readonly FolderLine[]): Map<AnchorId, Rejects> {
  const turned = lines.flatMap((l) => {
    const fact = l.kind === "attach" ? readAttach(l.raw) : null;
    return l.kind === "attach" && fact?.k === "pending" && fact.verb === "reject" ? [l] : [];
  });
  const out = new Map<AnchorId, Rejects>();
  if (turned.length === 0) return out;
  const listed = new Map<string, { readonly on: AnchorId; readonly p: PendingChange }[]>();
  for (const [on, { block }] of view.base.blocks)
    for (const p of "text" in block ? block.pending : []) {
      const raw = authorless(pendingLine(p).slice(2));
      listed.set(raw, [...(listed.get(raw) ?? []), { on, p }]);
    }
  for (const l of turned) {
    const same = listed.get(authorless(l.raw)) ?? [];
    const k = Math.max(0, same.findIndex((x) => x.on === l.owner));
    const [hit] = same.splice(k, 1);
    if (hit === undefined) continue;
    const r = out.get(hit.on) ?? { all: [], at: [] };
    r.all.push(hit.p);
    r.at.push(l.at);
    out.set(hit.on, r);
  }
  return out;
}

const textOfBlock = (b: BaseEntry | undefined): string | null =>
  b?.line.kind === "block" && "text" in b.block ? b.block.text : null;

/** The words of each paragraph deleted whole before block `b` whose every change the save rejects, in order. */
function putBack(b: BaseEntry, rejected: readonly PendingChange[]): string[] {
  const out: string[] = [];
  let [text, whole] = ["", true];
  for (const p of "text" in b.block ? b.block.pending : []) {
    if (p.carried !== true) continue;
    whole &&= rejected.includes(p) && (p.kind === "deletion" || p.kind === "para_mark_deletion");
    text += p.text;
    if (p.kind !== "para_mark_deletion") continue;
    if (whole && text.trim() !== "") out.push(text);
    [text, whole] = ["", true];
  }
  return out;
}

class Undone {
  readonly problems: FolderProblem[] = [];
  readonly joined: (readonly LineAt[])[] = [];
  readonly spared = new Set<AnchorId>();
  private readonly lines: FolderLine[];
  private readonly rejects: ReadonlyMap<AnchorId, Rejects>;
  private readonly view: BaseView;

  constructor(view: BaseView, lines: readonly FolderLine[]) {
    this.view = view;
    this.lines = [...lines];
    this.rejects = rejectsOf(view, lines);
  }

  private find(a: AnchorId): number {
    return this.lines.findIndex((l) => l.kind !== "attach" && l.kind !== "fixed" && l.anchor === a);
  }

  private hold(l: Block, withLines: readonly LineAt[], why: string, instead: string | null): void {
    this.problems.push(problem(said(why), l.at, lineText(l), instead));
    if (withLines.length > 0) this.joined.push([l.at, ...withLines]);
  }

  /** The new line right over the line of `b`, no other line between, whose words are most like `text`; -1 for none. */
  private typedOver(b: BaseEntry, text: string): number {
    for (let k = this.find(b.anchor) - 1; k >= 0; k--) {
      const l = this.lines[k];
      if (l?.kind !== "block" || l.anchor !== "new") return -1;
      if (alike(text, wordsIn(l))) return k;
    }
    return -1;
  }

  /**
   * The new lines right over the line of `b` that a deleted paragraph the save rejects the deletion of comes back as. A
   * new line under one of them waits, as the save would put it over the paragraph.
   */
  private typedBack(b: BaseEntry, r: Rejects): void {
    for (const text of putBack(b, r.all).reverse()) {
      const k = this.typedOver(b, text);
      const l = this.lines[k];
      if (l?.kind !== "block") continue;
      if (flat(wordsIn(l)) !== flat(text)) {
        this.hold(
          l,
          r.at,
          `The reject puts "${cut(text)}" back here as a line of its own, and your line would stand beside it: take your line out, save, and edit the line that is back; or, for your line alone, write accept on those ↳ lines.`,
          null,
        );
        continue;
      }
      this.lines.splice(k, 1);
      for (const x of this.lines.slice(k, this.find(b.anchor)))
        if (x.kind === "block")
          this.hold(
            x,
            [],
            `This line goes under "${cut(text)}", which the reject puts back in this save: it goes in with a save after this one.`,
            null,
          );
    }
  }

  /** The lines after `b` it runs on into once the save's rejects take the breaks between them out, `b` first. */
  private run(b: BaseEntry): BaseEntry[] {
    const out = [b];
    const seq = this.view.groups.get(b.group) ?? [];
    for (let at = b; this.rejects.get(at.anchor)?.all.some((p) => p.kind === "para_mark_insertion" && p.carried !== true); ) {
      const next = seq[at.order + 1];
      if (next === undefined || textOfBlock(next) === null) return [];
      out.push(next);
      at = next;
    }
    return out;
  }

  private left(b: BaseEntry): string {
    const own = (this.rejects.get(b.anchor)?.all ?? []).filter(
      (p) => p.carried !== true && (p.kind === "insertion" || p.kind === "deletion"),
    );
    return leftBy(textOfBlock(b) ?? "", own).text;
  }

  /** A line typed as the one its rejects join, the others gone; or a new one the rejects take out, gone too. */
  private joinedLines(b: BaseEntry, r: Rejects): void {
    const run = this.run(b);
    if (run.length < 2) return;
    const k = this.find(b.anchor);
    if (this.left(b).trim() === "") {
      if (k < 0) this.spared.add(b.anchor);
      return;
    }
    const gone = run.slice(1).filter((x) => this.find(x.anchor) < 0);
    const l = this.lines[k];
    if (gone.length === 0 || l?.kind !== "block" || b.line.kind !== "block") return;
    const same = gone.length === run.length - 1 && flat(wordsIn(l)) === flat(run.map((x) => this.left(x)).join(""));
    const back = gone.flatMap((x) => (x.line.kind === "block" ? [{ ...x.line, at: l.at }] : []));
    this.lines.splice(k, 1, same ? { ...b.line, at: l.at } : l, ...back);
    if (!same)
      this.hold(
        l,
        r.at,
        `The reject takes the paragraph break after this line out, so it runs on into "${cut(textOfBlock(gone[0]) ?? "")}", the line your save takes out: leave both lines as they were for the reject, and edit the line they make in a save after this one.`,
        `${lineText(b.line)}\n${gone.map((x) => lineText(x.line)).join("\n")}`,
      );
  }

  /** A line a reviewer moved whole, typed at another place without its anchor: that line, moved back. */
  private movedLine(b: BaseEntry, r: Rejects): void {
    const text = flat(textOfBlock(b) ?? "");
    if (text === "" || this.find(b.anchor) >= 0) return;
    if (!r.all.some((p) => p.kind === "move" && flat(p.text) === text)) return;
    const k = this.lines.findIndex((l) => l.kind === "block" && l.anchor === "new" && flat(wordsIn(l)) === text);
    const l = this.lines[k];
    if (l?.kind === "block") this.lines[k] = { ...l, anchor: b.anchor };
  }

  /** The lines that have the words of a move back at their old place, where its reject puts them itself. */
  private movedWords(b: BaseEntry, r: Rejects): void {
    for (const p of r.all.filter((x) => x.kind === "move" && x.text.trim() !== ""))
      for (const l of this.lines) {
        if (l.kind !== "block" || l.anchor === "new" || l.anchor === b.anchor) continue;
        const was = textOfBlock(this.view.entries.get(l.anchor));
        if (was === null || wordsIn(l).split(p.text).length <= was.split(p.text).length) continue;
        this.hold(
          l,
          r.at,
          `The reject puts "${cut(p.text)}" back at its old place itself, so a save would write it twice: leave it out of this line, and leave the line it was moved to as it was.`,
          lineText({ ...l, text: wordsOut(l.text, p.text) }),
        );
      }
  }

  read(): readonly FolderLine[] {
    for (const [a, r] of this.rejects) {
      const b = this.view.entries.get(a);
      if (b === undefined) continue;
      this.typedBack(b, r);
      this.joinedLines(b, r);
      this.movedLine(b, r);
      this.movedWords(b, r);
    }
    return this.lines;
  }
}

/** The agent's lines with those typed as a reject of the save leaves them read as the document had them. */
export function undoneLines(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): UndoneLines {
  const out = new Map(now);
  const problems: FolderProblem[] = [];
  const joined: (readonly LineAt[])[] = [];
  const spared = new Set<AnchorId>();
  for (const [path, lines] of now) {
    if (view.readOnly.has(path) || asItWas(view, path, lines)) continue;
    const u = new Undone(view, lines);
    out.set(path, sameList(lines, u.read()));
    problems.push(...u.problems);
    joined.push(...u.joined);
    for (const a of u.spared) spared.add(a);
  }
  return { lines: out, problems, joined, spared };
}
