// The typeface and size a document's words, paragraph marks and list numbers state of their own though they only copy
// their paragraph style's, as many programs write them on every run. A copy goes along when the style's change: in each
// slot of w:rFonts by itself, the reading set over words (w:ruby's w:rt) and the text of a box included, so that a new
// typeface of a style is the one all of its words are drawn in. What differs from the style's old look is the author's
// own: it stays, and the change names the lines that keep it.
import type { AnchorId, DocOp, PartName, SetParagraph, TurnStamp } from "@agentic-office/types";
import { scriptsTold } from "@agentic-office/contracts/marks";
import type { KeptLook } from "@agentic-office/contracts";
import { markProps, rewrittenIn, runProps, underAnother, type Rewritten } from "../constructs/marked.ts";
import { shownText } from "../projection/box-words.ts";
import { numberingOf } from "../projection/describe.ts";
import type { StoryView, ViewBlock } from "../projection/model.ts";
import type { RunFormat } from "../revisions/write/index.ts";
import {
  effectiveProps,
  paragraphStyleId,
  readRunProps,
  styleChain,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import { slotsAsked } from "../styles/run-fonts.ts";
import type { LevelFollows } from "../styles/level-follows.ts";
import { listLevel, type LevelDef } from "../styles/numbering.ts";
import { child, children, wVal, type Named, type WDoc, type WPara } from "../wml/index.ts";
import { textContent } from "../xml/index.ts";
import { sheetWith } from "./first-look.ts";
import { after, copied, keptIn, lookOf, together, type Look } from "./look-copies.ts";
import { styleAsked } from "./style-asked.ts";
import { locateTarget, textParagraph, type Context } from "./targets.ts";

/** A run, or a paragraph's mark, that goes along with its style: what comes off it, or is set, in its own properties. */
export interface Follow {
  readonly part: PartName;
  readonly n: Named;
  /** Its w:r, or the mark's w:p. */
  readonly el: number;
  readonly mark: boolean;
  readonly format: RunFormat;
  readonly anchor: AnchorId;
  readonly text: string;
  /** Its block is one of text, which a format is declared on. */
  readonly words: boolean;
}

/** What goes along with the new face of one style, and the lines that keep a look of their own. */
export interface StyleFollows {
  readonly runs: readonly Follow[];
  readonly levels: readonly LevelFollows[];
  readonly kept: readonly KeptLook[];
}
const NONE: StyleFollows = { runs: [], levels: [], kept: [] };

/** The sheet before and after the batch gives its styles their faces, and those styles. */
interface Turn {
  readonly was: StyleSheet;
  readonly now: StyleSheet;
  readonly styles: ReadonlySet<string>;
}

const setsLook = (op: DocOp): op is SetParagraph =>
  op.op === "set_paragraph" && op.toStyle === true && [op.font, op.fonts, op.size].some((x) => x !== undefined);

/** Style `id` with the typefaces and the size `op` names, one the file leaves out made as Word has it. */
function withLook(sheet: StyleSheet, id: string, op: SetParagraph): StyleSheet {
  const run: RunProps = {
    fonts: Object.fromEntries([...slotsAsked(op, null)].flatMap(([slot, face]) => (face === null ? [] : [[slot, { face }]]))),
    ...(op.size === undefined ? {} : { sz: String(Math.round(op.size * 2)) }),
  };
  const blank = { id, type: "paragraph", name: id, basedOn: null, next: null, rPr: {}, outlineLvl: null, numPr: null };
  const made = { ...blank, conditional: new Map(), para: {}, borders: {}, sides: {}, stops: [] };
  const held = sheet.byId.has(id) ? sheet : { ...sheet, byId: new Map(sheet.byId).set(id, made) };
  return sheetWith(held, id, run);
}

function turnOf(c: Context, ops: readonly DocOp[]): Turn {
  const was = c.wdoc.sheet;
  let now = was;
  const styles = new Set<string>();
  for (const op of ops.filter(setsLook)) {
    const t = locateTarget(c, op.anchor);
    const p = t.ok ? textParagraph(c, t.value) : t;
    if (!p.ok) continue;
    const { id } = styleAsked(c, op, p.value);
    styles.add(id);
    now = withLook(now, id, op);
  }
  return { was, now, styles };
}

/** A paragraph's style whose change reaches it: the nearest it is based on that the batch changes, or null. */
const changedFor = (turn: Turn, style: string): string | null =>
  styleChain(turn.was, style).findLast((s) => turn.styles.has(s.id))?.id ?? (turn.styles.has(style) ? style : null);

/** The paragraphs a story's blocks show, by token, with what each takes from its table. */
function parasOf(story: StoryView): ReadonlyMap<number, WPara> {
  return new Map(
    story.blocks.flatMap((b) => {
      const held = b.body.k === "opaque" ? (b.body.held ?? []).map((h) => h.para) : [];
      const own = b.source.k === "p" || b.source.k === "object" || b.source.k === "sect" ? [b.source.para] : [];
      return [...own, ...held].map((p) => [p.at, p] as const);
    }),
  );
}

const paragraphAt = (n: Named, el: number): number => {
  let at = el;
  while (at >= 0 && n.name[at] !== "w:p") at = n.t.parent[at] ?? -1;
  return at;
};

/** A run's words, "" for a run that holds none a reader sees. */
const wordsOf = (n: Named, run: number): string =>
  children(n, run)
    .filter((c) => n.name[c] === "w:t")
    .map((c) => textContent(n.t, c))
    .join("");

const READING = "w:rt";
const within = (n: Named, el: number, names: readonly string[]): boolean => {
  for (let at = el; at >= 0 && n.name[at] !== "w:p"; at = n.t.parent[at] ?? -1)
    if (names.includes(n.name[at] ?? "")) return true;
  return false;
};

/** A paragraph a list level numbers: what its number is drawn in beside the level's own look, before and after. */
interface Numbered {
  readonly changed: string | null;
  readonly was: Look;
  readonly now: Look;
  readonly anchor: AnchorId;
  readonly label: string;
}

class Reader {
  private readonly runs = new Map<string, Follow[]>();
  private readonly kept = new Map<string, Map<string, KeptLook>>();
  private readonly paras = new Map<number, ReadonlyMap<number, WPara>>();
  private readonly c: Context;
  private readonly turn: Turn;

  constructor(c: Context, turn: Turn) {
    this.c = c;
    this.turn = turn;
  }

  /** Whether the batch changes the style a run or a mark is under, and what it is drawn in by its styles then and now. */
  private under(r: Rewritten, rStyle: string | null) {
    const at = paragraphAt(r.n, r.el);
    const story = this.c.bound.stories[r.story];
    if (story === undefined) return null;
    const paras = this.paras.get(r.story) ?? parasOf(story.story);
    this.paras.set(r.story, paras);
    const pPr = child(r.n, at, "w:pPr");
    const own = pPr < 0 ? -1 : child(r.n, pPr, "w:pStyle");
    const style = paragraphStyleId(this.turn.was, own < 0 ? null : (wVal(r.n, own) ?? null));
    const changed = changedFor(this.turn, style);
    if (changed === null) return null;
    const cell = paras.get(at)?.cell ?? null;
    const [was, now] = [this.turn.was, this.turn.now].map((s) => lookOf(s, effectiveProps(s, style, rStyle, {}, cell)));
    return was === undefined || now === undefined ? null : { changed, was, now, story };
  }

  read(name: "w:r" | "w:p"): void {
    const mark = name === "w:p";
    for (const r of rewrittenIn(this.c.bound.view, name, mark ? markProps : runProps)) {
      const { props, rStyle } = readRunProps(r.n, r.held);
      const own = lookOf(this.turn.was, props);
      if (own.faces.size === 0 && own.size === undefined) continue;
      const u = this.under(r, rStyle);
      const block = u?.story.story.blocks[r.block];
      const anchor = u?.story.anchors[r.block];
      if (u === null || block === undefined || anchor === undefined) continue;
      const held = underAnother(r.n, r.held, this.c.stamp);
      const format = held ? null : copied(own, u.was, u.now);
      const text = shownText(block.body);
      if (format !== null) {
        const { part } = u.story.story;
        const follow = { part, n: r.n, el: r.el, mark, format, anchor, text, words: block.body.k === "text" };
        this.runs.set(u.changed, [...(this.runs.get(u.changed) ?? []), follow]);
      }
      if (mark || r.twin || within(r.n, r.el, [READING, "w:moveFrom"])) continue;
      const words = wordsOf(r.n, r.el);
      const look = words.trim() === "" ? null : keptIn(own, u.was, u.now, format, scriptsTold(words, props));
      if (look !== null) this.keep(u.changed, u.story.anchors, block, anchor, look, text);
    }
  }

  private keep(
    style: string,
    anchors: readonly AnchorId[],
    block: ViewBlock,
    anchor: AnchorId,
    look: string,
    text: string,
  ): void {
    const had = this.kept.get(style)?.get(anchor);
    const looks = had === undefined ? look : had.look.split(" and ").includes(look) ? had.look : `${had.look} and ${look}`;
    const body = block.body.k === "text" ? block.body : null;
    const table = body?.cell == null ? undefined : anchors[body.cell.table];
    this.keepLine(style, {
      anchor,
      look: looks,
      text: `${body?.list?.label == null ? "" : `${body.list.label} `}${text}`,
      ...(body?.headingLevel == null ? {} : { heading: true as const }),
      ...(table === undefined ? {} : { table }),
    });
  }

  private keepLine(style: string, line: KeptLook): void {
    const lines = this.kept.get(style) ?? new Map<string, KeptLook>();
    this.kept.set(style, lines.set(line.numbers === true ? `${line.anchor} numbers` : line.anchor, line));
  }

  /**
   * The list levels whose numbers copy the look of every paragraph they number, by the style whose change reaches
   * them; numbers in a typeface of their own are named by the first line they stand at.
   */
  levels(): ReadonlyMap<string, LevelFollows[]> {
    const { wdoc, bound } = this.c;
    const users = new Map<LevelDef, Numbered[]>();
    for (const { story, anchors } of bound.stories)
      story.blocks.forEach((b, i) => {
        const p = b.source.k === "p" ? b.source.para : null;
        const anchor = anchors[i];
        if (p === null || anchor === undefined || b.body.k !== "text") return;
        const style = paragraphStyleId(wdoc.sheet, p.styleId);
        const num = numberingOf(wdoc, p, style);
        const level = num === null ? undefined : listLevel(wdoc.numbering, wdoc.sheet, num.numId, num.ilvl);
        if (level === undefined || (level.run.fonts === undefined && level.run.sz === undefined)) return;
        const [was, now] = this.marked(p, style);
        const user = { changed: changedFor(this.turn, style), was, now, anchor, label: b.body.list?.label ?? "" };
        users.set(level, [...(users.get(level) ?? []), user]);
      });
    const out = new Map<string, LevelFollows[]>();
    for (const [level, all] of users) {
      const own = lookOf(wdoc.sheet, level.run);
      const first = all.find((u) => u.changed !== null);
      if (first === undefined || first.changed === null) continue;
      const format = together(all.map((u) => ({ was: u.was, format: copied(own, u.was, u.now) })), own);
      if (format !== null) out.set(first.changed, [...(out.get(first.changed) ?? []), { k: "level_follows", level: level.at, format }]);
      // A bullet's typeface is that of its sign, as Symbol is, and no look of the text.
      const look = level.fmt === "bullet" ? null : keptIn(own, first.was, first.now, format, scriptsTold(first.label));
      if (look !== null) this.keepLine(first.changed, { anchor: first.anchor, look, text: first.label, numbers: true });
    }
    return out;
  }

  /** What a paragraph's mark is drawn in, which its number takes, before the change and after it. */
  private marked(p: WPara, style: string): readonly [Look, Look] {
    const { was, now } = this.turn;
    const cell = p.cell ?? null;
    const bare = (s: StyleSheet): Look => lookOf(s, effectiveProps(s, style, null, {}, cell));
    const left = after(p.markProps, copied(lookOf(was, p.markProps), bare(was), bare(now)));
    return [lookOf(was, effectiveProps(was, style, null, p.markProps, cell)), lookOf(now, effectiveProps(now, style, null, left, cell))];
  }

  of(): ReadonlyMap<string, StyleFollows> {
    this.read("w:r");
    this.read("w:p");
    const levels = this.levels();
    return new Map(
      [...this.turn.styles].map((id) => [
        id,
        { runs: this.runs.get(id) ?? [], levels: levels.get(id) ?? [], kept: [...(this.kept.get(id)?.values() ?? [])] },
      ]),
    );
  }
}

const read = new WeakMap<WDoc, WeakMap<readonly DocOp[], ReadonlyMap<string, StyleFollows>>>();

/**
 * What goes along when `op` gives style `id` a typeface or a size, and what does not, each line said by the nearest of
 * the styles the batch changes: all of a batch's styles change together, so that a line under two of them follows once.
 */
export function styleFollows(c: Context, op: SetParagraph, id: string): StyleFollows {
  if (!setsLook(op)) return NONE;
  const batch = c.batch ?? [op];
  const had = read.get(c.wdoc) ?? new WeakMap<readonly DocOp[], ReadonlyMap<string, StyleFollows>>();
  read.set(c.wdoc, had);
  const all = had.get(batch) ?? new Reader(c, turnOf(c, batch)).of();
  had.set(batch, all);
  return all.get(id) ?? NONE;
}
