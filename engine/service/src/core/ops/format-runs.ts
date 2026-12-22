// format_runs resolved: the span `expect` names (the whole block when absent), matched as replace_text matches, the
// runs inside it that need the format, and every reason the span may not take it. A field's runs and a note's
// reference run take its marks and its face, as Word's do; other atoms keep their runs as they were, and the receipt
// says so.
import type { Mark, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import { ownStamp, type FormatRuns } from "@agentic-office/types";
import {
  effectiveProps,
  findStyle,
  isLinkStyle,
  langOf,
  languageSlot,
  linkStyle,
  readRunProps,
  textSlot,
  type LanguageSlot,
  type RunProps,
} from "../styles/index.ts";
import { builtinShown, builtinStyle, builtinXml, type BuiltinStyle } from "../styles/builtins.ts";
import type { RunFormat } from "../revisions/write/index.ts";
import { attr, child, type Named, type Revision, type WPara } from "../wml/index.ts";
import { TOKEN } from "../xml/index.ts";
import { formatPlan, type FormatPlan, type RunsPlan } from "./format-plan.ts";
import { layoutOf, type AtomSeg, type CharSeg, type Layout, type TextSeg } from "./layout.ts";
import { pickSpan } from "./replace.ts";
import { ownBy, pendingChange, refuse, type Context, type Found, type Target } from "./targets.ts";

type Shown = TextSeg | CharSeg;
interface Span {
  readonly from: number;
  readonly to: number;
}
const MOVES = new Set<Revision["kind"]>(["moveFrom", "moveTo"]);

/** The marks the format sets, true or false, as the projection names them. */
export function declaredMarks(op: FormatRuns): Partial<Record<Mark, boolean>> {
  const out: Partial<Record<Mark, boolean>> = {};
  if (op.bold !== undefined) out.b = op.bold;
  if (op.italic !== undefined) out.i = op.italic;
  if (op.underline !== undefined) out.u = op.underline;
  if (op.strike !== undefined) out.s = op.strike;
  if (op.script !== undefined) {
    out.sup = op.script === "superscript";
    out.sub = op.script === "subscript";
  }
  return out;
}

/** Whether a run's effective properties already show what the marks ask. */
function shows(props: RunProps, marks: Partial<Record<Mark, boolean>>): boolean {
  const has: Record<Mark, boolean> = {
    b: props.b === true,
    i: props.i === true,
    u: props.u === true,
    s: props.s === true || props.dstrike === true,
    sup: props.vert === "sup",
    sub: props.vert === "sub",
  };
  return (Object.entries(marks) as [Mark, boolean][]).every(([m, on]) => has[m] === on);
}

/** The direct properties clear would remove: any but the character style. */
function hasDirect(direct: RunProps): boolean {
  return Object.keys(direct).length > 0;
}

const FACE_FIELDS = ["color", "highlight", "font", "size", "language"] as const;
/** The format sets a face field. */
const setsFace = (f: RunFormat): boolean => FACE_FIELDS.some((k) => f[k] !== undefined);

/**
 * Whether a run's own properties already hold the face the format asks: a value, or none where it asks null. `slot`:
 * the w:lang slot that checks the run's text, which a language taken off takes.
 */
export function holdsFace(direct: RunProps, f: RunFormat, slot: LanguageSlot): boolean {
  const same = (want: string | null | undefined, have: string | undefined): boolean =>
    want === undefined ||
    (want === null ? have === undefined : have?.toLowerCase() === want.toLowerCase());
  // A theme font beside a face wins in Word, so only faces in every slot hold a face asked for.
  const faces =
    direct.fonts === undefined ||
    Object.values(direct.fonts).every((v) => v === undefined || "face" in v);
  const own = direct.fonts !== undefined || direct.font !== undefined ? "own" : undefined;
  const font = f.font === null ? own : faces ? direct.font : undefined;
  const size = f.size === undefined || f.size === null ? f.size : String(Math.round(f.size * 2));
  return (
    same(f.color, direct.color) &&
    same(f.highlight, direct.highlight) &&
    same(f.font, font) &&
    same(size, direct.sz) &&
    same(
      f.language,
      langOf(direct, f.language === undefined || f.language === null ? slot : languageSlot(f.language)),
    )
  );
}

/**
 * A change in the span a format would have to rewrite: a move, or another author's format change, since a run holds
 * one. Their insertion takes our format change on its runs, and their deletion is left as it is.
 */
function foreignIn(
  c: Context,
  t: Target,
  layout: Layout,
  from: number,
  to: number,
): RefusalReason | null {
  const own = ownBy(c.stamp);
  for (const s of layout.segments) {
    const inside = s.k === "gone" ? s.from > from && s.from < to : s.from < to && s.to > from;
    if (!inside || s.k === "atom") continue;
    const revs = s.k === "gone" ? s.revs : s.leaf.revs;
    if (revs.some((r) => MOVES.has(r.kind)))
      return { code: "unsafe_revision_shape", anchor: t.anchor, shape: "span_crosses_move" };
    const theirs =
      s.k !== "gone" && s.leaf.format !== null && !own(s.leaf.format) ? s.leaf.format : null;
    if (theirs !== null)
      return {
        code: "overlaps_foreign_revision",
        anchor: t.anchor,
        revision: pendingChange(theirs, layout.text.slice(s.from, s.to)),
      };
  }
  return null;
}

/** The character style's id, and the built-in style the document lacks that it names, added untracked. */
function characterStyle(
  c: Context,
  op: FormatRuns,
): Found<{ readonly id: string | null | undefined; readonly built: BuiltinStyle | null }> {
  if (op.link === true) return { ok: true, value: linkStyle(c.wdoc.sheet) };
  if (op.characterStyle === undefined || op.characterStyle === null)
    return { ok: true, value: { id: op.characterStyle, built: null } };
  const found = findStyle(c.wdoc.sheet, op.characterStyle, "character");
  if (found.ok) return { ok: true, value: { id: found.style.id, built: null } };
  const built = builtinStyle(c.wdoc.sheet, op.characterStyle, "character");
  return built !== null
    ? { ok: true, value: { id: built.id, built } }
    : refuse({
        code: "style_not_found",
        style: op.characterStyle,
        type: "character",
        latent: found.latent,
        candidates: found.candidates,
      });
}

/**
 * What taking a link's look off the span changes of `f`: a link's character style where a run has it, any other kept,
 * and an underline of the runs' own.
 */
function unlinked(c: Context, n: Named, layout: Layout, span: Span, f: RunFormat): RunFormat {
  const styled = layout.segments.some(
    (s) =>
      (s.k === "text" || s.k === "char") &&
      s.from < span.to &&
      s.to > span.from &&
      isLinkStyle(c.wdoc.sheet, readRunProps(n, child(n, s.leaf.run, "w:rPr")).rStyle ?? undefined),
  );
  return { ...f, underline: null, ...(styled ? { characterStyle: null } : {}) };
}

/** The runs of the span whose formatting changes, each with its part of the span. */
function changing(
  n: Named,
  layout: Layout,
  { from, to }: Span,
  format: RunFormat,
  marks: Partial<Record<Mark, boolean>>,
): RunsPlan["runs"] {
  const byRun = new Map<number, Shown[]>();
  for (const s of layout.segments)
    if ((s.k === "text" || s.k === "char") && s.from < to && s.to > from)
      byRun.set(s.leaf.run, [...(byRun.get(s.leaf.run) ?? []), s]);
  const out: { run: number; from: number; to: number }[] = [];
  for (const [run, segs] of byRun) {
    const leaf = segs[0]?.leaf;
    if (leaf === undefined) continue;
    const rStyle = readRunProps(n, child(n, run, "w:rPr")).rStyle;
    const need =
      (format.clear === true && hasDirect(leaf.direct)) ||
      (format.characterStyle !== undefined && format.characterStyle !== rStyle) ||
      (format.underline === null && leaf.direct.u !== undefined) ||
      !shows(leaf.props, marks) ||
      !holdsFace(leaf.direct, format, textSlot(segs.map((s) => (s.k === "text" ? s.text : "")).join("")));
    if (!need) continue;
    const lo = Math.max(from, Math.min(...segs.map((s) => s.from)));
    const hi = Math.min(to, Math.max(...segs.map((s) => s.to)));
    out.push({ run, from: lo, to: hi });
  }
  return out.sort((a, b) => a.from - b.from);
}

const NOTE_REFS = ["w:footnoteReference", "w:endnoteReference"];
const GONE = new Set(["w:del", "w:moveFrom"]);

/** The runs between token indexes `from` and `to` that no deletion or move removes. */
function liveRuns(n: Named, from: number, to: number): number[] {
  const out: number[] = [];
  for (let i = from; i <= to; i++) {
    if (n.name[i] !== "w:r" || n.t.kind[i] !== TOKEN.start) continue;
    let up = n.t.parent[i] ?? -1;
    while (up >= 0 && n.name[up] !== "w:p" && !GONE.has(n.name[up] ?? ""))
      up = n.t.parent[up] ?? -1;
    if (up < 0 || n.name[up] === "w:p") out.push(i);
  }
  return out;
}

/**
 * The runs of an atom that a run format reaches, as Word's does: every run of a field, its result's included, and a
 * note's reference run. Null for an atom that keeps its runs: a picture, a symbol, hidden text, a control, a
 * field that never ends.
 */
function reachedRuns(n: Named, a: AtomSeg): number[] | null {
  const at = a.first;
  if (n.name[at] === "w:fldSimple") return liveRuns(n, at, n.t.pair[at] ?? at);
  if (n.name[at] !== "w:r") return null;
  if (NOTE_REFS.some((name) => child(n, at, name) >= 0)) return [at];
  if (child(n, at, "w:fldChar") >= 0 && a.last !== at) return liveRuns(n, at, a.last);
  return null;
}

/** A run whose pending format change is another author's, which a format may not rewrite. */
function theirFormat(c: Context, n: Named, run: number): boolean {
  const rPr = child(n, run, "w:rPr");
  const change = rPr < 0 ? -1 : child(n, rPr, "w:rPrChange");
  return (
    change >= 0 && !ownStamp(c.stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"))
  );
}

/**
 * Each atom of the span: its runs that need the marks or the face, whole, or the atom's token when it keeps its runs.
 * Marks and a face reach an atom, as Word gives a field's every run the look of the words around it: a character
 * style or a clear keeps every atom as it was.
 */
function atomsIn(
  c: Context,
  n: Named,
  p: WPara,
  layout: Layout,
  span: Span,
  op: FormatRuns,
  format: RunFormat,
): { readonly runs: RunsPlan["runs"]; readonly kept: string[] } {
  const marks = declaredMarks(op);
  const reaches = op.characterStyle === undefined && op.clear !== true && op.link === undefined;
  const runs: { run: number; from: number; to: number; whole: true }[] = [];
  const kept: string[] = [];
  const sheet = c.wdoc.sheet;
  for (const s of layout.segments) {
    if (s.k !== "atom" || s.from >= span.to || s.to <= span.from) continue;
    const reached = reaches ? reachedRuns(n, s) : null;
    if (reached === null || reached.some((run) => theirFormat(c, n, run))) {
      kept.push(s.token);
      continue;
    }
    for (const run of reached) {
      const read = readRunProps(n, child(n, run, "w:rPr"));
      const props = effectiveProps(
        sheet,
        p.styleId ?? sheet.defaultParagraph,
        read.rStyle,
        read.props,
      );
      if (!shows(props, marks) || !holdsFace(read.props, format, textSlot("")))
        runs.push({ run, from: s.from, to: s.to, whole: true });
    }
  }
  return { runs, kept };
}

/** The run format an op asks for, its character style by id. */
export function runFormatOf(op: FormatRuns, characterStyle: string | null | undefined): RunFormat {
  const out: { -readonly [K in keyof RunFormat]: RunFormat[K] } = {};
  if (op.bold !== undefined) out.bold = op.bold;
  if (op.italic !== undefined) out.italic = op.italic;
  if (op.underline !== undefined) out.underline = op.underline;
  if (op.strike !== undefined) out.strike = op.strike;
  if (op.script !== undefined) out.script = op.script;
  if (characterStyle !== undefined) out.characterStyle = characterStyle;
  if (op.clear === true) out.clear = true;
  if (op.color !== undefined) out.color = op.color;
  if (op.highlight !== undefined) out.highlight = op.highlight;
  if (op.font !== undefined) out.font = op.font;
  if (op.size !== undefined) out.size = op.size;
  if (op.language !== undefined) out.language = op.language;
  return out;
}

export function resolveRuns(
  c: Context,
  op: FormatRuns,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const layout = layoutOf(p, c.wdoc, (el) => n.name[el] === "w:t");
  if (layout === null)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `layout ${t.anchor}` });
  let span = { from: 0, to: layout.text.length };
  const notes: ReceiptNote[] = [];
  if (op.expect !== undefined) {
    const picked = pickSpan({ ...op, expect: op.expect }, index, t, layout.text);
    if (!picked.ok) return picked;
    span = picked.value.span;
    notes.push(...picked.value.notes);
  }
  const style = characterStyle(c, op);
  if (!style.ok) return style;
  const foreign = foreignIn(c, t, layout, span.from, span.to);
  if (foreign !== null) return refuse(foreign);
  const asked = runFormatOf(op, style.value.id);
  const format = op.link === false ? unlinked(c, n, layout, span, asked) : asked;
  const marks = declaredMarks(op);
  const atoms = atomsIn(c, n, p, layout, span, op, format);
  const runs = [...changing(n, layout, span, format, marks), ...atoms.runs].sort(
    (a, b) => a.from - b.from,
  );
  // Words may have a link's look already, or none to take off: their link still changes (set_link).
  if (runs.length === 0 && op.link === undefined)
    return refuse({ code: "no_change", index, why: "already_formatted" });
  if (atoms.kept.length > 0)
    notes.push({ note: "atoms_unformatted", anchor: t.anchor, atoms: atoms.kept });
  const built = style.value.built;
  if (built !== null)
    notes.push({
      note: "definition_added",
      what: "style",
      name: builtinShown(c.wdoc.sheet, built),
    });
  const text = t.block.body.k === "text" ? t.block.body.text : "";
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      runs: { layout, from: span.from, to: span.to, format, runs },
      declared: {
        what: "run",
        text,
        span,
        ...(Object.keys(marks).length > 0 ? { marks } : {}),
      },
      notes,
      ...(built === null
        ? {}
        : { defines: [{ k: "style", id: built.id, xml: builtinXml(c.wdoc.sheet, built) }] }),
    }),
  };
}
