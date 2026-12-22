// A look written on one paragraph of a slide: every text run's a:rPr and the paragraph's a:pPr, through deck-write's
// BodyWork, so a body is spliced once whatever the batch writes in it. A value is stated, or dropped (null) so the
// paragraph takes its class's value from the chain; the look its a:pPr states for its text takes the value as its runs
// do, or a dropped one would still show. Proofing marks go from the runs a write rewrites, as deck-write's
// writes drop them.
import { scriptsIn, type Script } from "@agentic-office/contracts/marks";
import type { AnchorId, DeckNodeKind, OpId } from "@agentic-office/types";
import { bulletIndents, numberedIndents } from "../../deck-write/bullet-off.ts";
import { attrOf, newEl, RPR_ATTRS, withAttr, writeEl, type El } from "../../deck-write/el.ts";
import type { Item, Para } from "../../deck-write/para.ts";
import { levelOf } from "../../deck-write/para.ts";
import { numberingOf } from "../../deck-write/numbering.ts";
import { paragraphAnchor, type BodyLoc } from "../../deck-write/units.ts";
import { proofed } from "../../deck-write/words.ts";
import { setPara, setRun, type LookSet, type RunSet } from "./sets.ts";
import type { LookWork } from "./work.ts";

const scriptsOf = (items: readonly Item[]): Script[] => scriptsIn(items.map((x) => x.text).join(""));

/** The set less the face of Latin letters where the words hold none, as nothing then shows it. */
export function shownBy(set: LookSet, items: readonly Item[]): LookSet {
  const { latin: _latin, ...run } = set.run;
  return scriptsOf(items).includes("latin") ? set : { ...set, run };
}

/** A new end mark for a paragraph of these items that states none, in the language of its last run naming one. */
function endOf(items: readonly Item[], pfx: string): El {
  const end = newEl(`${pfx}endParaRPr`);
  const lang = items
    .flatMap((x) => (x.kind === "atom" ? [x.props?.rPr ?? null] : [x.rPr]))
    .map((r) => (r === null ? undefined : attrOf(r, "lang")))
    .findLast((l) => l !== undefined);
  return lang === undefined ? end : withAttr(end, "lang", lang, RPR_ATTRS);
}

/** The look a paragraph's a:pPr states for its text with the set's run values; `def` itself where it stays as it was. */
function defWith(def: El | null, set: LookSet, pfx: string, scripts: readonly Script[]): El | null {
  if (def === null) return null;
  const now = setRun(def, set.run, pfx, scripts);
  if (writeEl(now) === writeEl(def)) return def;
  return now.attrs.length === 0 && now.kids.length === 0 ? null : now;
}

/**
 * The paragraph with the set applied, or null when it already reads so. `sizes`: the size in hundredths each of its
 * runs takes, by its index in the model, where they differ; its end mark takes the last one's.
 */
export function withSet(para: Para, set: LookSet, sizes: readonly number[] | null = null): Para | null {
  const pfx = para.pfx;
  const scripts = scriptsOf(para.items);
  let changed = false;
  const last = sizes?.at(-1);
  const runAt = (k: number | null): RunSet => {
    const sz = sizes === null ? undefined : (sizes[k ?? sizes.length] ?? last);
    return sz === undefined ? set.run : { ...set.run, sz };
  };
  const items = para.items.map((x): Item => {
    const run = runAt(x.index);
    if (Object.keys(run).length === 0) return x;
    // A break's or field's own a:rPr takes the set too, as PowerPoint writes a size on all of a paragraph's text.
    if (x.kind === "atom") {
      if (x.props === undefined) return x;
      const was = x.props.rPr ?? newEl(`${pfx}rPr`);
      const now = setRun(was, run, pfx, scripts);
      if (writeEl(now) === writeEl(was)) return x;
      changed = true;
      const raw = `${x.props.before}${writeEl(now)}${x.props.after}`;
      return { ...x, raw, props: { ...x.props, rPr: now } };
    }
    const before = x.rPr ?? newEl(`${pfx}rPr`);
    const after = setRun(before, run, pfx, scriptsIn(x.text));
    if (writeEl(after) === writeEl(before)) return x;
    changed = true;
    const rPr = proofed(after);
    return {
      ...x,
      rPr: rPr !== null && rPr.attrs.length === 0 && rPr.kids.length === 0 ? null : rPr,
      raw: null,
    };
  });
  // The paragraph's end states the size of a line typed after its last word: a stated one takes the set, and a size
  // is stated on an end that states none (ECMA-376 a:endParaRPr), so an empty line is not left at its class's size.
  const atEnd = runAt(null);
  let end = para.end ?? (typeof atEnd.sz === "number" ? endOf(para.items, pfx) : null);
  if (end !== null && Object.keys(atEnd).length > 0) {
    const now = setRun(end, atEnd, pfx, scripts);
    if (para.end === null || writeEl(now) !== writeEl(end)) {
      changed = true;
      end = now;
    }
  }
  const def = defWith(para.def, set, pfx, scripts);
  if (def !== para.def) changed = true;
  let pPr = para.pPr;
  if (Object.keys(set.para).length > 0) {
    const before = pPr ?? newEl(`${pfx}pPr`);
    const after = setPara(before, set.para, pfx);
    if (writeEl(after) !== writeEl(before)) {
      changed = true;
      pPr = after.attrs.length === 0 && after.kids.length === 0 && para.pPr === null ? null : after;
    }
  }
  return changed ? { ...para, items, pPr, def, end } : null;
}

/** The unit that stands for a body's paragraph: its own anchor, or its piece's, cell's or notes'. */
export function paragraphUnit(
  w: LookWork,
  loc: BodyLoc,
  p: number,
): { anchor: AnchorId; kind: DeckNodeKind } {
  const anchor = paragraphAnchor(w.d.bound, loc, p);
  return anchor !== loc.holder ? { anchor, kind: "paragraph" } : { anchor, kind: holderKind(loc) };
}

const holderKind = (loc: BodyLoc): DeckNodeKind =>
  loc.path[0] === -1
    ? "notes"
    : loc.cell !== null
      ? "cell"
      : loc.path.length > 1
        ? "member"
        : "piece";

/**
 * Writes the set, with each run's own size where `sizes` gives them, on paragraph p of the body for op `id`; false when
 * the paragraph already reads so.
 */
export function writeParagraph(
  w: LookWork,
  loc: BodyLoc,
  p: number,
  set: LookSet,
  id: OpId,
  sizes: readonly number[] | null = null,
): boolean {
  const body = w.d.body(loc);
  const slot = body.at(p);
  // A bullet the set takes off, or the indents of one or of a number it gives, its own or its class's (null).
  const b = set.para.bullet;
  const { pPr } = slot.para;
  const level = levelOf(slot.para);
  const { deck } = w.d.state;
  const list = typeof b === "string" ? numberingOf(b) : null;
  const indented =
    b === undefined
      ? pPr
      : list !== null
        ? numberedIndents(deck, loc, level, slot.para, list)
        : bulletIndents(deck, loc, level, slot.para, b);
  const start = indented === pPr ? slot.para : { ...slot.para, pPr: indented };
  const next = withSet(start, set, sizes) ?? (start === slot.para ? null : start);
  if (next === null) return false;
  putParagraph(w, loc, p, next, id);
  return true;
}

/** Writes paragraph p of the body as `next` for op `id`, declared with the lines that print it. */
export function putParagraph(w: LookWork, loc: BodyLoc, p: number, next: Para, id: OpId): void {
  const body = w.d.body(loc);
  body.write(body.at(p), next, id);
  const u = paragraphUnit(w, loc, p);
  w.d.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  // A body of one paragraph prints its words and their marks on its holder's line too (deck-write lines.ts).
  if (u.anchor !== loc.holder && loc.body.paragraphs.length === 1)
    w.d.declare({ op: id, anchor: loc.holder, kind: holderKind(loc), text: null, box: null });
  if (loc.piece !== null) {
    const top = w.d.bound.anchorOf(
      loc.slide.key,
      loc.path.length > 1 ? "member" : "piece",
      loc.path,
    );
    w.changed(loc.slide, top);
  }
}
