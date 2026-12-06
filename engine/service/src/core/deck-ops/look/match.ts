// match: in its scope, each departure loses the slide-level override that makes it, or takes the habit's value. A look
// whose class value is declared drops the paragraph's own value, its runs', its a:pPr's and its shape list style's, so
// the chain gives the class's again, a colour as the class's source writes it. A habit's value is written on the runs.
// A paragraph or bullet group named alone scopes its own paragraphs, so only their departures are fixed. A placeholder
// off a declared place loses its a:xfrm; a graphic frame's p:xfrm is required, so it takes the declared box, a table
// its top left only; a habit place is written. A body shrunk below its class's scale, or below a reader's floor, is
// drawn at its class's scale. A title in a text box, an overflow and a piece off the slide are not looks match can fix:
// each is left, with the calls that would fix it.
import type { ClassLook, RefusalReason } from "@agentic-office/contracts";
import type { OpId, SlideKey, StyleOp } from "@agentic-office/types";
import { deckDepartures, type DepartureAt } from "../../pieces/departures.ts";
import { placeClasses } from "../../pieces/places.ts";
import { smallShrink } from "../../pieces/shrink.ts";
import { pieceAt, type PieceModel } from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { unitAt } from "../../deck-write/units.ts";
import { memberLoc } from "./class-write.ts";
import { states, type PropKey } from "./class-sites.ts";
import { paragraphUnit, writeParagraph } from "./paragraphs.ts";
import type { LookSet, Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";

type Match = Extract<StyleOp, { op: "match" }>;

const KEY: Readonly<Partial<Record<keyof ClassLook, PropKey>>> = {
  face: "latin",
  sizePt: "sz",
  bold: "b",
  italic: "i",
  color: "color",
  align: "algn",
  bullet: "bullet",
};

/** The scope as slide keys, piece paths and paragraphs of a piece; "deck" holds every slide. */
interface Scope {
  readonly slides: ReadonlySet<SlideKey>;
  readonly pieces: readonly { readonly slide: SlideKey; readonly path: readonly number[] }[];
  readonly paragraphs: readonly {
    readonly slide: SlideKey;
    readonly path: readonly number[];
    readonly paragraph: number;
  }[];
}

function scopeOf(w: LookWork, op: Match): Scope | RefusalReason {
  if (op.scope === "deck")
    return { slides: new Set(w.state.deck.slides.map((s) => s.key)), pieces: [], paragraphs: [] };
  const slides = new Set<SlideKey>();
  const pieces: { slide: SlideKey; path: readonly number[] }[] = [];
  const paragraphs: { slide: SlideKey; path: readonly number[]; paragraph: number }[] = [];
  for (const a of op.scope) {
    const r = unitAt(w.d.bound, a);
    if (!r.ok) return r.reason;
    const u = r.value;
    if (u.kind === "slide") slides.add(u.slide.key);
    else if (u.kind === "piece" || u.kind === "member")
      pieces.push({ slide: u.slide.key, path: u.path });
    else if ((u.kind === "paragraph" || u.kind === "bullet_group") && u.body.cell === null) {
      const [from, to] = u.kind === "paragraph" ? [u.paragraph, u.paragraph] : [u.first, u.last];
      for (let paragraph = from; paragraph <= to; paragraph++)
        paragraphs.push({ slide: u.slide.key, path: u.body.path, paragraph });
    } else return wrongUnit(u, "a slide, a piece or a paragraph", null);
  }
  return { slides, pieces, paragraphs };
}

export function inScope(
  s: Scope,
  slide: SlideKey,
  path: readonly number[],
  paragraph: number | null = null,
): boolean {
  return (
    s.slides.has(slide) ||
    s.pieces.some((p) => p.slide === slide && p.path.every((x, k) => path[k] === x)) ||
    s.paragraphs.some(
      (p) => p.slide === slide && p.paragraph === paragraph && p.path.join() === path.join(),
    )
  );
}

/** The class's value of a property in the set's terms. */
function classValue(look: ClassLook, prop: keyof ClassLook): unknown {
  if (prop === "face") {
    const f = look.face;
    return f === undefined
      ? undefined
      : "theme" in f.ref
        ? `+${f.ref.theme === "major" ? "mj" : "mn"}-${f.ref.script}`
        : f.ref.name;
  }
  if (prop === "sizePt")
    return look.sizePt === undefined ? undefined : Math.round(look.sizePt * 100);
  if (prop === "color") {
    const c = look.color;
    return c === undefined
      ? undefined
      : ((c.ref === null ? { rgb: c.rgb } : { ref: c.ref }) satisfies Paint);
  }
  if (prop === "bullet")
    return look.bullet === "none"
      ? "none"
      : look.bullet?.startsWith("char:")
        ? look.bullet.slice(5)
        : undefined;
  return look[prop];
}

const set = (key: PropKey, value: unknown): LookSet =>
  key === "algn" || key === "bullet"
    ? { run: {}, para: { [key]: value } }
    : { run: { [key]: value }, para: {} };

/** A text departure fixed: each differing property dropped where the class declares it, else stated. */
function fixLook(
  w: LookWork,
  d: DepartureAt,
  props: readonly (keyof ClassLook)[],
  index: number,
  id: OpId,
): RefusalReason | null | "left" {
  const m = w.d.classes.members.find(
    (x) =>
      x.slideIndex === d.slideIndex &&
      x.path.join() === d.path.join() &&
      x.cell?.join() === d.cell?.join() &&
      x.paragraph === d.paragraph,
  );
  const klass = d.klass;
  if (m === undefined || klass === null) return "left";
  const loc = memberLoc(w, m);
  if (loc === null) return "left";
  const clash = w.d.claim(
    `look:${loc.key}:${m.paragraph}`,
    index,
    paragraphUnit(w, loc, m.paragraph).anchor,
  );
  if (clash !== null) return clash;
  for (const prop of props) {
    const key = KEY[prop];
    if (key === undefined) continue;
    const declared = klass.source[prop] === "declared";
    const value = declared ? null : classValue(klass.look, prop);
    if (value === undefined) continue;
    writeParagraph(w, loc, m.paragraph, set(key, value), id);
    const list = loc.body.lstStyle;
    const lst = kid(w.d.plan.tokens(loc.part), loc.body.src.token, "lstStyle", A);
    if (declared && lst !== undefined && states(list, m.level, key))
      w.level(loc.part, { list: lst }, m.level, set(key, null));
  }
  return null;
}

/** A placeholder departure fixed: its declared place taken again, or its habit's written. */
function fixPlace(
  w: LookWork,
  d: DepartureAt,
  index: number,
  id: OpId,
): RefusalReason | null | "left" {
  const places = placeClasses(w.state.deck);
  const p = places.placed.find(
    (x) => x.slideIndex === d.slideIndex && x.path.join() === d.path.join(),
  );
  const place = p === undefined ? undefined : places.of.get(p);
  const anchor = p === undefined ? null : w.d.bound.anchorOf(p.slide.key, "piece", p.path);
  if (p === undefined || place === undefined || anchor === null) return "left";
  const clash = w.d.claim(`place:${p.slide.key}:${p.path.join(".")}`, index, anchor);
  if (clash !== null) return clash;
  const e = w.piece(p.slide, p.piece);
  const frame = p.piece.kind !== "text";
  const x = p.piece.xfrm;
  const keep = place.topLeft || p.piece.kind === "table";
  const box = keep ? { ...place.box, w: p.piece.box.w, h: p.piece.box.h } : place.box;
  if (place.source === "declared" && !frame) e.xfrm = "remove";
  else
    e.xfrm = {
      x: box.x,
      y: box.y,
      cx: keep && x !== null ? x.cx : box.w,
      cy: keep && x !== null ? x.cy : box.h,
    };
  w.d.declare({ op: id, anchor, kind: "piece", text: null, box });
  w.facts.pieces.push({
    op: id,
    anchor,
    before: p.piece.box,
    after: box,
    what: "placed as its layout says",
  });
  w.changed(p.slide, anchor);
  return null;
}

/** A shrunk body drawn at `scale` percent: its class's, 100 when the class shrinks none. */
function fixShrunk(
  w: LookWork,
  slideIndex: number,
  path: readonly number[],
  scale: number,
  index: number,
): RefusalReason | null | "left" {
  const slide = w.state.deck.slides[slideIndex];
  const piece = slide === undefined ? null : pieceAt(slide.pieces, path);
  const anchor = slide === undefined ? null : w.d.bound.anchorOf(slide.key, "piece", path);
  if (slide === undefined || piece == null || anchor === null) return "left";
  const clash = w.d.claim(`shrink:${slide.key}:${path.join(".")}`, index, anchor);
  if (clash !== null) return clash;
  w.piece(slide, piece).scale = scale;
  w.changed(slide, anchor);
  return null;
}

/** The bodies in scope whose stored shrink draws their words under a reader's floor and departs from nothing. */
function smallShrinks(w: LookWork, scope: Scope, found: readonly DepartureAt[]) {
  const out: { slideIndex: number; path: readonly number[] }[] = [];
  const deck = w.state.deck;
  deck.slides.forEach((slide, slideIndex) => {
    const walk = (pieces: readonly PieceModel[], base: readonly number[]): void =>
      pieces.forEach((p, i) => {
        const path = [...base, i];
        const departs = found.some(
          (d) =>
            d.departure.kind === "shrunk" &&
            d.slideIndex === slideIndex &&
            d.path.join() === path.join(),
        );
        if (
          inScope(scope, slide.key, path) &&
          !departs &&
          smallShrink(deck, slide, p, path) !== null
        )
          out.push({ slideIndex, path });
        walk(p.children, path);
      });
    walk(slide.pieces, []);
  });
  return out;
}

const LEFT_CALLS: Readonly<Record<string, string>> = {
  title_in_text_box:
    "doc.edit to put the words in the empty title, then doc.delete on the text box",
};

export function planMatch(w: LookWork, op: Match, index: number, id: OpId): RefusalReason | null {
  if (!w.ctx.classes)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}]`,
          problem: "match",
          expected: "set_look on pieces or paragraphs: classes are off in this session, so none can be matched",
          didYouMean: null,
        },
      ],
    };
  const scope = scopeOf(w, op);
  if (!("slides" in scope)) return scope;
  const found = deckDepartures(w.state.deck).filter((d) =>
    inScope(scope, d.slide, d.path, d.cell === null ? d.paragraph : null),
  );
  let fixed = 0;
  for (const d of found) {
    const x = d.departure;
    const r =
      x.kind === "look_differs"
        ? fixLook(
            w,
            d,
            x.diffs.map((y) => y.prop),
            index,
            id,
          )
        : x.kind === "off_theme_color"
          ? fixLook(w, d, ["color"], index, id)
          : x.kind === "font_not_in_theme"
            ? fixLook(w, d, ["face"], index, id)
            : x.kind === "place_differs"
              ? fixPlace(w, d, index, id)
              : x.kind === "shrunk"
                ? fixShrunk(w, d.slideIndex, d.path, x.classPct, index)
                : "left";
    if (r === "left") {
      const calls = LEFT_CALLS[x.kind];
      if (calls !== undefined)
        w.facts.said.push(
          `slide ${d.slideIndex + 1}: ${x.kind.replace(/_/gu, " ")} left; ${calls}`,
        );
      continue;
    }
    if (r !== null) return r;
    fixed++;
  }
  const small = smallShrinks(w, scope, found);
  for (const s of small) {
    const r = fixShrunk(w, s.slideIndex, s.path, 100, index);
    if (r !== null && r !== "left") return r;
    if (r === null) fixed++;
  }
  w.matches.push({ op: id, scope });
  return fixed === 0 && found.length === 0
    ? { code: "no_change", index, why: "already_formatted" }
    : null;
}

export type { Scope };
