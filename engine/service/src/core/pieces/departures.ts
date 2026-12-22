// Departures: where a piece or paragraph differs from its class or its place. A member differs from its class in each
// property the class has a value for, every differing one listed in one look_differs, but for bold or italic its words
// add where the class draws none: that is the words' own emphasis, which the folder shows as marks, so a match that
// puts a look back keeps it (as Word's clear of a line's hand-set look puts its marks back). A member set plain where
// its class draws bold or italic departs, and so does a title's emphasis either way: titles follow the deck's look.
// A hex where the class uses a slot, and draws another colour, is off_theme_color instead; a face that is neither a
// theme font nor the class's is font_not_in_theme; one of the deck's own typefaces (house-faces.ts) is no departure.
// A placeholder off its place class by more than K4 is place_differs; a shrink-fit body drawn smaller than its class's
// usual scale is shrunk; a text box at the top in the title's size or larger over the layout's empty title is
// title_in_text_box. A free text box or shape departs in no size, colour, alignment or emphasis: captions, labels and
// big figures share its class, so the look most of them take is no guide to any one (a colour outside the theme is
// still named). Its words with no bullet, and those of any piece of one paragraph, are a caption, a source or a label,
// not a list that lacks its bullets. A table whose runs state one size departs from its body's class once, as a piece,
// and a column of figures from no class's alignment (table-looks.ts). A departure names its unit by slide and path
// here; the projection gives it its anchor.
import type { ColorRef, DeckDeparture, ThemeSlot } from "@agentic-office/contracts";
import { scriptsShown } from "@agentic-office/contracts/marks";
import type { AnchorId, SlideKey } from "@agentic-office/types";
import type { DeckModel, PieceModel, SlideModel } from "../pml/index.ts";
import { onOwnFill, textClasses, type ClassInfo, type ClassSet } from "./classes.ts";
import { declaredFaces } from "./faces.ts";
import { houseFaces, type HouseFaces } from "./house-faces.ts";
import { alignWord, bulletWord } from "./labels.ts";
import { LOOK_PROPS, valueKey, type Look, type LookProp } from "./looks.ts";
import { hasText, paragraphText, type Member } from "./members.ts";
import { departsFrom, placeClasses } from "./places.ts";
import { departingLook, tableDeparts } from "./table-looks.ts";
import { HABIT_MIN_SLIDES, HABIT_SHARE } from "./thresholds.ts";
import { underBlock } from "./under-table.ts";
import { clearsTitle } from "./under-title.ts";

type WithoutAt<T> = T extends unknown ? Omit<T, "at" | "emptyTitle"> : never;
/** A departure before it has anchors: its unit by slide and path, and the empty title's path for title_in_text_box. */
export interface DepartureAt {
  readonly slideIndex: number;
  readonly slide: SlideKey;
  /** The piece's spTree path; [-1] for notes. */
  readonly path: readonly number[];
  readonly cell: readonly [number, number] | null;
  /** null: the whole piece. */
  readonly paragraph: number | null;
  /** The class it departs from, where it has one. */
  readonly klass: ClassInfo | null;
  readonly departure: WithoutAt<DeckDeparture>;
  readonly emptyTitle: readonly number[] | null;
}

const SLOTS: readonly ThemeSlot[] = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
];

function distance(a: string, b: string): number {
  const c = (h: string, i: number): number => Number.parseInt(h.slice(i, i + 2), 16);
  return [0, 2, 4].reduce((s, i) => s + (c(a, i) - c(b, i)) ** 2, 0);
}

/** The slot nearest a hex, the class's own reference first among equals. */
function nearest(rgb: string, klass: ClassInfo): ColorRef {
  const own = klass.value.color;
  const colors = klass.masterModel.theme.colors;
  let best: { ref: ColorRef; d: number } =
    own?.ref == null ? { ref: "dk1", d: Infinity } : { ref: own.ref, d: distance(rgb, own.rgb) };
  for (const s of SLOTS) {
    const d = distance(rgb, colors[s]);
    if (d < best.d) best = { ref: s, d };
  }
  return best.ref;
}

/** Whether a hex is one of the theme's own colours, which words written in it draw. */
const themed = (rgb: string, klass: ClassInfo): boolean =>
  SLOTS.some((s) => klass.masterModel.theme.colors[s].toUpperCase() === rgb.toUpperCase());

const SHOWN: Readonly<Record<Exclude<LookProp, "face">, (look: Look) => string>> = {
  sizePt: (l) => String(l.sizePt ?? ""),
  bold: (l) => (l.bold === true ? "bold" : "not bold"),
  italic: (l) => (l.italic === true ? "italic" : "not italic"),
  color: (l) => l.color?.ref ?? l.color?.rgb ?? "",
  align: (l) => alignWord(l.align ?? ""),
  bullet: (l) => bulletWord(l.bullet ?? ""),
};

/** A look's value as a departure prints it; a class's theme face reads as the heading or body font. */
export function shownValue(prop: LookProp, look: Look, classSide: ClassInfo | null): string {
  if (prop !== "face") return SHOWN[prop](look);
  const f = classSide?.look.face;
  if (f !== undefined && "theme" in f.ref)
    return f.ref.theme === "major" ? "heading font" : "body font";
  return look.face ?? "";
}

/** What a free text box's words set for themselves, which its class, all the deck's free text boxes, does not judge. */
const OWN_OF_FREE_TEXT: ReadonlySet<LookProp> = new Set(["sizePt", "bold", "italic", "color", "align"]);

/** Whether words with no bullet are no list with its bullets missing: a free text box's, and a piece's one paragraph. */
const noList = (m: Member, look: Look): boolean =>
  look.bullet === "none" && (m.role === "text" || m.piece?.text?.paragraphs.length === 1);

function memberDepartures(
  m: Member,
  klass: ClassInfo,
  look: Look,
  faces: ReadonlySet<string>,
  house: HouseFaces,
): DepartureAt[] {
  const base = {
    slideIndex: m.slideIndex,
    slide: m.slide.key,
    path: m.path,
    cell: m.cell,
    paragraph: m.paragraph,
    klass,
    emptyTitle: null,
  };
  const out: DepartureAt[] = [];
  const diffs: { prop: LookProp; value: string; classValue: string }[] = [];
  const title = m.role === "title" || m.role === "cover.title";
  // Words on their own piece's fill are coloured and set for that fill, as a card's are: they are judged against it
  // (a contrast too low to read is the folder's ⚑), not against the class's colour and alignment.
  const card = onOwnFill(m);
  // The face compared is that of Latin letters, which draws no word of another script.
  const scripts = scriptsShown(paragraphText(m.para));
  const faced = scripts.length === 0 || scripts.includes("latin");
  for (const prop of LOOK_PROPS) {
    const want = klass.value[prop];
    if (want === undefined || look[prop] === undefined || (prop === "face" && !faced)) continue;
    if (card && (prop === "align" || (prop === "color" && themed(look[prop].rgb, klass)))) continue;
    if ((prop === "bold" || prop === "italic") && look[prop] === true && !title) continue;
    if (prop === "bullet" && noList(m, look)) continue;
    // Words that run from right to left start at the right edge, as the class's others do at the left.
    if (prop === "align" && m.para.props.rtl === true && look.align === "r" && klass.value.align === "l") continue;
    const own = m.role === "text" && OWN_OF_FREE_TEXT.has(prop);
    if (prop === "color") {
      const c = look.color;
      const k = klass.value.color;
      if (c === undefined || k === undefined) continue;
      // A hex of one of the theme's colours departs from the class's as any look does, and is no off-theme colour.
      if (c.ref === null && k.ref !== null && !themed(c.rgb, klass)) {
        if (c.rgb !== k.rgb)
          out.push({
            ...base,
            departure: { kind: "off_theme_color", rgb: c.rgb, nearest: nearest(c.rgb, klass) },
          });
        continue;
      }
      // Two theme colours that draw the same, as dk1 and tx1 do, are one to a viewer.
      const same = c.rgb === k.rgb || (c.ref !== null && c.ref === k.ref);
      if (!same && !own)
        diffs.push({
          prop,
          value: shownValue(prop, look, null),
          classValue: shownValue(prop, klass.value, klass),
        });
      continue;
    }
    if (own || valueKey(prop, look) === valueKey(prop, klass.value)) continue;
    if (prop === "face" && look.face !== undefined && house.has(m, look.face)) continue;
    if (prop === "face" && look.face !== undefined && !faces.has(look.face.toLowerCase())) {
      out.push({ ...base, departure: { kind: "font_not_in_theme", face: look.face } });
      continue;
    }
    diffs.push({
      prop,
      value: shownValue(prop, look, null),
      classValue: shownValue(prop, klass.value, klass),
    });
  }
  if (diffs.length > 0)
    out.unshift({ ...base, departure: { kind: "look_differs", klass: klass.id, diffs } });
  return out;
}

function placeDepartures(deck: DeckModel, set: ClassSet): DepartureAt[] {
  const places = placeClasses(deck);
  return places.placed.flatMap((p): DepartureAt[] => {
    const place = places.of.get(p);
    if (place === undefined || !departsFrom(p.piece.box, place, p.piece.kind === "table"))
      return [];
    if (underBlock(deck, p.slide, p.piece) || clearsTitle(deck, p.slide, p.piece, place.box)) return [];
    const first = set.members.find((m) => m.slide === p.slide && m.path.join() === p.path.join());
    return [
      {
        slideIndex: p.slideIndex,
        slide: p.slide.key,
        path: p.path,
        cell: null,
        paragraph: null,
        klass: first === undefined ? null : (set.of.get(first) ?? null),
        departure: { kind: "place_differs", place: place.box, box: p.piece.box },
        emptyTitle: null,
      },
    ];
  });
}

const storedScale = (p: PieceModel): number | null => {
  const a = p.text?.bodyPr.autofit;
  return a?.kind === "shrink" ? (a.fontScale ?? 100) : null;
};

/** A shrink-fit body's scale against the one most of its class's slides draw at, when K1 vote and K2 agree. */
function shrunkDepartures(set: ClassSet): DepartureAt[] {
  const byClass = new Map<ClassInfo, Map<string, { m: Member; scale: number }>>();
  for (const m of set.members) {
    const k = set.of.get(m);
    const scale = m.piece === null || m.cell !== null ? null : storedScale(m.piece);
    if (k === undefined || scale === null) continue;
    const pieces = byClass.get(k) ?? new Map<string, { m: Member; scale: number }>();
    pieces.set(
      `${m.slideIndex}|${m.path.join()}`,
      pieces.get(`${m.slideIndex}|${m.path.join()}`) ?? { m, scale },
    );
    byClass.set(k, pieces);
  }
  const out: DepartureAt[] = [];
  for (const [klass, pieces] of byClass) {
    const list = [...pieces.values()];
    const counts = new Map<number, number>();
    for (const x of list) counts.set(x.scale, (counts.get(x.scale) ?? 0) + 1);
    const top = [...counts].sort((a, b) => b[1] - a[1])[0];
    const usual =
      top !== undefined && list.length >= HABIT_MIN_SLIDES && top[1] >= HABIT_SHARE * list.length
        ? top[0]
        : 100;
    for (const { m, scale } of list)
      if (scale < usual)
        out.push({
          slideIndex: m.slideIndex,
          slide: m.slide.key,
          path: m.path,
          cell: null,
          paragraph: null,
          klass,
          departure: { kind: "shrunk", scalePct: scale, classPct: usual },
          emptyTitle: null,
        });
  }
  return out;
}

const isTitle = (p: PieceModel): boolean =>
  p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle";

/** Free text boxes at the top of a slide whose layout's title is left empty, in the title's size or larger. */
function titleInTextBox(set: ClassSet, slide: SlideModel, slideIndex: number): DepartureAt[] {
  const empty = slide.pieces.findIndex(
    (p) => isTitle(p) && !(p.text?.paragraphs.some(hasText) ?? false),
  );
  const title = slide.pieces[empty];
  if (title === undefined) return [];
  const role = title.placeholder?.type === "ctrTitle" ? "cover.title" : "title";
  const klass = set.classes.find((c) => c.role === role && c.master === slide.master) ?? null;
  const size = klass?.value.sizePt;
  if (size === undefined) return [];
  const seen = new Set<string>();
  return set.members.flatMap((m): DepartureAt[] => {
    const key = m.path.join();
    if (m.slide !== slide || m.role !== "text" || m.path.length !== 1 || seen.has(key)) return [];
    seen.add(key);
    const top = m.piece !== null && m.piece.box.y < title.box.y + title.box.h;
    if (!top || (set.looks.get(m)?.sizePt ?? 0) < size) return [];
    return [
      {
        slideIndex,
        slide: slide.key,
        path: m.path,
        cell: null,
        paragraph: null,
        klass,
        departure: { kind: "title_in_text_box" },
        emptyTitle: [empty],
      },
    ];
  });
}

/** Each table of one size that departs from its body's class: one departure on the table, none in its cells. */
function tableSizeDepartures(set: ClassSet): DepartureAt[] {
  const tables = new Map<string, Member[]>();
  for (const m of set.members) {
    if (m.cell === null || m.piece?.table == null) continue;
    const key = `${m.slideIndex}|${m.path.join()}`;
    tables.set(key, [...(tables.get(key) ?? []), m]);
  }
  return [...tables.values()].flatMap((cells): DepartureAt[] => {
    const first = cells[0];
    const d = first?.piece == null ? null : tableDeparts(first.piece, cells, (m) => set.of.get(m));
    if (first === undefined || d === null) return [];
    const classValue = shownValue("sizePt", d.klass.value, d.klass);
    const diffs = [{ prop: "sizePt" as const, value: String(d.size), classValue }];
    return [
      {
        slideIndex: first.slideIndex,
        slide: first.slide.key,
        path: first.path,
        cell: null,
        paragraph: null,
        klass: d.klass,
        departure: { kind: "look_differs", klass: d.klass.id, diffs },
        emptyTitle: null,
      },
    ];
  });
}

const cache = new WeakMap<DeckModel, readonly DepartureAt[]>();

/** Every departure of the deck, slide by slide. */
export function deckDepartures(deck: DeckModel): readonly DepartureAt[] {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const set = textClasses(deck);
  const faces = declaredFaces(deck);
  const house = houseFaces(deck);
  const out: DepartureAt[] = [];
  for (const m of set.members) {
    const k = set.of.get(m);
    const look = set.looks.get(m);
    // Notes are the speaker's, not the slides' look: they depart from nothing. Nor does a label inside a group, such as
    // a card's figure or a timeline's date: a group is one drawn whole that sets its own sizes.
    const grouped = m.cell === null && m.path.length > 1;
    if (k === undefined || look === undefined || m.role === "notes" || set.quiet.has(m) || grouped)
      continue;
    out.push(...memberDepartures(m, k, departingLook(m, look), faces, house));
  }
  out.push(...tableSizeDepartures(set), ...placeDepartures(deck, set), ...shrunkDepartures(set));
  deck.slides.forEach((s, i) => out.push(...titleInTextBox(set, s, i)));
  out.sort((a, b) => a.slideIndex - b.slideIndex);
  cache.set(deck, out);
  return out;
}

/** A departure with its anchors, as the contracts carry it. */
export function withAnchors(
  d: DepartureAt,
  at: AnchorId,
  emptyTitle: AnchorId | null,
): DeckDeparture {
  const x = d.departure;
  if (x.kind === "title_in_text_box") return { kind: x.kind, at, emptyTitle: emptyTitle ?? at };
  return { ...x, at };
}
