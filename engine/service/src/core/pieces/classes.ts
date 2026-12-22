// Classes: the look a deck's members of one role and level share, per master, with a layout that declares its own
// look for the role and level holding a class of its own. Each slide with members votes once per property with the
// value most of its members show; when K1 slides vote and K2 of them agree, that value is the class's, a habit where
// it differs from the declared one. Otherwise the class takes the declared value, core/pml's declaredRun and
// declaredPara of a member, and a text or table class, which declares nothing a person sees, has none. A deck of K6
// slides or fewer has declared classes only. The words of ao's own composed pieces do not vote, nor does the colour of
// words on their own piece's fill. A layout's own class holds those of its placeholders that declare one look, so a
// Comparison layout's bold headings and its plain contents are two classes. The id is the role's, "@", then the
// layout's name: "body.1@Comparison". A second look of one layout, role and level adds its first placeholder's name:
// "body.1@Comparison/left content". Several masters put the master's label first: "body.1@Tolvey 2024/Comparison".
import type {
  ClassLook,
  DeckClass,
  FontRef,
  PlaceholderName,
  TextRole,
} from "@agentic-office/contracts";
import type { ClassId } from "@agentic-office/types";
import type { DeckModel, LayoutModel, MasterModel } from "../pml/index.ts";
import { classLabel } from "./labels.ts";
import {
  declaredLook,
  LOOK_PROPS,
  looksDiffer,
  memberLook,
  valueKey,
  type Look,
  type LookProp,
} from "./looks.ts";
import { COMPOSED } from "./dense.ts";
import { membersOf, type Member } from "./members.ts";
import { inShapeClass } from "./shapes.ts";
import { votingLook } from "./table-looks.ts";
import { HABIT_MIN_SLIDES, HABIT_SHARE, SMALL_DECK } from "./thresholds.ts";

type Declared = Look & { readonly faceRef: FontRef };

export interface ClassInfo extends DeckClass {
  /** A layout whose own look the class is, or null. */
  readonly layout: LayoutModel | null;
  readonly masterModel: MasterModel;
  /** null for a text or table role, which declares nothing a person sees. */
  readonly declared: Declared | null;
  /** The class's look in the members' terms, as departures compare it. */
  readonly value: Look;
  readonly members: readonly Member[];
  /** Slide indexes with a member, from 0. */
  readonly memberSlides: readonly number[];
}

/**
 * What a deck drawn by hand sets on some of its text boxes and not on others, its titles, figures and labels bold and
 * its sentences plain: a habit only where every box has it, or it would be said of words that have none and given to
 * new ones.
 */
const EMPHASIS: ReadonlySet<LookProp> = new Set(["bold", "italic"]);

const DECLARING: ReadonlySet<TextRole> = new Set([
  "title",
  "cover.title",
  "subtitle",
  "body",
  "notes",
]);

/** A member's declared look from its layout placeholder on, and whether it differs from its master's. */
function declaredOf(
  deck: DeckModel,
  m: Member,
): { readonly look: Declared; readonly own: boolean } | null {
  if (!DECLARING.has(m.role)) return null;
  const look = declaredLook(deck, m.slide, m.at, m.paragraph, "layout");
  const own =
    m.layout !== null &&
    m.layoutPh !== null &&
    looksDiffer(look, declaredLook(deck, m.slide, m.at, m.paragraph, "master"));
  return { look, own };
}

const lookKey = (look: Look): string => LOOK_PROPS.map((p) => valueKey(p, look) ?? "").join("|");

interface Draft {
  readonly master: MasterModel;
  readonly role: TextRole;
  readonly level: number;
  /** The layout whose own look the class is, or null. */
  readonly layout: LayoutModel | null;
  /** Its first member's layout placeholder, which names a layout's second look. */
  readonly placeholder: PlaceholderName | null;
  readonly declared: Declared | null;
  readonly members: Member[];
}

interface Tally {
  readonly member: Member;
  readonly n: number;
}

/** The entry with the most votes; the first of equals. */
function top(t: ReadonlyMap<string, Tally>): readonly [string, Tally] | undefined {
  let best: [string, Tally] | undefined;
  for (const e of t) if (best === undefined || e[1].n > best[1].n) best = e;
  return best;
}

function bump(t: Map<string, Tally>, key: string, member: Member): void {
  const hit = t.get(key);
  t.set(key, { member: hit?.member ?? member, n: (hit?.n ?? 0) + 1 });
}

/**
 * A member's vote: its value's key, a hex that draws the declared slot's colour counting as the slot. A list its slide
 * numbers, where the layout does not, has none: its words are counted, which says nothing of the deck's other lists.
 */
function voteKey(prop: LookProp, look: Look, declared: Look | null): string | null {
  const k = valueKey(prop, look);
  if (prop === "bullet" && k?.startsWith("auto:") === true && k !== valueKey(prop, declared ?? {})) return null;
  const slot = declared?.color?.ref ?? null;
  if (prop === "color" && look.color?.ref === null && slot !== null)
    return look.color.rgb === declared?.color?.rgb ? slot : k;
  return k;
}

/**
 * The key most slides vote for, with the first member that shows it, when `least` slides vote and K2 of them agree;
 * each slide votes its members' most common key, and a member with none has no vote.
 */
export function mostVoted(
  members: readonly Member[],
  keyOf: (m: Member) => string | null,
  least: number,
): { readonly key: string; readonly member: Member } | null {
  const bySlide = new Map<number, Map<string, Tally>>();
  for (const m of members) {
    const k = keyOf(m);
    if (k === null) continue;
    const t = bySlide.get(m.slideIndex) ?? new Map<string, Tally>();
    bump(t, k, m);
    bySlide.set(m.slideIndex, t);
  }
  const votes = new Map<string, Tally>();
  for (const t of bySlide.values()) {
    const best = top(t);
    if (best !== undefined) bump(votes, best[0], best[1].member);
  }
  const winner = top(votes);
  const voting = bySlide.size;
  if (winner === undefined || voting < least || winner[1].n < HABIT_SHARE * voting) return null;
  return { key: winner[0], member: winner[1].member };
}

/** The value most slides vote for, when K1 vote and K2 agree. */
function habitOf(
  d: Draft,
  prop: LookProp,
  looks: ReadonlyMap<Member, Look>,
): { readonly key: string; readonly look: Look } | null {
  const lookOf = (m: Member): Look => looks.get(m) ?? {};
  const won = mostVoted(d.members, (m) => voteKey(prop, lookOf(m), d.declared), HABIT_MIN_SLIDES);
  return won === null ? null : { key: won.key, look: lookOf(won.member) };
}

/** Whether the members' votes for the property differ. */
const mixed = (d: Draft, prop: LookProp, looks: ReadonlyMap<Member, Look>): boolean =>
  new Set(d.members.flatMap((m) => valueKey(prop, looks.get(m) ?? {}) ?? [])).size > 1;

/**
 * The theme font a face is. Where heading and body are one face, a title's is the heading font and any other text's
 * the body font, as the master's text styles set them.
 */
export function faceRefOf(name: string, master: MasterModel, role: TextRole): FontRef {
  const f = master.theme.fonts;
  const is = (x: typeof f.major): boolean => x.latin?.toLowerCase() === name.toLowerCase();
  const heading = role === "title" || role === "cover.title";
  if (is(f.major) && (heading || !is(f.minor))) return { theme: "major", script: "lt" };
  if (is(f.minor)) return { theme: "minor", script: "lt" };
  return { name };
}

function classLook(
  value: Look,
  declared: Declared | null,
  master: MasterModel,
  role: TextRole,
): ClassLook {
  const face =
    value.face === undefined
      ? undefined
      : declared?.face?.toLowerCase() === value.face.toLowerCase()
        ? { ref: declared.faceRef, name: declared.face }
        : { ref: faceRefOf(value.face, master, role), name: value.face };
  return {
    ...(face === undefined ? {} : { face }),
    ...(value.sizePt === undefined ? {} : { sizePt: value.sizePt }),
    ...(value.bold === undefined ? {} : { bold: value.bold }),
    ...(value.italic === undefined ? {} : { italic: value.italic }),
    ...(value.color === undefined ? {} : { color: value.color }),
    ...(value.align === undefined ? {} : { align: value.align }),
    ...(value.bullet === undefined ? {} : { bullet: value.bullet }),
  };
}

function baseId(role: TextRole, level: number): string {
  return role === "body" ? `body.${level}` : role;
}

function idOf(d: Draft, severalMasters: boolean, second: boolean, taken: Set<string>): ClassId {
  const bare = d.role === "cover.title" || d.role === "subtitle";
  const parts = [
    severalMasters ? d.master.label : null,
    d.layout === null || bare ? null : d.layout.name,
    second ? d.placeholder : null,
  ].filter((x): x is string => x !== null);
  const base = baseId(d.role, d.level);
  let id = parts.length === 0 ? base : `${base}@${parts.join("/")}`;
  if (taken.has(id) && d.layout !== null) id = `${id}@${d.layout.name}`;
  taken.add(id);
  return id as ClassId;
}

function finish(
  deck: DeckModel,
  d: Draft,
  id: ClassId,
  looks: ReadonlyMap<Member, Look>,
): ClassInfo {
  const declared = d.declared;
  const small = deck.slides.length <= SMALL_DECK;
  const value: Record<string, unknown> = {};
  const source: Partial<Record<keyof ClassLook, "declared" | "habit">> = {};
  for (const prop of LOOK_PROPS) {
    const most = small ? null : habitOf(d, prop, looks);
    const habit = d.role === "text" && EMPHASIS.has(prop) && mixed(d, prop, looks) ? null : most;
    const dv = declared === null ? null : valueKey(prop, declared);
    if (habit !== null && habit.key !== dv) {
      value[prop] = habit.look[prop];
      source[prop] = "habit";
    } else if (declared !== null && declared[prop] !== undefined) {
      value[prop] = declared[prop];
      source[prop] = "declared";
    }
  }
  const look = classLook(value, declared, d.master, d.role);
  const memberSlides = [...new Set(d.members.map((m) => m.slideIndex))].sort((a, b) => a - b);
  const base = {
    id,
    master: d.master.part,
    role: d.role,
    level: d.level,
    look,
    source,
    slides: memberSlides.length,
  };
  return {
    ...base,
    label: classLabel(base),
    layout: d.layout,
    masterModel: d.master,
    declared,
    value,
    members: d.members,
    memberSlides,
  };
}

/** Members by class: master, role and level, and for a layout's own class the layout and its declared look. */
function draftsOf(deck: DeckModel, members: readonly Member[]): Map<Member, Draft> {
  const drafts = new Map<string, Draft>();
  const draftOf = new Map<Member, Draft>();
  for (const m of members) {
    const declared = declaredOf(deck, m);
    const layout = declared?.own === true ? m.layout : null;
    const head = `${m.master.part}|${m.role}|${m.level}`;
    const key = layout === null ? head : `${head}|${layout.part}|${lookKey(declared?.look ?? {})}`;
    let d = drafts.get(key);
    if (d === undefined) {
      d = {
        master: m.master,
        role: m.role,
        level: m.level,
        layout,
        placeholder: m.layoutPh?.name ?? null,
        declared: declared?.look ?? null,
        members: [],
      };
      drafts.set(key, d);
    }
    d.members.push(m);
    draftOf.set(m, d);
  }
  return draftOf;
}

export interface ClassSet {
  readonly classes: readonly ClassInfo[];
  readonly members: readonly Member[];
  /** The class of each member. */
  readonly of: ReadonlyMap<Member, ClassInfo>;
  /** Each member's look as the class compares it. */
  readonly looks: ReadonlyMap<Member, Look>;
  /** The look each member votes with; none of one that has no vote. */
  readonly votes: ReadonlyMap<Member, Look>;
  /** Members whose look a shape class names: they neither vote nor depart. */
  readonly quiet: ReadonlySet<Member>;
  /** Masters with a slide, in p:sldMasterIdLst order. */
  readonly masters: readonly MasterModel[];
}

/** Some of the deck's pieces, each by its slide's index and its path. */
export type Lot = (slideIndex: number, path: readonly number[]) => boolean;

/** Whether the class's value of a property is its layout's, or a habit the pieces of `lot` make with no other's vote. */
export function habitOfLot(set: ClassSet, c: ClassInfo, name: keyof ClassLook, lot: Lot): boolean {
  const prop = LOOK_PROPS.find((x) => x === name);
  if (prop === undefined || c.source[prop] !== "habit") return true;
  const keyOf = (m: Member): string | null => voteKey(prop, set.votes.get(m) ?? {}, c.declared);
  const won = mostVoted(c.members.filter((m) => lot(m.slideIndex, m.path)), keyOf, HABIT_MIN_SLIDES);
  return won !== null && won.key === voteKey(prop, c.value, c.declared);
}

const cache = new WeakMap<DeckModel, ClassSet>();

/** Whether a member's words sit on its own piece's fill, a card's or a box's, not a table cell's. */
export function onOwnFill(m: Member): boolean {
  const p = m.piece;
  const filled =
    p !== null && (p.fill === "inherited" ? (p.style?.fill ?? null) !== null : p.fill !== "none");
  return m.cell === null && filled;
}

/**
 * A member's vote where its words sit on its own piece's fill: coloured for that fill, their colour makes no habit of
 * the class, whose new pieces (a text box) have none.
 */
function onFill(m: Member, look: Look): Look {
  if (!onOwnFill(m)) return look;
  const out: Record<string, unknown> = { ...look };
  delete out.color;
  return out as Look;
}

export function textClasses(deck: DeckModel): ClassSet {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const members = membersOf(deck);
  const looks = new Map(
    members.map((m) => [m, memberLook(deck, m.slide, m.at, m.paragraph, m.para)] as const),
  );
  // A label inside a group of a shape class, such as a callout's, takes the group's look: it neither votes in its
  // text class nor departs from it. A free shape's own text still votes.
  const shaped = inShapeClass(deck);
  const quiet = new Set(
    members.filter(
      (m) =>
        m.cell === null && m.path.length > 1 && shaped.has(`${m.slideIndex}|${m.path[0] ?? -1}`),
    ),
  );
  // ao's own composed pieces (a timeline, a row of cards) set their own looks: their words make no habit of the deck's.
  const composed = (m: Member): boolean =>
    m.path.length > 1 && COMPOSED.has(m.slide.pieces[m.path[0] ?? -1]?.name ?? "");
  const voting = new Map(
    [...looks].flatMap(([m, look]) =>
      quiet.has(m) || composed(m) ? [] : [[m, onFill(m, votingLook(deck, m, look))] as const],
    ),
  );
  const draftOf = draftsOf(deck, members);
  const masters = deck.masters.filter((x) => deck.slides.some((s) => s.master === x.part));
  const taken = new Set<string>();
  const layouts = new Set<string>();
  const byDraft = new Map<Draft, ClassInfo>();
  for (const d of new Set(draftOf.values())) {
    const own = d.layout === null ? null : `${d.master.part}|${d.role}|${d.level}|${d.layout.part}`;
    const second = own !== null && layouts.has(own);
    if (own !== null) layouts.add(own);
    byDraft.set(d, finish(deck, d, idOf(d, masters.length > 1, second, taken), voting));
  }
  const of = new Map<Member, ClassInfo>();
  for (const [m, d] of draftOf) {
    const c = byDraft.get(d);
    if (c !== undefined) of.set(m, c);
  }
  const out: ClassSet = { classes: [...byDraft.values()], members, of, looks, votes: voting, quiet, masters };
  cache.set(deck, out);
  return out;
}
