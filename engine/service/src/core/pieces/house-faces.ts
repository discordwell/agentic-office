// The deck's own typefaces: a face on most of its slides, or on most of those that hold a kind of piece, whether the
// theme names it or not. A kind is a role and level, and for free text boxes, which share a role, a size too: a card's
// head and its text are two kinds. A flag is for what stands apart, so words in one of these faces depart from no
// class by it, but for a title in another face than the deck's titles have, and for a placeholder's or a table's words
// in the theme's other font where few of its kind are. A face on a box or two is no habit, and stays flagged.
import type { TextRole } from "@agentic-office/contracts";
import type { DeckModel } from "../pml/index.ts";
import { textClasses } from "./classes.ts";
import type { Member } from "./members.ts";
import { HABIT_MIN_SLIDES, HABIT_SHARE, SMALL_DECK } from "./thresholds.ts";

/** Pieces of one kind that have a face on most of their slides; `sizePt` is a free text box's, null for every other role. */
export interface FaceKind {
  readonly role: TextRole;
  readonly level: number;
  readonly sizePt: number | null;
}

/** A face of the deck's own, as its words name it, and the kinds that have it; none for one only most slides have. */
export interface HouseFace {
  readonly face: string;
  readonly kinds: readonly FaceKind[];
}

export interface HouseFaces {
  /** In the order the deck first shows them. */
  readonly faces: readonly HouseFace[];
  /** Whether a member's words in `face` are in the deck's own look, so that the face is no departure. */
  readonly has: (m: Member, face: string) => boolean;
}

const cache = new WeakMap<DeckModel, HouseFaces>();
const isTitle = (role: TextRole): boolean => role === "title" || role === "cover.title";

/** The theme fonts' faces of a deck's masters, in lower case. */
export const themeFaces = (deck: DeckModel): ReadonlySet<string> =>
  new Set(
    deck.masters
      .flatMap((m) => [m.theme.fonts.major.latin, m.theme.fonts.minor.latin])
      .flatMap((f) => (f === null ? [] : [f.toLowerCase()])),
  );

/** The faces on most of the slides that hold these members, in lower case. */
function onMostSlides(members: readonly Member[], faceOf: (m: Member) => string | null): string[] {
  const slides = new Map<string, Set<number>>();
  for (const m of members) {
    const face = faceOf(m);
    if (face !== null) slides.set(face, (slides.get(face) ?? new Set()).add(m.slideIndex));
  }
  const all = new Set(members.map((m) => m.slideIndex)).size;
  return [...slides].flatMap(([face, on]) =>
    on.size >= HABIT_MIN_SLIDES && on.size >= HABIT_SHARE * all ? [face] : [],
  );
}

export function houseFaces(deck: DeckModel): HouseFaces {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const set = textClasses(deck);
  const members = deck.slides.length <= SMALL_DECK ? [] : set.members.filter((m) => m.role !== "notes");
  const faceOf = (m: Member): string | null => set.looks.get(m)?.face?.toLowerCase() ?? null;
  const kindOf = (m: Member): FaceKind => ({
    role: m.role,
    level: m.level,
    sizePt: m.role === "text" ? (set.looks.get(m)?.sizePt ?? null) : null,
  });
  const keyOf = (m: Member): string => Object.values(kindOf(m)).join("|");
  const kinds = new Map<string, Member[]>();
  for (const m of members) kinds.set(keyOf(m), [...(kinds.get(keyOf(m)) ?? []), m]);
  const faces = new Map<string, FaceKind[]>(onMostSlides(members, faceOf).map((f) => [f, []]));
  const usual = new Map([...kinds].map(([key, own]) => [key, onMostSlides(own, faceOf)] as const));
  for (const [key, [one]] of kinds) {
    if (one === undefined) continue;
    for (const face of usual.get(key) ?? []) faces.set(face, [...(faces.get(face) ?? []), kindOf(one)]);
  }
  const theme = themeFaces(deck);
  const nameOf = (face: string): string =>
    members.flatMap((m) => (faceOf(m) === face ? [set.looks.get(m)?.face ?? face] : []))[0] ?? face;
  const first = members.map(faceOf);
  const out: HouseFaces = {
    faces: [...faces]
      .sort(([a], [b]) => first.indexOf(a) - first.indexOf(b))
      .map(([face, list]) => ({ face: nameOf(face), kinds: list })),
    has: (m, named) => {
      const face = named.toLowerCase();
      const own = usual.get(keyOf(m)) ?? [];
      if (own.includes(face)) return true;
      if (isTitle(m.role) && own.length > 0) return false;
      return faces.has(face) && (m.role === "text" || !theme.has(face));
    },
  };
  cache.set(deck, out);
  return out;
}
