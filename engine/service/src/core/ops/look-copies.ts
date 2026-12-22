// What of a run's, a mark's or a list level's own typeface and size only copies its styles' look, and what is its own:
// the parts style-copies.ts goes through a document with.
import { faceWords, facesNamed, sameFace, SCRIPTS, type Script } from "@agentic-office/contracts/marks";
import type { RunFormat } from "../revisions/write/index.ts";
import { FONT_SLOTS, slotFaces, type FontSlot, type RunProps, type StyleSheet } from "../styles/index.ts";

/** The typeface of each slot and the size of some properties. */
export interface Look {
  readonly faces: ReadonlyMap<FontSlot, string>;
  readonly size: string | undefined;
}
export const lookOf = (sheet: StyleSheet, p: RunProps): Look => ({ faces: slotFaces(sheet, p), size: p.sz });

const turned = (was: Look, now: Look, slot: FontSlot): boolean => !sameFace(was.faces.get(slot), now.faces.get(slot));

/** What of `own` only copied its styles' look `was`, taken off or set so that it is `now`; null where nothing did. */
export function copied(own: Look, was: Look, now: Look): RunFormat | null {
  const slots = new Map<FontSlot, string | null>();
  for (const [slot, face] of own.faces) {
    if (sameFace(face, was.faces.get(slot))) {
      if (turned(was, now, slot)) slots.set(slot, null);
      continue;
    }
    // The style's typeface for another script, as on a digit among Japanese words: it is that script's still.
    const from = FONT_SLOTS.find((s) => sameFace(face, was.faces.get(s)) && turned(was, now, s));
    const to = from === undefined ? undefined : now.faces.get(from);
    if (to !== undefined) slots.set(slot, sameFace(to, now.faces.get(slot)) ? null : to);
  }
  const size = own.size !== undefined && own.size === was.size && now.size !== was.size;
  if (slots.size === 0 && !size) return null;
  return { ...(slots.size === 0 ? {} : { slots }), ...(size ? { size: null } : {}) };
}

const SLOTS_OF: Readonly<Record<Script, readonly FontSlot[]>> = {
  latin: ["ascii", "hAnsi"],
  eastAsia: ["eastAsia"],
  complex: ["cs"],
};

/** The look words of `scripts` keep of their own where their styles' changed, in the words a line shows; null for none. */
export function keptIn(own: Look, was: Look, now: Look, format: RunFormat | null, scripts: readonly Script[]): string | null {
  const faceOf = (s: Script): string | undefined => {
    const slot = SLOTS_OF[s].find((x) => own.faces.has(x));
    if (slot === undefined || format?.slots?.has(slot) === true || !turned(was, now, slot)) return undefined;
    const face = own.faces.get(slot);
    return sameFace(face, now.faces.get(slot)) ? undefined : face;
  };
  const sized = own.size !== undefined && format?.size === undefined && was.size !== now.size && own.size !== now.size;
  const named = facesNamed(SCRIPTS.filter((s) => scripts.includes(s) && faceOf(s) !== undefined), faceOf);
  const look = faceWords({ ...named, ...(sized ? { size: Number(own.size) / 2 } : {}) }).map((w) => w.replace(/^font /u, ""));
  return look.length === 0 ? null : look.join(", ");
}

/** Without the slots and the size `f` changes, a mark's own properties; those set anew as they are set. */
export const after = (own: RunProps, f: RunFormat | null): RunProps => {
  if (f === null) return own;
  const { sz, fonts = {}, ...rest } = own;
  const left = Object.entries(fonts).filter(([slot]) => f.slots?.has(slot as FontSlot) !== true);
  const set = [...(f.slots ?? [])].flatMap(([slot, face]) => (face === null ? [] : [[slot, { face }] as const]));
  return { ...rest, fonts: Object.fromEntries([...left, ...set]), ...(sz === undefined || f.size === null ? {} : { sz }) };
};

/**
 * What of a list level's look goes along: a slot, or the size, that comes to one thing for every paragraph the level
 * numbers, those whose style stays as it is among them; null where nothing does.
 */
export function together(
  all: readonly { readonly was: Look; readonly format: RunFormat | null }[],
  own: Look,
): RunFormat | null {
  const slots = new Map<FontSlot, string | null>();
  for (const [slot, face] of own.faces) {
    // Where a paragraph's style stays as it is, a number in its typeface already needs none of its own.
    const to = all.map(({ was, format }) => {
      const set = format?.slots?.get(slot);
      return set !== undefined ? set : sameFace(face, was.faces.get(slot)) ? null : face;
    });
    const [first = null] = to;
    const turns = all.some((x) => x.format?.slots?.has(slot) === true);
    if (turns && first !== face && to.every((x) => x === first)) slots.set(slot, first);
  }
  const size = all.some((x) => x.format?.size === null) && all.every((x) => own.size === x.was.size);
  return slots.size === 0 && !size ? null : { slots, ...(size ? { size: null } : {}) };
}
