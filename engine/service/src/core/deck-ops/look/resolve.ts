// Colours and faces as a look write sends them. A slot or a mapped name is written as sent. A hex that is a theme
// colour on the target's slide is written as a reference: the slot or mapped name the target's class uses when it
// draws that colour there, else the first slot of that colour; any other hex is off_theme unless departure is true. A
// hex sent as said (asSaid) is written as sent, as ao's folder said it. The theme's heading or
// body face is written as +mj-lt or +mn-lt; a face the deck does not use is font_not_in_deck unless fontAsked is
// true, and then the receipt says what draws it here.
import type { FontShown, RefusalReason } from "@agentic-office/contracts";
import { sameFace, type Script } from "@agentic-office/contracts/marks";
import type { AnchorId, ColorRef, ThemeSlot } from "@agentic-office/types";
import { declaredFaces } from "../../pieces/faces.ts";
import { drawColor, layoutOf, masterOf, type SlideModel } from "../../pml/index.ts";
import type { Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";

type CorrectedCall = Extract<RefusalReason, { code: "would_depart" }>["options"][number];
export type Resolved<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly reason: RefusalReason };

export const SLOTS: readonly ThemeSlot[] = [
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
const MAPPED: ReadonlySet<string> = new Set(["tx1", "bg1", "tx2", "bg2"]);
const HEX = /^#?[0-9a-fA-F]{6}$/u;

export const invalid = (field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: field, problem, expected, didYouMean: null }],
});

function distance(a: string, b: string): number {
  const c = (h: string, k: number): number => Number.parseInt(h.slice(k, k + 2), 16);
  return [0, 2, 4].reduce((s, k) => s + (c(a, k) - c(b, k)) ** 2, 0);
}

/** The slot each mapped name draws on the slide: its own map, else its layout's, else its master's. */
function mapOf(w: LookWork, slide: SlideModel): Readonly<Record<string, ThemeSlot>> {
  const master = masterOf(w.state.deck, slide);
  return slide.clrMapOvr ?? layoutOf(w.state.deck, slide)?.clrMapOvr ?? master?.clrMap ?? {};
}

/** The six hex digits a paint draws on the slide. */
export function drawnOn(w: LookWork, slide: SlideModel, c: Paint): string {
  if ("rgb" in c) return c.rgb.toUpperCase();
  const master = masterOf(w.state.deck, slide);
  if (master === null) return "";
  const ctx = { theme: master.theme.colors, map: { ...master.clrMap, ...mapOf(w, slide) } };
  return drawColor({ slot: c.ref as ColorRef, mods: [] }, ctx).rgb.toUpperCase();
}

export interface ColourAsk {
  readonly sent: string;
  readonly field: string;
  readonly slide: SlideModel;
  readonly anchor: AnchorId | null;
  readonly what: "color" | "fill";
  /** The reference the target's class writes its colour as, which a hex that draws it becomes. */
  readonly classRef: ColorRef | null;
  readonly departure: boolean;
  /** The colour as ao's folder says it: a hex stays six hex digits. */
  readonly asSaid: boolean;
  /** The op again with this colour, or with departure: true. */
  readonly call: (colour: string | null) => CorrectedCall;
}

export function resolveColour(w: LookWork, a: ColourAsk): Resolved<Paint> {
  if ((SLOTS as readonly string[]).includes(a.sent) || MAPPED.has(a.sent))
    return { ok: true, value: { ref: a.sent } };
  if (!HEX.test(a.sent))
    return {
      ok: false,
      reason: invalid(
        a.field,
        `"${a.sent}" is neither a theme slot nor six hex digits`,
        "a theme slot such as accent1, or hex such as 1F4E79",
      ),
    };
  const rgb = a.sent.replace("#", "").toUpperCase();
  if (!w.ctx.classes || a.asSaid) return { ok: true, value: { rgb } };
  const theme = masterOf(w.state.deck, a.slide)?.theme.colors;
  const map = mapOf(w, a.slide);
  // The class's own reference first, a slot or a mapped name: two slots of one hex draw alike, and the class's is
  // the one its words follow.
  const classSlot =
    a.classRef === null
      ? null
      : MAPPED.has(a.classRef)
        ? (map[a.classRef] ?? "dk1")
        : (SLOTS.find((x) => x === a.classRef) ?? null);
  const viaClass = classSlot !== null && theme?.[classSlot]?.toUpperCase() === rgb ? a.classRef : null;
  const slot = viaClass ?? SLOTS.find((s) => theme?.[s]?.toUpperCase() === rgb) ?? null;
  if (slot !== null) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "color_as_slot",
      field: a.field,
      from: a.sent,
      to: slot,
      anchor: a.anchor,
    });
    return { ok: true, value: { ref: slot } };
  }
  if (a.departure) return { ok: true, value: { rgb } };
  const nearest = SLOTS.map((s) => ({ slot: s, rgb: theme?.[s] ?? "000000" }))
    .sort((x, y) => distance(x.rgb, rgb) - distance(y.rgb, rgb))
    .slice(0, 3);
  return {
    ok: false,
    reason: {
      code: "off_theme",
      anchor: a.anchor,
      what: a.what,
      sent: a.sent,
      nearest,
      options: [...nearest.map((n) => a.call(n.slot)), a.call(null)],
    },
  };
}

/** Every face the deck names or draws text in, lower case. */
export function deckFaces(w: LookWork): ReadonlySet<string> {
  const out = new Set(declaredFaces(w.state.deck));
  for (const { theme } of w.state.deck.masters)
    for (const f of [theme.fonts.major.ea, theme.fonts.minor.ea, theme.fonts.major.cs, theme.fonts.minor.cs])
      if (f !== null && f !== "") out.add(f.toLowerCase());
  for (const look of w.d.classes.looks.values())
    if (look.face !== undefined) out.add(look.face.toLowerCase());
  return out;
}

export interface FontAsk {
  readonly sent: string;
  /** Whose letters take the face; absent: Latin ones. */
  readonly script?: Script;
  readonly field: string;
  readonly slide: SlideModel;
  readonly anchor: AnchorId | null;
  readonly fontAsked: boolean;
  /** The op again with this face, or with fontAsked: true. */
  readonly call: (face: string | null) => CorrectedCall;
}

/** Each script's face as a theme holds it and as a run names the theme's. */
const THEMED: Readonly<Record<Script, readonly [slot: "latin" | "ea" | "cs", suffix: string]>> = {
  latin: ["latin", "lt"],
  eastAsia: ["ea", "ea"],
  complex: ["cs", "cs"],
};

/** The theme's own of a face for a script's letters, +mj-ea or +mn-ea say; null where the theme names another. */
function themeFace(w: LookWork, slide: SlideModel, name: string, script: Script): string | null {
  const fonts = masterOf(w.state.deck, slide)?.theme.fonts;
  const [slot, suffix] = THEMED[script];
  if (sameFace(fonts?.major[slot] ?? "", name)) return `+mj-${suffix}`;
  return sameFace(fonts?.minor[slot] ?? "", name) ? `+mn-${suffix}` : null;
}

/** What letters of `script` take where `latin` is the face set for all: the theme's for the theme's, else that face. */
export const besideLatin = (w: LookWork, slide: SlideModel, latin: string, script: Script): string =>
  latin.startsWith("+") ? latin.replace(/lt$/u, THEMED[script][1]) : (themeFace(w, slide, latin, script) ?? latin);

/** The face as written: +mj-lt or +mn-lt for the theme's, else the name. */
export function resolveFont(w: LookWork, a: FontAsk): Resolved<string> {
  const script = a.script ?? "latin";
  if (a.sent === "+heading") return { ok: true, value: `+mj-${THEMED[script][1]}` };
  if (a.sent === "+body") return { ok: true, value: `+mn-${THEMED[script][1]}` };
  const theme = themeFace(w, a.slide, a.sent, script);
  if (theme !== null && w.ctx.classes) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "font_as_theme",
      field: a.field,
      from: a.sent,
      to: theme,
      anchor: a.anchor,
    });
    return { ok: true, value: theme };
  }
  return checkFace(w, a.sent, a.fontAsked, a.call, ["+heading", "+body"]);
}

/**
 * A face the deck uses, or one the person asked for by name; else font_not_in_deck, whose options are a call for each
 * face of `offer` and the call with fontAsked. A run takes "+heading" and "+body"; a theme slot takes a face by name.
 */
export function checkFace(
  w: LookWork,
  sent: string,
  fontAsked: boolean,
  call: (face: string | null) => CorrectedCall,
  offer: readonly string[],
): Resolved<string> {
  const faces = deckFaces(w);
  if (faces.has(sent.toLowerCase()) || !w.ctx.classes) return { ok: true, value: sent };
  const drawn = w.ctx.fonts.face(sent, false, false, null);
  if (fontAsked) {
    w.facts.said.push(
      `${sent} is drawn here with ${drawn.drawnWith}; PowerPoint draws it only where it is installed`,
    );
    return { ok: true, value: sent };
  }
  const shown: FontShown[] = [...faces].slice(0, 6).map((f) => {
    const d = w.ctx.fonts.face(f, false, false, null);
    return { name: f, drawnWith: d.drawnWith, status: d.status };
  });
  return {
    ok: false,
    reason: {
      code: "font_not_in_deck",
      sent,
      deckFaces: shown,
      options: [...offer.map((f) => call(f)), call(null)],
    },
  };
}
