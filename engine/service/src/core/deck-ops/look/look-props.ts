// A set_look's properties in the file's terms: a face, a size, bold, italic, underline, a colour, an alignment, spacing
// and a bullet as one LookSet, the colour and face resolved to theme references (resolve.ts), and a fill for a shape. A
// class compares the set by its own values: a colour by its reference, a face by its theme reference or its name, so
// a set equal to a class's look departs from nothing. A value of null takes the unit's own off.
import type { ClassLook, RefusalReason } from "@agentic-office/contracts";
import { SCRIPTS, type Script } from "@agentic-office/contracts/marks";
import type { AnchorId, ColorRef, LookProps } from "@agentic-office/types";
import { numberingOf } from "../../deck-write/numbering.ts";
import type { Look } from "../../pieces/looks.ts";
import type { SlideModel } from "../../pml/index.ts";
import { besideLatin, resolveColour, resolveFont, type Resolved } from "./resolve.ts";
import type { LookSet, Paint, ParaSet, RunSet } from "./sets.ts";
import type { LookWork } from "./work.ts";

type CorrectedCall = Extract<RefusalReason, { code: "would_depart" }>["options"][number];

const ALIGN: Readonly<Record<string, string>> = {
  left: "l",
  center: "ctr",
  right: "r",
  justify: "just",
};

const EMU_PER_PT = 12_700;

/** A look property as a receipt names it. */
export const LOOK_WORD: Readonly<Record<string, string>> = {
  face: "face",
  sizePt: "size",
  bold: "bold",
  italic: "italic",
  color: "colour",
  align: "alignment",
  bullet: "bullet",
};

export interface Asked {
  readonly set: LookSet;
  readonly fill?: Paint | "none";
  readonly outline?: Outline | "none";
  readonly anchored?: Anchored;
}
/** Where a shape's words stand in its height, as a:bodyPr's anchor has it. */
export type Anchored = "t" | "ctr" | "b";
const ANCHORED = { top: "t", middle: "ctr", bottom: "b" } as const;
/** A shape's line: its width in EMU and its colour. */
export interface Outline {
  readonly width: number;
  readonly paint: Paint;
}

export interface Where {
  readonly slide: SlideModel;
  readonly anchor: AnchorId | null;
  readonly field: string;
  readonly classRef: ColorRef | null;
  readonly departure: boolean;
  readonly fontAsked: boolean;
  readonly asSaid: boolean;
  /** The op again with `set` changed: one property's value, or a flag. */
  readonly call: (change: Record<string, unknown>) => CorrectedCall;
}

const SLOT_OF: Readonly<Record<Script, "latin" | "ea" | "cs">> = { latin: "latin", eastAsia: "ea", complex: "cs" };

/** The face each slot takes: `font` that of every script's letters, `fonts` that of one's over it. */
function facesAsked(w: LookWork, props: LookProps, at: Where): Resolved<Pick<RunSet, "latin" | "ea" | "cs">> {
  const out: { latin?: string | null; ea?: string | null; cs?: string | null } = {};
  const ask = (sent: string, script: Script, field: string, change: (face: string) => Record<string, unknown>): Resolved<string> =>
    resolveFont(w, {
      sent,
      script,
      field: `${at.field}.${field}`,
      slide: at.slide,
      anchor: at.anchor,
      fontAsked: at.fontAsked,
      call: (face) => at.call(face === null ? { fontAsked: true } : change(face)),
    });
  if (props.font === null) Object.assign(out, { latin: null, ea: null, cs: null });
  else if (props.font !== undefined) {
    const f = ask(props.font, "latin", "font", (face) => ({ font: face }));
    if (!f.ok) return f;
    out.latin = f.value;
    for (const script of ["eastAsia", "complex"] as const) out[SLOT_OF[script]] = besideLatin(w, at.slide, f.value, script);
  }
  for (const script of SCRIPTS) {
    const sent = props.fonts?.[script];
    if (sent === undefined) continue;
    const f: Resolved<string | null> =
      sent === null ? { ok: true, value: null } : ask(sent, script, `fonts.${script}`, (face) => ({ fonts: { ...props.fonts, [script]: face } }));
    if (!f.ok) return f;
    out[SLOT_OF[script]] = f.value;
  }
  return { ok: true, value: out };
}

export function askedLook(w: LookWork, props: LookProps, at: Where): Resolved<Asked> {
  const run: { -readonly [K in keyof RunSet]: RunSet[K] } = {};
  const para: { -readonly [K in keyof ParaSet]: ParaSet[K] } = {};
  const faces = facesAsked(w, props, at);
  if (!faces.ok) return faces;
  Object.assign(run, faces.value);
  if (props.sizePt !== undefined) run.sz = props.sizePt === null ? null : Math.round(props.sizePt * 100);
  if (props.bold !== undefined) run.b = props.bold;
  if (props.italic !== undefined) run.i = props.italic;
  if (props.underline !== undefined) run.u = props.underline;
  if (props.color === null) run.color = null;
  else if (props.color !== undefined) {
    const c = paint(w, props.color, "color", at);
    if (!c.ok) return c;
    run.color = c.value;
  }
  if (props.align !== undefined) para.algn = props.align === null ? null : (ALIGN[props.align] ?? props.align);
  const spaced = (v: number | null | undefined, unit: number): number | null | undefined =>
    v == null ? v : Math.round(v * unit);
  const [lnSpc, spcBef, spcAft] = [
    spaced(props.lineSpacing, 100_000),
    spaced(props.spaceBefore, 100),
    spaced(props.spaceAfter, 100),
  ];
  if (lnSpc !== undefined) para.lnSpc = lnSpc;
  if (spcBef !== undefined) para.spcBef = spcBef;
  if (spcAft !== undefined) para.spcAft = spcAft;
  if (props.bullet !== undefined) para.bullet = props.bullet;
  let fill: Paint | "none" | undefined;
  if (props.fill !== undefined) {
    if (props.fill === null) fill = "none";
    else {
      const c = paint(w, props.fill, "fill", at);
      if (!c.ok) return c;
      fill = c.value;
    }
  }
  let outline: Outline | "none" | undefined;
  if (props.outline === null) outline = "none";
  else if (props.outline !== undefined) {
    const { pt } = props.outline;
    const line = { ...at, field: `${at.field}.outline`, classRef: null };
    const c = paint(w, props.outline.color, "color", line, (color) => ({ outline: { pt, color } }));
    if (!c.ok) return c;
    outline = { width: Math.round(pt * EMU_PER_PT), paint: c.value };
  }
  const set: LookSet = { run, para };
  return { ok: true, value: { set, ...(fill === undefined ? {} : { fill }), ...(outline === undefined ? {} : { outline }), ...(props.anchored === undefined ? {} : { anchored: ANCHORED[props.anchored] }) } };
}

/** `set`: the change of the op's set that writes a colour offered in place of the one sent. */
function paint(
  w: LookWork,
  sent: string,
  what: "color" | "fill",
  at: Where,
  set: (color: string) => Record<string, unknown> = (color) => ({ [what]: color }),
): Resolved<Paint> {
  return resolveColour(w, {
    sent,
    field: `${at.field}.${what}`,
    slide: at.slide,
    anchor: at.anchor,
    what,
    classRef: what === "color" ? at.classRef : null,
    departure: at.departure,
    asSaid: at.asSaid,
    call: (slot) => at.call(slot === null ? { departure: true } : set(slot)),
  });
}

const faceRefText = (f: NonNullable<ClassLook["face"]>): string =>
  "theme" in f.ref ? `+${f.ref.theme === "major" ? "mj" : "mn"}-${f.ref.script}` : f.ref.name;

/** The set's values as the class compares them, by ClassLook property: what a departure names. */
export function setValues(set: LookSet): Partial<Record<keyof ClassLook, string>> {
  const r = set.run;
  const p = set.para;
  const out: Partial<Record<keyof ClassLook, string>> = {};
  if (typeof r.latin === "string") out.face = r.latin.toLowerCase();
  if (typeof r.sz === "number") out.sizePt = String(r.sz / 100);
  if (typeof r.b === "boolean") out.bold = String(r.b);
  if (typeof r.i === "boolean") out.italic = String(r.i);
  if (r.color != null) out.color = "ref" in r.color ? r.color.ref : r.color.rgb.toUpperCase();
  if (typeof p.algn === "string") out.align = p.algn;
  if (typeof p.bullet === "string") {
    const list = numberingOf(p.bullet);
    out.bullet = list !== null ? `auto:${list.scheme}` : p.bullet === "none" ? "none" : `char:${p.bullet}`;
  }
  return out;
}

/** A class look's values in the same terms. */
export function classValues(look: ClassLook): Partial<Record<keyof ClassLook, string>> {
  const out: Partial<Record<keyof ClassLook, string>> = {};
  if (look.face !== undefined) out.face = faceRefText(look.face).toLowerCase();
  if (look.sizePt !== undefined) out.sizePt = String(look.sizePt);
  if (look.bold !== undefined) out.bold = String(look.bold);
  if (look.italic !== undefined) out.italic = String(look.italic);
  if (look.color !== undefined) out.color = look.color.ref ?? look.color.rgb.toUpperCase();
  if (look.align !== undefined) out.align = look.align;
  if (look.bullet !== undefined) out.bullet = look.bullet;
  return out;
}

/** A face the class names by its theme reference matches the theme's face sent by name too. */
function sameFace(sent: string, klass: string, look: ClassLook): boolean {
  return sent === klass || sent === look.face?.name.toLowerCase();
}

/** The first property the set gives a value the class's differs from: [prop, sent, class value]. */
export function departsFrom(
  set: LookSet,
  look: ClassLook,
): readonly [keyof ClassLook, string, string] | null {
  const mine = setValues(set);
  const theirs = classValues(look);
  for (const [prop, v] of Object.entries(mine) as [keyof ClassLook, string][]) {
    const c = theirs[prop];
    if (c === undefined || v === c) continue;
    if (prop === "face" && sameFace(v, c, look)) continue;
    return [prop, v, c];
  }
  return null;
}

/** Whether a member's look already shows every value of the set, as the class compares them. */
export function shows(set: LookSet, look: Look, faceRef: string | null): boolean {
  const mine = setValues(set);
  const have: Partial<Record<keyof ClassLook, string>> = {
    ...(look.face === undefined ? {} : { face: look.face.toLowerCase() }),
    ...(look.sizePt === undefined ? {} : { sizePt: String(look.sizePt) }),
    ...(look.bold === undefined ? {} : { bold: String(look.bold) }),
    ...(look.italic === undefined ? {} : { italic: String(look.italic) }),
    ...(look.color === undefined ? {} : { color: look.color.ref ?? look.color.rgb.toUpperCase() }),
    ...(look.align === undefined ? {} : { align: look.align }),
    ...(look.bullet === undefined ? {} : { bullet: look.bullet }),
  };
  return (Object.entries(mine) as [keyof ClassLook, string][]).every(([p, v]) =>
    p === "face" ? v === have.face || v === faceRef : v === have[p],
  );
}
