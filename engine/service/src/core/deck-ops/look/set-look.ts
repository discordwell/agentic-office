// set_look on a piece, a paragraph, a cell or a bullet group: every paragraph of the unit takes the look, and a fill
// goes on a shape or a cell (cell-fill.ts). A look that would make a paragraph differ from its class is refused with
// would_depart, whose two calls are the class-wide change and the same call with departure: true; with departure it
// applies. A value equal to a declared class value is written by dropping the paragraph's own, so it follows the class;
// an op sent asSaid drops a colour its body draws the same way. A value of null drops the unit's own, and its body list
// style's, whatever it is.
import type { ClassLook, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, LookProps, OpId, StyleOp } from "@agentic-office/types";
import type { ClassInfo } from "../../pieces/classes.ts";
import { hasText } from "../../pieces/members.ts";
import { plainText } from "../../pieces/text.ts";
import { bodyRun, declaredPara, type Spacing } from "../../pml/index.ts";
import { classOfParagraph } from "../../deck-write/class-look.ts";
import { holdsRun, mismatch, pieceExpectOk, pieceLabels } from "../../deck-write/expect.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { pieceBody, unitAt, type BodyLoc, type Unit } from "../../deck-write/units.ts";
import { writeCellFill } from "./cell-fill.ts";
import { listDropped, states, type PropKey } from "./class-sites.ts";
import { askedLook, departsFrom, setValues, type Asked } from "./look-props.ts";
import { paragraphUnit, shownBy, writeParagraph } from "./paragraphs.ts";
import { drawnOn } from "./resolve.ts";
import type { LookSet, Paint } from "./sets.ts";
import { sizedSets } from "./together.ts";
import type { LookWork } from "./work.ts";

export type SetLook = Extract<StyleOp, { op: "set_look" }>;
type Target = Extract<SetLook["targets"][number], { anchor: AnchorId }>;
type CorrectedCall = Extract<RefusalReason, { code: "would_depart" }>["options"][number];

const READ_ONLY = new Set(["chart", "smartart", "media", "ole", "ink"]);

/** The wire form of a look: deck.style's `set`, whose size is `size`. */
export function wireSet(props: LookProps): Record<string, unknown> {
  const { sizePt, ...rest } = props;
  return { ...rest, ...(sizePt === undefined ? {} : { size: sizePt }) };
}

export function styleCall(
  w: LookWork,
  op: SetLook,
  targets: SetLook["targets"],
  extra: Record<string, unknown> = {},
): CorrectedCall {
  return {
    tool: "deck.style",
    input: {
      base: w.ctx.base,
      ops: [
        {
          set: wireSet(op.set),
          targets: targets.map((t) => ("class" in t ? { class: t.class } : t)),
          ...(op.departure ? { departure: true } : {}),
          ...(op.fontAsked ? { fontAsked: true } : {}),
          ...(op.asSaid ? { asSaid: true } : {}),
          ...(op.upTo === undefined ? {} : { upTo: op.upTo }),
          ...extra,
        },
      ],
    },
  };
}

interface Para0 {
  readonly loc: BodyLoc;
  readonly p: number;
}

function bodiesOf(w: LookWork, u: Extract<Unit, { kind: "piece" | "member" }>): BodyLoc[] {
  const out: BodyLoc[] = [];
  const walk = (piece: typeof u.piece, path: readonly number[]): void => {
    const b = pieceBody(w.d.bound, u.slide, u.index, path, piece);
    if (b !== null) out.push(b);
    piece.children.forEach((c, j) => walk(c, [...path, j]));
  };
  walk(u.piece, u.path);
  return out;
}

const textOf = (loc: BodyLoc, p: number): string => {
  const para = loc.body.paragraphs[p];
  return para === undefined ? "" : plainText(para);
};

/** The paragraphs a unit holds, after its expect, or the refusal. */
function paragraphsOf(w: LookWork, t: Target): { u: Unit; ps: Para0[] } | RefusalReason {
  const r = unitAt(w.d.bound, t.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  const withText = (loc: BodyLoc, ps: readonly number[]): Para0[] =>
    ps.flatMap((p) => {
      const para = loc.body.paragraphs[p];
      return para !== undefined && hasText(para) ? [{ loc, p }] : [];
    });
  switch (u.kind) {
    case "paragraph":
      if (!holdsRun(textOf(u.body, u.paragraph), t.expect))
        return mismatch(w.d.bound, u.anchor, t.expect, textOf(u.body, u.paragraph));
      return { u, ps: [{ loc: u.body, p: u.paragraph }] };
    case "bullet_group":
      if (!holdsRun(textOf(u.body, u.first), t.expect))
        return mismatch(w.d.bound, u.anchor, t.expect, textOf(u.body, u.first));
      return {
        u,
        ps: withText(
          u.body,
          Array.from({ length: u.last - u.first + 1 }, (_, k) => u.first + k),
        ),
      };
    case "cell":
      if (!holdsRun(textOf(u.body, 0), t.expect))
        return mismatch(w.d.bound, u.anchor, t.expect, textOf(u.body, 0));
      return {
        u,
        ps: withText(
          u.body,
          u.body.body.paragraphs.map((_, k) => k),
        ),
      };
    case "piece":
    case "member": {
      if (u.piece.alternate)
        return {
          code: "read_only_piece",
          anchor: u.anchor,
          why: "alternate_content",
          capability: null,
        };
      if (READ_ONLY.has(u.piece.kind))
        return {
          code: "read_only_piece",
          anchor: u.anchor,
          why: u.piece.kind as "chart",
          capability:
            u.piece.kind === "chart"
              ? "chart_data"
              : u.piece.kind === "smartart"
                ? "smartart_text"
                : null,
        };
      if (u.piece.kind === "picture")
        return wrongUnit(u, "a piece with text or a shape", "deck.picture");
      if (!pieceExpectOk(w.d.bound, u, t.expect))
        return mismatch(w.d.bound, u.anchor, t.expect, pieceLabels(w.d.bound, u)[0] ?? "");
      const bodies = bodiesOf(w, u);
      const ps = bodies.flatMap((loc) => withText(loc, loc.body.paragraphs.map((_, k) => k)));
      // A piece that holds spaces alone has them set, as a line kept free between two others.
      const blank = (): Para0[] => bodies.flatMap((loc) => loc.body.paragraphs.flatMap((x, p) => (x.runs.length > 0 ? [{ loc, p }] : [])));
      return { u, ps: ps.length > 0 ? ps : blank() };
    }
    case "slide":
      return wrongUnit(u, "a piece, a paragraph, a cell or a bullet group", "deck.slides");
    case "notes":
      return wrongUnit(u, "a piece, a paragraph, a cell or a bullet group", null);
  }
}

const KEYS: Readonly<Partial<Record<keyof ClassLook, readonly ["run" | "para", PropKey]>>> = {
  face: ["run", "latin"],
  sizePt: ["run", "sz"],
  bold: ["run", "b"],
  italic: ["run", "i"],
  color: ["run", "color"],
  align: ["para", "algn"],
  bullet: ["para", "bullet"],
};

/** A paragraph's spacing, which no class compares. */
const SPACING = [
  ["para", "lnSpc"],
  ["para", "spcBef"],
  ["para", "spcAft"],
] as const;

/**
 * The set as this paragraph writes it: each value equal to its declared class value dropped, so the chain gives it.
 * A value the shape's own list style states at the paragraph's level stays written, or the drop would show that one.
 */
function forParagraph(set: LookSet, cls: ClassInfo | null, loc: BodyLoc, p: number): LookSet {
  if (cls === null) return set;
  const level = loc.body.paragraphs[p]?.level ?? 1;
  const same = (prop: keyof ClassLook): boolean => {
    const key = KEYS[prop]?.[1];
    if (cls.source[prop] !== "declared" || key === undefined) return false;
    if (states(loc.body.lstStyle, level, key)) return false;
    const d = departsFrom(pick(set, prop), cls.look);
    return d === null && setValues(pick(set, prop))[prop] !== undefined;
  };
  const run: Record<string, unknown> = { ...set.run };
  const para: Record<string, unknown> = { ...set.para };
  if (run["latin"] !== undefined && same("face")) run["latin"] = null;
  if (run["sz"] !== undefined && same("sizePt")) run["sz"] = null;
  if (run["b"] !== undefined && same("bold")) run["b"] = null;
  if (run["i"] !== undefined && same("italic")) run["i"] = null;
  if (run["color"] !== undefined && same("color")) run["color"] = null;
  if (para["algn"] !== undefined && same("align")) para["algn"] = null;
  if (para["bullet"] !== undefined && same("bullet")) para["bullet"] = null;
  return { run, para };
}

/**
 * The set as an op sent asSaid writes it on a paragraph: words their body draws in its colour lose their own, so they
 * follow the body as the words beside them do, and ao's folder says their colour as it says those words'.
 */
function bodyDrawn(w: LookWork, set: LookSet, loc: BodyLoc, p: number): LookSet {
  const c = set.run.color;
  if (c == null) return set;
  const body = bodyRun(w.state.deck, loc.slide, loc.at, p).color.rgb.toUpperCase();
  return body === drawnOn(w, loc.slide, c) ? { ...set, run: { ...set.run, color: null } } : set;
}

/** Each spacing of the set that is the one the paragraph's layout gives it dropped, unless its own list style states one. */
function spacedAs(w: LookWork, set: LookSet, loc: BodyLoc, p: number): LookSet {
  const { lnSpc, spcBef, spcAft } = set.para;
  if (lnSpc == null && spcBef == null && spcAft == null) return set;
  const given = declaredPara(w.state.deck, loc.slide, loc.at, p);
  const level = loc.body.paragraphs[p]?.level ?? 1;
  const line = "pct" in given.lineSpacing ? Math.round(given.lineSpacing.pct * 1000) : null;
  const points = (s: Spacing): number | null => ("pts" in s ? Math.round(s.pts * 100) : null);
  const values = { lnSpc: line, spcBef: points(given.before), spcAft: points(given.after) };
  const para: Record<string, unknown> = { ...set.para };
  for (const key of ["lnSpc", "spcBef", "spcAft"] as const)
    if (para[key] === values[key] && !states(loc.body.lstStyle, level, key)) para[key] = null;
  return { ...set, para };
}

/** The values an op takes off, dropped from the body's own list style too; false where that states none of them. */
function takenOff(w: LookWork, loc: BodyLoc, p: number, asked: LookSet): boolean {
  const level = loc.body.paragraphs[p]?.level ?? 1;
  return ([...Object.values(KEYS), ...SPACING] as const)
    .map(([side, key]) => {
      const off: LookSet = { run: {}, para: {}, [side]: { [key]: null } };
      return (asked[side] as Record<string, unknown>)[key] === null && listDropped(w, loc, level, key, off);
    })
    .includes(true);
}

/** The one property of a set, as a set. */
export function pick(set: LookSet, prop: keyof ClassLook): LookSet {
  const k = KEYS[prop];
  if (k === undefined) return { run: {}, para: {} };
  const [side, key] = k;
  const v = (set[side] as Record<string, unknown>)[key];
  if (v === undefined) return { run: {}, para: {} };
  return side === "run" ? { run: { [key]: v }, para: {} } : { run: {}, para: { [key]: v } };
}

function wouldDepart(
  w: LookWork,
  op: SetLook,
  t: Target,
  asked: Asked,
  ps: readonly Para0[],
): RefusalReason | null {
  if (!w.ctx.classes || op.departure) return null;
  for (const { loc, p } of ps) {
    // Notes are the speaker's, not the slides' look: they depart from nothing (core/pieces' departures).
    if (loc.path[0] === -1) continue;
    const cls = classOfParagraph(w.d, loc, p);
    const d = cls === null ? null : departsFrom(asked.set, cls.look);
    if (cls === null || d === null) continue;
    return {
      code: "would_depart",
      anchor: t.anchor,
      klass: cls.id,
      prop: d[0],
      sent: d[1],
      classValue: d[2],
      members: cls.slides,
      options: [
        styleCall(w, { ...op, departure: false }, [{ class: cls.id }]),
        styleCall(w, op, [t], { departure: true }),
      ],
    };
  }
  return null;
}

export function anchorLook(
  w: LookWork,
  op: SetLook,
  t: Target,
  index: number,
  id: OpId,
): RefusalReason | null {
  const got = paragraphsOf(w, t);
  if (!("u" in got)) return got;
  const { u, ps } = got;
  const first = ps[0];
  const cls = first === undefined ? null : classOfParagraph(w.d, first.loc, first.p);
  const asked = askedLook(w, op.set, {
    slide: u.slide,
    anchor: t.anchor,
    field: `ops[${index}].set`,
    classRef: cls?.look.color?.ref ?? null,
    departure: op.departure,
    fontAsked: op.fontAsked,
    asSaid: op.asSaid,
    call: (change) => {
      const flags = Object.fromEntries(
        Object.entries(change).filter(([key]) => key === "departure" || key === "fontAsked"),
      );
      const set = Object.fromEntries(
        Object.entries(change).filter(([key]) => key !== "departure" && key !== "fontAsked"),
      );
      return styleCall(w, { ...op, set: { ...op.set, ...set } }, [t], flags);
    },
  });
  if (!asked.ok) return asked.reason;
  const depart = wouldDepart(w, op, t, asked.value, ps);
  if (depart !== null) return depart;
  const sized = sizedSets(w, op, ps, asked.value.set, index);
  if (!sized.ok) return sized.reason;
  let wrote = false;
  for (const { loc, p } of ps) {
    const { set: own, runs } = sized.value({ loc, p });
    const unit = paragraphUnit(w, loc, p);
    const clash = w.d.claim(`look:${loc.key}:${p}`, index, unit.anchor);
    if (clash !== null) return clash;
    const cls = w.ctx.classes ? classOfParagraph(w.d, loc, p) : null;
    const classed = spacedAs(w, forParagraph(own, cls, loc, p), loc, p);
    const set = op.asSaid ? bodyDrawn(w, classed, loc, p) : classed;
    if (writeParagraph(w, loc, p, set, id, runs)) wrote = true;
    if (takenOff(w, loc, p, own)) wrote = true;
    const look = setValues(shownBy(op.asSaid ? set : own, w.d.body(loc).at(p).para.items));
    if (Object.keys(look).length > 0) w.wants.push({ op: id, anchor: unit.anchor, look });
  }
  const filled =
    asked.value.fill === undefined ? false : fillWritten(w, u, asked.value.fill, index, id);
  if (typeof filled !== "boolean") return filled;
  const lined = asked.value.outline !== undefined && isShape(u);
  if (lined) w.piece(u.slide, u.piece).outline = asked.value.outline;
  const stood = asked.value.anchored !== undefined && isShape(u) && u.piece.text !== null;
  if (stood) w.piece(u.slide, u.piece).anchored = asked.value.anchored;
  return wrote || filled || lined || stood ? null : { code: "no_change", index, why: "already_formatted" };
}

const isShape = (u: Unit): u is Extract<Unit, { kind: "piece" | "member" }> =>
  (u.kind === "piece" || u.kind === "member") && u.piece.kind !== "group";

/** A fill on a shape or a cell: true once written, false for a unit that takes none, or the refusal. */
function fillWritten(
  w: LookWork,
  u: Unit,
  fill: Paint | "none",
  index: number,
  id: OpId,
): RefusalReason | boolean {
  if (isShape(u)) {
    w.piece(u.slide, u.piece).fill = fill;
    return true;
  }
  if (u.kind !== "cell") return false;
  return writeCellFill(w, u, fill, index, id) ?? true;
}
