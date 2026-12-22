// set_look on a class: every member changes with the fewest edits. A declared value is written where the chain
// declares it for the class: the master's p:titleStyle or p:bodyStyle for a class of the master, the layout's list
// style for a layout's own class, and also each member layout's or master placeholder's list style that states the
// property itself; a member's own value equal to the old one is dropped, so it follows. A master's declaration feeds
// classes outside the targets, so each member it feeds gets the old value written on its layout placeholder's list
// style, and keeps its look. A habit, or a class that declares nothing, is written on each member's runs. Members
// that depart from the class keep their departure.
import type { ClassLook, RefusalReason } from "@agentic-office/contracts";
import type { ClassId, OpId } from "@agentic-office/types";
import type { ClassInfo } from "../../pieces/classes.ts";
import { valueKey, type LookProp } from "../../pieces/looks.ts";
import type { Member } from "../../pieces/members.ts";
import { shapeClasses } from "../../pieces/shapes.ts";
import { declaredPara, declaredRun, layoutOf } from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { cellBody, notesBody, pieceBody, type BodyLoc } from "../../deck-write/units.ts";
import { chainOf, levelOf, states, type PropKey, type Site } from "./class-sites.ts";
import { askedLook, LOOK_WORD } from "./look-props.ts";
import { paragraphUnit, writeParagraph } from "./paragraphs.ts";
import { invalid } from "./resolve.ts";
import { styleCall, type SetLook } from "./set-look.ts";
import { shapeClassLook } from "./shape-class.ts";
import type { LookSet, Paint } from "./sets.ts";
import type { LookWork } from "./work.ts";

const PROP: Readonly<Record<PropKey | "u", LookProp | null>> = {
  latin: "face",
  sz: "sizePt",
  b: "bold",
  i: "italic",
  color: "color",
  algn: "align",
  bullet: "bullet",
  lnSpc: null,
  spcBef: null,
  spcAft: null,
  u: null,
};
const RUN_KEYS = new Set(["latin", "ea", "cs", "sz", "b", "i", "u", "color"]);

const one = (key: string, value: unknown): LookSet =>
  RUN_KEYS.has(key) ? { run: { [key]: value }, para: {} } : { run: {}, para: { [key]: value } };

export function memberLoc(w: LookWork, m: Member): BodyLoc | null {
  const b = w.d.bound;
  if ("notes" in m.at) return notesBody(b, m.slide, m.slideIndex);
  if (m.piece === null) return null;
  return m.cell === null
    ? pieceBody(b, m.slide, m.slideIndex, m.path, m.piece)
    : cellBody(b, m.slide, m.slideIndex, m.path, m.piece, m.cell);
}

/** Whether a member shows its class's value of the property now, so a class write moves it. */
function showsClass(w: LookWork, m: Member, cls: ClassInfo, prop: LookProp | null): boolean {
  if (prop === null || cls.value[prop] === undefined) return true;
  const look = w.d.classes.looks.get(m);
  return look !== undefined && valueKey(prop, look) === valueKey(prop, cls.value);
}

function hasExplicit(m: Member, key: string): boolean {
  if (key === "algn") return m.para.props.align !== undefined;
  if (key === "bullet") return m.para.props.bullet !== undefined;
  const field =
    { latin: "font", sz: "size", b: "bold", i: "italic", color: "color", u: "underline" }[key] ??
    key;
  return m.para.runs.some(
    (r) => "props" in r && (r.props as Record<string, unknown>)[field] !== undefined,
  );
}

/** The member's declared value now, in the set's terms; null where a list level cannot state it. */
function declaredValue(w: LookWork, m: Member, key: PropKey): unknown {
  const deck = w.state.deck;
  if (key === "algn" || key === "bullet") {
    const p = declaredPara(deck, m.slide, m.at, m.paragraph, "layout");
    if (key === "algn") return p.align;
    return p.bullet.kind === "none" ? "none" : p.bullet.kind === "char" ? p.bullet.char : null;
  }
  const r = declaredRun(deck, m.slide, m.at, m.paragraph, "layout");
  if (key === "sz") return Math.round(r.sizePt * 100);
  if (key === "b") return r.bold;
  if (key === "i") return r.italic;
  if (key === "color")
    return (r.color.ref === null ? { rgb: r.color.rgb } : { ref: r.color.ref }) satisfies Paint;
  const f = r.fontRef;
  return "theme" in f ? `+${f.theme === "major" ? "mj" : "mn"}-${f.script}` : f.name;
}

function write(
  w: LookWork,
  m: Member,
  set: LookSet,
  id: OpId,
  index: number,
): RefusalReason | null {
  const loc = memberLoc(w, m);
  if (loc === null) return null;
  const clash = w.d.claim(
    `look:${loc.key}:${m.paragraph}`,
    index,
    paragraphUnit(w, loc, m.paragraph).anchor,
  );
  if (clash !== null) return clash;
  writeParagraph(w, loc, m.paragraph, set, id);
  return null;
}

/** A member whose look a written site changes: its line may change, so it is declared, and its paragraph claimed. */
function declareMember(w: LookWork, m: Member, id: OpId, index: number): RefusalReason | null {
  const loc = memberLoc(w, m);
  if (loc === null) return null;
  const u = paragraphUnit(w, loc, m.paragraph);
  const clash = w.d.claim(`look:${loc.key}:${m.paragraph}`, index, u.anchor);
  if (clash !== null) return clash;
  w.d.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: null });
  if (loc.piece !== null)
    w.changed(
      loc.slide,
      w.d.bound.anchorOf(loc.slide.key, loc.path.length > 1 ? "member" : "piece", loc.path),
    );
  return null;
}

/** The class's members that show the class's value: each takes the new one on its runs. */
function memberWrite(
  w: LookWork,
  cls: ClassInfo,
  key: string,
  value: unknown,
  id: OpId,
  index: number,
): RefusalReason | null {
  const prop = PROP[key as PropKey] ?? null;
  for (const m of cls.members) {
    if (!showsClass(w, m, cls, prop)) continue;
    const r = write(w, m, one(key, value), id, index);
    if (r !== null) return r;
  }
  return null;
}

/** Every outside member a written site feeds keeps its old value, on its layout placeholder or else on its runs. */
function keepFed(
  w: LookWork,
  cls: ClassInfo,
  key: PropKey,
  written: ReadonlySet<string>,
  id: OpId,
  index: number,
): RefusalReason | null {
  const kept = new Set<string>();
  for (const m of w.d.classes.members) {
    if (m.master !== cls.masterModel || cls.members.includes(m)) continue;
    const chain = chainOf(w, m);
    // The site the member's value comes from once the batch's sites state it: the first written or stating one.
    const level = levelOf(m);
    const src = chain.find((s) => written.has(`${s.key}|${level}`) || states(s.list, level, key));
    if (src === undefined || !written.has(`${src.key}|${level}`)) continue;
    const old = declaredValue(w, m, key);
    if (old === null) continue;
    const pin: Site | undefined = chain.find((s) => s.kind === "layout");
    if (pin !== undefined && !written.has(`${pin.key}|${levelOf(m)}`)) {
      w.level(pin.part, pin.at, levelOf(m), one(key, old));
      const name = layoutOf(w.state.deck, m.slide)?.name ?? "a layout";
      const k = w.d.classes.of.get(m)?.id ?? m.role;
      if (!kept.has(`${name}|${k}`))
        w.facts.said.push(
          `${name} keeps the ${LOOK_WORD[PROP[key] ?? ""] ?? key} of ${k} as it was`,
        );
      kept.add(`${name}|${k}`);
    } else {
      const r = write(w, m, one(key, old), id, index);
      if (r !== null) return r;
    }
  }
  return null;
}

/** A member that moves with its class gives up the value its own shape's list style states, as match does. */
function dropOwnList(w: LookWork, m: Member, key: PropKey, level: number): void {
  const loc = memberLoc(w, m);
  if (loc === null || !states(loc.body.lstStyle, level, key)) return;
  const lst = kid(w.d.plan.tokens(loc.part), loc.body.src.token, "lstStyle", A);
  if (lst !== undefined) w.level(loc.part, { list: lst }, level, one(key, null));
}

/** The declared value written at the class's own site and every more specific site that states it. */
function declaredWrite(
  w: LookWork,
  cls: ClassInfo,
  key: PropKey,
  value: unknown,
  id: OpId,
  index: number,
): RefusalReason | null {
  const written = new Set<string>();
  for (const m of cls.members) {
    const chain = chainOf(w, m);
    const level = levelOf(m);
    const home = chain.find((s) => s.kind === (cls.layout !== null ? "layout" : "master_style"));
    if (home === undefined) {
      const r = write(w, m, one(key, value), id, index);
      if (r !== null) return r;
      continue;
    }
    const sites = [
      home,
      ...chain.slice(0, chain.indexOf(home)).filter((s) => states(s.list, level, key)),
    ];
    for (const s of sites) {
      if (written.has(`${s.key}|${level}`)) continue;
      w.level(s.part, s.at, level, one(key, value));
      written.add(`${s.key}|${level}`);
    }
    const moves = showsClass(w, m, cls, PROP[key]);
    if (moves) dropOwnList(w, m, key, level);
    if (moves && hasExplicit(m, key)) {
      const r = write(w, m, one(key, null), id, index);
      if (r !== null) return r;
    } else if (moves) {
      const r = declareMember(w, m, id, index);
      if (r !== null) return r;
    }
  }
  return keepFed(w, cls, key, written, id, index);
}

function notFound(w: LookWork, given: ClassId): RefusalReason {
  const text = w.d.classes.classes;
  const shapes = shapeClasses(w.state.deck, new Set(text.map((c) => c.id)));
  return {
    code: "class_not_found",
    given,
    classes: [
      ...text.map((c) => ({ id: c.id, label: c.label })),
      ...shapes.map((s) => ({ id: s.id, label: s.label })),
    ],
  };
}

export function classLook(
  w: LookWork,
  op: SetLook,
  klass: ClassId,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (!w.ctx.classes)
    return invalid(
      `ops[${index}].targets`,
      "a class",
      "pieces or paragraphs by anchor: classes are off in this session",
    );
  const cls = w.d.classes.classes.find((c) => c.id === klass);
  if (cls === undefined) {
    const shapes = shapeClasses(w.state.deck, new Set(w.d.classes.classes.map((c) => c.id)));
    const shape = shapes.find((s) => s.id === klass);
    return shape === undefined ? notFound(w, klass) : shapeClassLook(w, op, shape, index, id);
  }
  const first = cls.members[0];
  if (first === undefined) return notFound(w, klass);
  const asked = askedLook(w, op.set, {
    slide: first.slide,
    anchor: null,
    field: `ops[${index}].set`,
    classRef: cls.look.color?.ref ?? null,
    departure: op.departure,
    fontAsked: op.fontAsked,
    asSaid: op.asSaid,
    call: (change) => styleCall(w, { ...op, set: { ...op.set, ...change } }, [{ class: klass }]),
  });
  if (!asked.ok) return asked.reason;
  if (asked.value.fill !== undefined)
    return invalid(`ops[${index}].set.fill`, "a fill on a text class", "a shape class or a piece");
  if (asked.value.outline !== undefined)
    return invalid(`ops[${index}].set.outline`, "an outline on a text class", "a shape class or a piece");
  if (asked.value.anchored !== undefined)
    return invalid(`ops[${index}].set.anchored`, "a text class's place in a box", "a shape class or a piece");
  const entries = [...Object.entries(asked.value.set.run), ...Object.entries(asked.value.set.para)];
  for (const [key, value] of entries) {
    const prop = PROP[key as PropKey] ?? null;
    const declared =
      prop !== null && cls.declared !== null && cls.source[prop as keyof ClassLook] !== "habit";
    const r = declared
      ? declaredWrite(w, cls, key as PropKey, value, id, index)
      : memberWrite(w, cls, key, value, id, index);
    if (r !== null) return r;
  }
  w.classWrites.push({ op: id, id: cls.id, set: asked.value.set, members: cls.members });
  return null;
}
