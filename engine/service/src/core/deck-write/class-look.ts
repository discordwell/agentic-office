// What a write takes from the class. A new paragraph states nothing the chain gives its class and writes the class's
// habits explicitly; a moved bullet drops what its old class gave it and takes the habits of the class of the box it
// lands in; a level change drops what its old level gave it. Values compare as the class compares them: a colour by
// its reference, a face by its theme reference or its name.
import type { ClassLook, ColorValue, FontRef, TextRole } from "@agentic-office/contracts";
import type { ClassInfo } from "../pieces/classes.ts";
import { roleOf } from "../pieces/members.ts";
import type { SlideModel, TextAt } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import {
  attrOf,
  BULLETS,
  FILLS,
  newEl,
  PPR_ATTRS,
  PPR_KIDS,
  RPR_ATTRS,
  RPR_KIDS,
  withAttr,
  withKid,
  type El,
} from "./el.ts";
import type { Item, Para } from "./para.ts";
import type { BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

type Prop = keyof ClassLook;
const RUN_PROPS: readonly Prop[] = ["face", "sizePt", "bold", "italic", "color"];
const PARA_PROPS: readonly Prop[] = ["align", "bullet"];

/** Where a paragraph sits, as its class is found: its slide, its body and its role. */
export interface ClassWhere {
  readonly slide: SlideModel;
  readonly index: number;
  readonly at: TextAt;
  readonly role: TextRole | null;
}

export function whereOf(loc: BodyLoc): ClassWhere {
  const role: TextRole | null =
    "notes" in loc.at
      ? "notes"
      : loc.cell !== null
        ? loc.cell[0] === 0
          ? "table.header"
          : "table.body"
        : loc.piece === null
          ? null
          : roleOf(loc.piece);
  return { slide: loc.slide, index: loc.index, at: loc.at, role };
}

/** The class a paragraph at `level` of the body belongs to, or would: by its role, its master and its layout. */
export function classFor(w: DeckWork, loc: BodyLoc | ClassWhere, level: number): ClassInfo | null {
  const where = "key" in loc ? whereOf(loc) : loc;
  const role = where.role;
  if (role === null) return null;
  const lv = role === "body" ? level : 1;
  const own = w.classes.members.find(
    (m) =>
      m.slideIndex === where.index &&
      JSON.stringify(m.at) === JSON.stringify(where.at) &&
      m.level === lv &&
      m.role === role,
  );
  const hit = own === undefined ? undefined : w.classes.of.get(own);
  if (hit !== undefined) return hit;
  const candidates = w.classes.classes.filter(
    (c) => c.masterModel.part === where.slide.master && c.role === role && c.level === lv,
  );
  return (
    candidates.find((c) => c.layout?.part === where.slide.layout) ??
    candidates.find((c) => c.layout === null) ??
    null
  );
}

/** The class of the paragraph at `p` of the body now, or null when it is no member. */
export function classOfParagraph(w: DeckWork, loc: BodyLoc, p: number): ClassInfo | null {
  const m = w.classes.members.find(
    (x) =>
      x.slideIndex === loc.index &&
      x.paragraph === p &&
      JSON.stringify(x.at) === JSON.stringify(loc.at),
  );
  return m === undefined ? null : (w.classes.of.get(m) ?? null);
}

/** The class's values that are habits: what a new member must state explicitly. */
export function habits(c: ClassInfo | null): ClassLook {
  if (c === null) return {};
  const out: Record<string, unknown> = {};
  for (const p of [...RUN_PROPS, ...PARA_PROPS])
    if (c.source[p] === "habit" && c.look[p] !== undefined) out[p] = c.look[p];
  return out;
}

const faceText = (ref: FontRef): string =>
  "theme" in ref ? `+${ref.theme === "major" ? "mj" : "mn"}-${ref.script}` : ref.name;

/** A colour's fill, its modifiers as the file wrote them. */
export function colorXml(pfx: string, c: ColorValue): string {
  if ("system" in c) {
    const last = c.lastClr === null ? "" : ` lastClr="${c.lastClr}"`;
    return `<${pfx}solidFill><${pfx}sysClr val="${c.system}"${last}/></${pfx}solidFill>`;
  }
  const mods = c.mods.map((m) => {
    const [name = "", val = ""] = m.split("=");
    return `<${pfx}${name}${val === "" ? "" : ` val="${val}"`}/>`;
  });
  const [name, val] = "slot" in c ? ["schemeClr", c.slot] : ["srgbClr", c.rgb];
  const inner =
    mods.length === 0
      ? `<${pfx}${name} val="${val}"/>`
      : `<${pfx}${name} val="${val}">${mods.join("")}</${pfx}${name}>`;
  return `<${pfx}solidFill>${inner}</${pfx}solidFill>`;
}

/** rPr with its words' colour stated. */
export const stateColor = (rPr: El, c: ColorValue, pfx: string): El =>
  withKid(rPr, FILLS, A, { local: "solidFill", xml: colorXml(pfx, c) }, RPR_KIDS);

/** rPr with the run values of `look` stated. */
export function stateRun(rPr: El, look: ClassLook, pfx: string): El {
  let out = rPr;
  if (look.sizePt !== undefined)
    out = withAttr(out, "sz", String(Math.round(look.sizePt * 100)), RPR_ATTRS);
  if (look.bold !== undefined) out = withAttr(out, "b", look.bold ? "1" : "0", RPR_ATTRS);
  if (look.italic !== undefined) out = withAttr(out, "i", look.italic ? "1" : "0", RPR_ATTRS);
  if (look.color !== undefined) {
    const { ref, rgb } = look.color;
    out = stateColor(out, ref === null ? { rgb, mods: [] } : { slot: ref, mods: [] }, pfx);
  }
  if (look.face !== undefined)
    out = withKid(
      out,
      ["latin"],
      A,
      { local: "latin", xml: `<${pfx}latin typeface="${faceText(look.face.ref)}"/>` },
      RPR_KIDS,
    );
  return out;
}

function bulletXml(pfx: string, key: string): { local: string; xml: string } | null {
  if (key === "none") return { local: "buNone", xml: `<${pfx}buNone/>` };
  if (key.startsWith("char:"))
    return {
      local: "buChar",
      xml: `<${pfx}buChar char="${key.slice(5).replace(/"/gu, "&quot;")}"/>`,
    };
  if (key.startsWith("auto:"))
    return { local: "buAutoNum", xml: `<${pfx}buAutoNum type="${key.slice(5)}"/>` };
  return null;
}

/** pPr with the paragraph values of `look` stated. */
export function statePara(pPr: El, look: ClassLook, pfx: string): El {
  let out = pPr;
  if (look.align !== undefined) out = withAttr(out, "algn", look.align, PPR_ATTRS);
  const b = look.bullet === undefined ? null : bulletXml(pfx, look.bullet);
  if (b !== null) out = withKid(out, BULLETS, A, b, PPR_KIDS);
  return out;
}

const kidXml = (el: El, local: string): string | null =>
  el.kids.find((k) => k.ns === A && k.local === local)?.xml ?? null;
const valOf = (xml: string | null, attr: string): string | null =>
  xml?.match(new RegExp(`\\s${attr}="([^"]*)"`, "u"))?.[1] ?? null;

function faceEqual(rPr: El, look: ClassLook): boolean {
  const face = valOf(kidXml(rPr, "latin"), "typeface");
  if (face === null || look.face === undefined) return false;
  return face === faceText(look.face.ref) || face.toLowerCase() === look.face.name.toLowerCase();
}

function colorEqual(rPr: El, look: ClassLook): boolean {
  const fill = kidXml(rPr, "solidFill");
  if (fill === null || look.color === undefined) return false;
  if (/<[^>]*(lumMod|lumOff|tint|shade|alpha)/u.test(fill)) return false;
  const scheme = /schemeClr/u.test(fill) ? valOf(fill, "val") : null;
  const rgb = /srgbClr/u.test(fill) ? valOf(fill, "val") : null;
  if (scheme !== null) return scheme === look.color.ref;
  return (
    rgb !== null && look.color.ref === null && rgb.toUpperCase() === look.color.rgb.toUpperCase()
  );
}

/** Whether an explicit run value equals the class's, as the class compares them. */
function runEqual(rPr: El, p: Prop, look: ClassLook): boolean {
  if (p === "sizePt")
    return look.sizePt !== undefined && Number(attrOf(rPr, "sz")) === Math.round(look.sizePt * 100);
  if (p === "bold" || p === "italic") {
    const v = attrOf(rPr, p === "bold" ? "b" : "i");
    return v !== undefined && look[p] !== undefined && (v === "1" || v === "true") === look[p];
  }
  return p === "face" ? faceEqual(rPr, look) : colorEqual(rPr, look);
}

function dropRun(rPr: El, p: Prop): El {
  if (p === "sizePt") return withAttr(rPr, "sz", null, RPR_ATTRS);
  if (p === "bold") return withAttr(rPr, "b", null, RPR_ATTRS);
  if (p === "italic") return withAttr(rPr, "i", null, RPR_ATTRS);
  if (p === "face") return withKid(rPr, ["latin"], A, null, RPR_KIDS);
  return withKid(rPr, ["solidFill"], A, null, RPR_KIDS);
}

function bulletKeyOf(pPr: El): string | null {
  for (const local of BULLETS) {
    const xml = kidXml(pPr, local);
    if (xml === null) continue;
    if (local === "buNone") return "none";
    if (local === "buChar") return `char:${valOf(xml, "char") ?? ""}`;
    if (local === "buAutoNum") return `auto:${valOf(xml, "type") ?? "arabicPeriod"}`;
    return "picture";
  }
  return null;
}

/** The paragraph with every explicit look value equal to the class's dropped, so the chain gives it. */
export function dropClassValues(para: Para, look: ClassLook): Para {
  const items = para.items.map((x): Item => {
    if (x.kind !== "run" || x.rPr === null) return x;
    let rPr = x.rPr;
    for (const p of RUN_PROPS) if (runEqual(rPr, p, look)) rPr = dropRun(rPr, p);
    return rPr === x.rPr ? x : { ...x, rPr, raw: null };
  });
  let pPr = para.pPr;
  if (pPr !== null && look.align !== undefined && attrOf(pPr, "algn") === look.align)
    pPr = withAttr(pPr, "algn", null, PPR_ATTRS);
  if (pPr !== null && look.bullet !== undefined && bulletKeyOf(pPr) === look.bullet)
    pPr = withKid(pPr, BULLETS, A, null, PPR_KIDS);
  return { ...para, items, pPr };
}

/** The paragraph with the habits of `look` stated where it states nothing of its own. */
export function takeHabits(para: Para, look: ClassLook): Para {
  const run = Object.fromEntries(
    RUN_PROPS.flatMap((p) => (look[p] === undefined ? [] : [[p, look[p]]])),
  ) as ClassLook;
  const items = para.items.map((x): Item => {
    if (x.kind !== "run") return x;
    const rPr = x.rPr ?? newEl(`${para.pfx}rPr`);
    const free: ClassLook = Object.fromEntries(
      Object.entries(run).filter(([p]) => !explicitRun(rPr, p as Prop)),
    ) as ClassLook;
    return Object.keys(free).length === 0
      ? x
      : { ...x, rPr: stateRun(rPr, free, para.pfx), raw: null };
  });
  const pPr0 = para.pPr ?? newEl(`${para.pfx}pPr`);
  const paraLook: ClassLook = {
    ...(look.align !== undefined && attrOf(pPr0, "algn") === undefined
      ? { align: look.align }
      : {}),
    ...(look.bullet !== undefined && bulletKeyOf(pPr0) === null ? { bullet: look.bullet } : {}),
  };
  const pPr = Object.keys(paraLook).length === 0 ? para.pPr : statePara(pPr0, paraLook, para.pfx);
  return { ...para, items, pPr };
}

function explicitRun(rPr: El, p: Prop): boolean {
  if (p === "sizePt") return attrOf(rPr, "sz") !== undefined;
  if (p === "bold") return attrOf(rPr, "b") !== undefined;
  if (p === "italic") return attrOf(rPr, "i") !== undefined;
  if (p === "face") return kidXml(rPr, "latin") !== null;
  return FILLS.some((f) => kidXml(rPr, f) !== null);
}
