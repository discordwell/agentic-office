// What a look write sets on a run and a paragraph: each property to a value, or null to drop the explicit value
// so the chain gives it. One set applies to a run's a:rPr or a:endParaRPr, a list level's a:defRPr, and a paragraph's
// a:pPr or a list level's a:lvlNpPr, each rewritten with every attribute and child it does not set kept, a new one
// where the schema's order puts it.
import type { Script } from "@agentic-office/contracts/marks";
import { A } from "../../pml/xml.ts";
import {
  BULLETS,
  FILLS,
  newEl,
  PPR_ATTRS,
  PPR_KIDS,
  RPR_ATTRS,
  RPR_KIDS,
  withAttr,
  withKid,
  writeEl,
  type El,
} from "../../deck-write/el.ts";
import { numbered, numberingOf, unnumbered } from "../../deck-write/numbering.ts";

/** A colour as it is written: a theme slot or mapped name, or six hex digits. */
export type Paint = { readonly ref: string } | { readonly rgb: string };

export interface RunSet {
  /** Hundredths of a point. */
  readonly sz?: number | null;
  readonly b?: boolean | null;
  readonly i?: boolean | null;
  readonly u?: boolean | null;
  readonly color?: Paint | null;
  /** A face name, or +mj-lt and +mn-lt. */
  readonly latin?: string | null;
  /** The face of East Asian letters and of complex scripts' ones, written only on words that hold such letters. */
  readonly ea?: string | null;
  readonly cs?: string | null;
}
export interface ParaSet {
  /** "l", "ctr", "r", "just". */
  readonly algn?: string | null;
  /** Its lines in thousandths of a percent of single spacing, and the space before and after it in hundredths of a point. */
  readonly lnSpc?: number | null;
  readonly spcBef?: number | null;
  readonly spcAft?: number | null;
  /** "none", the character drawn, or the number the paragraph's list starts with ("1.", "a)"). */
  readonly bullet?: string | null;
}
export interface LookSet {
  readonly run: RunSet;
  readonly para: ParaSet;
}

export const EMPTY_SET: LookSet = { run: {}, para: {} };

export function isEmpty(s: LookSet): boolean {
  return Object.keys(s.run).length === 0 && Object.keys(s.para).length === 0;
}

/** Two sets as one, the later's values over the earlier's. */
export function merged(a: LookSet, b: LookSet): LookSet {
  return { run: { ...a.run, ...b.run }, para: { ...a.para, ...b.para } };
}

export function paintXml(pfx: string, c: Paint): string {
  const inner =
    "ref" in c ? `<${pfx}schemeClr val="${c.ref}"/>` : `<${pfx}srgbClr val="${c.rgb}"/>`;
  return `<${pfx}solidFill>${inner}</${pfx}solidFill>`;
}

const FACES = ["ea", "cs", "sym"] as const;

const faceIn = (rPr: El, local: string): string | undefined =>
  /\btypeface="([^"]*)"/u.exec(rPr.kids.find((x) => x.local === local)?.xml ?? "")?.[1];

/** The faces a run gives other scripts that are its a:latin's. */
function alikeFaces(rPr: El): string[] {
  const own = faceIn(rPr, "latin");
  return own === undefined ? [] : FACES.filter((s) => faceIn(rPr, s) === own);
}

/** Whether a run whose words hold no Latin letter has a face of its own for them, which a face set on its words leaves. */
const latinApart = (rPr: El, scripts: readonly Script[]): boolean =>
  !scripts.includes("latin") &&
  faceIn(rPr, "latin") !== undefined &&
  SLOTS.every(([local, script]) => !scripts.includes(script) || faceIn(rPr, local) !== faceIn(rPr, "latin"));

const flag = (v: boolean): string => (v ? "1" : "0");

/** The slots a set gives a face beside a:latin, and the script whose letters each draws. */
const SLOTS = [
  ["ea", "eastAsia"],
  ["cs", "complex"],
] as const;

const faceKid = (pfx: string, local: string, name: string | null): { local: string; xml: string } | null =>
  name === null ? null : { local, xml: `<${pfx}${local} typeface="${name.replace(/"/gu, "&quot;")}"/>` };

/**
 * A run's properties, or a list level's a:defRPr, with the set's run values stated or dropped. `scripts`: those its
 * words are written in, each drawn in a face of its own.
 */
export function setRun(rPr: El, s: RunSet, pfx: string, scripts: readonly Script[] = ["latin"]): El {
  let out = rPr;
  if (s.sz !== undefined) out = withAttr(out, "sz", s.sz === null ? null : String(s.sz), RPR_ATTRS);
  if (s.b !== undefined) out = withAttr(out, "b", s.b === null ? null : flag(s.b), RPR_ATTRS);
  if (s.i !== undefined) out = withAttr(out, "i", s.i === null ? null : flag(s.i), RPR_ATTRS);
  if (s.u !== undefined)
    out = withAttr(out, "u", s.u === null ? null : s.u ? "sng" : "none", RPR_ATTRS);
  if (s.color !== undefined)
    out = withKid(
      out,
      FILLS,
      A,
      s.color === null ? null : { local: "solidFill", xml: paintXml(pfx, s.color) },
      RPR_KIDS,
    );
  // A face taken off goes from every script the run gives it, as an editor writes one face for all.
  if (s.latin !== undefined && !latinApart(out, scripts))
    out = withKid(
      out,
      s.latin === null ? ["latin", ...alikeFaces(out)] : ["latin"],
      A,
      faceKid(pfx, "latin", s.latin),
      RPR_KIDS,
    );
  for (const [local, script] of SLOTS) {
    const name = s[local];
    if (name !== undefined && scripts.includes(script)) out = withKid(out, [local], A, faceKid(pfx, local, name), RPR_KIDS);
  }
  return out;
}

function bulletKid(pfx: string, b: string): { local: string; xml: string } {
  if (b === "none") return { local: "buNone", xml: `<${pfx}buNone/>` };
  return { local: "buChar", xml: `<${pfx}buChar char="${b.replace(/"/gu, "&quot;")}"/>` };
}

/** A paragraph's spacing by its element, and the unit a save writes it in. */
const SPACES = [
  ["lnSpc", "spcPct"],
  ["spcBef", "spcPts"],
  ["spcAft", "spcPts"],
] as const;

/** A paragraph's a:pPr, or a list level's a:lvlNpPr, with the set's paragraph values stated or dropped. */
export function setPara(pPr: El, s: ParaSet, pfx: string): El {
  let out = pPr;
  if (s.algn !== undefined) out = withAttr(out, "algn", s.algn, PPR_ATTRS);
  for (const [local, unit] of SPACES) {
    const val = s[local];
    if (val === undefined) continue;
    const xml = `<${pfx}${local}><${pfx}${unit} val="${val ?? 0}"/></${pfx}${local}>`;
    out = withKid(out, [local], A, val === null ? null : { local, xml }, PPR_KIDS);
  }
  if (s.bullet === undefined) return out;
  const list = s.bullet === null ? null : numberingOf(s.bullet);
  return list !== null
    ? numbered(out, list, pfx)
    : withKid(unnumbered(out), BULLETS, A, s.bullet === null ? null : bulletKid(pfx, s.bullet), PPR_KIDS);
}

/** A list level's element with a set applied: its own attributes and bullet, and its a:defRPr's run values. */
export function setLevel(lvl: El, defRPr: El | null, s: LookSet, pfx: string): El {
  const out = setPara(lvl, s.para, pfx);
  if (Object.keys(s.run).length === 0) return out;
  const run = setRun(defRPr ?? newEl(`${pfx}defRPr`), s.run, pfx);
  const xml =
    run.attrs.length === 0 && run.kids.length === 0 ? null : { local: "defRPr", xml: writeEl(run) };
  return withKid(out, ["defRPr"], A, xml, PPR_KIDS);
}
