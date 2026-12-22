// Where a class's declared look is written: a member's chain runs from its layout placeholder's list style through
// its master placeholder's to its master's p:titleStyle or p:bodyStyle, or for notes the notes master's
// placeholder and p:notesStyle. A site is one list style at one level; the first site in a member's chain that
// states a property is where that member's value comes from.
import type { PartName } from "@agentic-office/types";
import {
  layoutOf,
  matchPlaceholder,
  type ListStyle,
  type PlaceholderModel,
} from "../../pml/index.ts";
import { masterMatch } from "../../pml/match.ts";
import type { Member } from "../../pieces/members.ts";
import { A, kid, P } from "../../pml/xml.ts";
import type { BodyLoc } from "../../deck-write/units.ts";
import type { LookSet } from "./sets.ts";
import type { LevelAt, LookWork } from "./work.ts";

/** A property as a list level states it: the run keys of RunSet and the paragraph keys of ParaSet. */
export type PropKey = "latin" | "sz" | "b" | "i" | "color" | "algn" | "lnSpc" | "spcBef" | "spcAft" | "bullet";

export interface Site {
  /** "part|list token or body token" with the level: one place a value is written. */
  readonly key: string;
  readonly part: PartName;
  readonly at: LevelAt;
  readonly list: ListStyle | null;
  readonly kind: "layout" | "master_placeholder" | "master_style";
}

const TITLE = new Set(["title", "ctrTitle"]);

type Entry = NonNullable<ReturnType<ListStyle["get"]>>;
const STATED: Readonly<Record<PropKey, (p: Entry) => unknown>> = {
  latin: (p) => p.defRun?.font,
  sz: (p) => p.defRun?.size,
  b: (p) => p.defRun?.bold,
  i: (p) => p.defRun?.italic,
  color: (p) => p.defRun?.color,
  algn: (p) => p.align,
  lnSpc: (p) => p.lineSpacing,
  spcBef: (p) => p.before,
  spcAft: (p) => p.after,
  bullet: (p) => p.bullet,
};

/** Whether a list style states the property at the level, or at its default level. */
export function states(list: ListStyle | null, level: number, prop: PropKey): boolean {
  return [list?.get(level), list?.get(0)].some(
    (p) => p !== undefined && STATED[prop](p) !== undefined,
  );
}

/**
 * A value the body's own list style states at the level, dropped as the paragraph's own is, or the chain would stop
 * there; false where it states none. `set` holds the value as null.
 */
export function listDropped(w: LookWork, loc: BodyLoc, level: number, prop: PropKey, set: LookSet): boolean {
  const list = kid(w.d.plan.tokens(loc.part), loc.body.src.token, "lstStyle", A);
  if (list === undefined || !states(loc.body.lstStyle, level, prop)) return false;
  w.level(loc.part, { list }, level, set);
  return true;
}

function phSite(w: LookWork, ph: PlaceholderModel, kind: Site["kind"]): Site | null {
  const t = w.d.plan.tokens(ph.src.part);
  const body = kid(t, ph.src.token, "txBody", P);
  if (body === undefined) return null;
  const list = kid(t, body, "lstStyle", A);
  const at: LevelAt = list === undefined ? { body } : { list };
  return {
    key: `${ph.src.part}|${"list" in at ? at.list : `b${at.body}`}`,
    part: ph.src.part,
    at,
    list: ph.lstStyle,
    kind,
  };
}

function styleSite(
  w: LookWork,
  part: PartName,
  name: "titleStyle" | "bodyStyle" | "notesStyle",
  list: ListStyle | null,
): Site | null {
  const t = w.d.plan.tokens(part);
  const holder = name === "notesStyle" ? t.root : kid(t, t.root, "txStyles", P);
  const el = holder === undefined ? undefined : kid(t, holder, name, P);
  return el === undefined
    ? null
    : { key: `${part}|${el}`, part, at: { list: el }, list, kind: "master_style" };
}

/** A member's chain of sites, most specific first. */
export function chainOf(w: LookWork, m: Member): Site[] {
  const deck = w.state.deck;
  if (m.role === "notes") {
    const nm = deck.notesMaster;
    if (nm === null) return [];
    const ph = masterMatch(nm, "body");
    return [
      ph === null ? null : phSite(w, ph, "master_placeholder"),
      styleSite(w, nm.part, "notesStyle", nm.body),
    ].filter((s): s is Site => s !== null);
  }
  const ph = m.piece?.placeholder ?? null;
  if (ph === null || m.cell !== null) return [];
  const mm = matchPlaceholder(layoutOf(deck, m.slide), m.master, ph);
  const type = mm.layout?.type ?? ph.type;
  const style = TITLE.has(type) ? m.master.txStyles.title : m.master.txStyles.body;
  return [
    mm.layout === null ? null : phSite(w, mm.layout, "layout"),
    mm.master === null ? null : phSite(w, mm.master, "master_placeholder"),
    styleSite(w, m.master.part, TITLE.has(type) ? "titleStyle" : "bodyStyle", style),
  ].filter((s): s is Site => s !== null);
}

/** The level a member's list style entry is read at: its paragraph's for a body, 1 for every other role. */
export const levelOf = (m: Member): number => (m.role === "body" ? m.level : 1);
