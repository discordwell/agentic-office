// The census's own classes (the bench's code): members group by master, role and level, and by layout where the
// layout's placeholder declares its own look for that role; each slide votes once per property with the value most of
// its members show; a value at least K2 of at least K1 voting slides share is the class's habit, else the class takes
// the declared value, which a text or table role does not have. Decks of K6 slides or fewer have declared classes
// only. Colours compare by their reference as written.
import type { TextRole } from "@agentic-office/contracts";
import type { DeckRead, MasterRead, ParaProps, PieceRead } from "../reader/index.ts";
import { layoutOf } from "../inherit/index.ts";
import { majority, membersOf, PROPS, type Member, type Prop, type Value } from "./members.ts";
import { K1, K2, K6 } from "./thresholds.ts";

export interface CensusClass {
  readonly id: string;
  readonly master: string | null;
  readonly role: TextRole;
  readonly level: number;
  readonly look: Readonly<Partial<Record<Prop, Value>>>;
  readonly source: Readonly<Partial<Record<Prop, "declared" | "habit">>>;
  readonly slides: number;
}

const DECLARING: ReadonlySet<TextRole> = new Set(["title", "cover.title", "subtitle", "body"]);

/** The master's label: its theme's name, or "master N" in p:sldMasterIdLst order when names repeat or are empty. */
export function masterLabel(deck: DeckRead, m: MasterRead): string {
  const name = m.theme?.name ?? "";
  const same = deck.masters.filter((x) => (x.theme?.name ?? "") === name).length;
  return name === "" || same > 1 ? `master ${deck.masters.indexOf(m) + 1}` : name;
}

function stated(p: ParaProps | undefined): Partial<Record<Prop, Value>> {
  if (p === undefined) return {};
  const r = p.defRun;
  const out: Partial<Record<Prop, Value>> = {};
  if (r?.size !== undefined) out.sizePt = r.size / 100;
  if (r?.bold !== undefined) out.bold = r.bold;
  if (r?.italic !== undefined) out.italic = r.italic;
  if (r?.latin !== undefined) out.face = r.latin;
  if (r?.color !== undefined) out.color = JSON.stringify(r.color);
  if (p.align !== undefined) out.align = p.align;
  if (p.bullet !== undefined) out.bullet = JSON.stringify(p.bullet);
  return out;
}

const placeholders = (pieces: readonly PieceRead[]): PieceRead[] =>
  pieces.flatMap((p) => (p.placeholder === null ? placeholders(p.children) : [p]));
const level = (
  l: ReadonlyMap<number, ParaProps> | null | undefined,
  n: number,
): ParaProps | undefined => l?.get(n) ?? l?.get(0);

/** The member's layout placeholder states a property for its level that differs from what the master states. */
function layoutDeclares(deck: DeckRead, m: Member): boolean {
  if (!DECLARING.has(m.role) || m.piece.placeholder === null || !("piece" in m.at)) return false;
  const slide = deck.slides[m.slide];
  const layout = slide === undefined ? null : layoutOf(deck, slide);
  const ph = m.piece.placeholder;
  const lay =
    placeholders(layout?.pieces ?? []).find((p) => p.placeholder?.idx === ph.idx) ??
    placeholders(layout?.pieces ?? []).find((p) => p.placeholder?.type === ph.type);
  const own = stated(level(lay?.text?.lstStyle, m.level));
  if (Object.keys(own).length === 0) return false;
  const master = deck.masters.find((x) => x.part === m.master);
  const type = ph.type === "ctrTitle" || ph.type === "title" ? "title" : "body";
  const mph = placeholders(master?.pieces ?? []).find(
    (p) =>
      (p.placeholder?.type === "title" ? "title" : "body") === type &&
      (p.placeholder?.type === "title" || p.placeholder?.type === "body"),
  );
  const style = type === "title" ? master?.txStyles.title : master?.txStyles.body;
  const theirs = {
    ...stated(level(style, m.level)),
    ...stated(level(mph?.text?.lstStyle, m.level)),
  };
  return (Object.keys(own) as Prop[]).some((k) => own[k] !== theirs[k]);
}

function classId(deck: DeckRead, m: Member, ownLayout: boolean, manyMasters: boolean): string {
  const base = m.role === "body" ? `body.${m.level}` : m.role;
  const master = deck.masters.find((x) => x.part === m.master);
  const label = manyMasters && master !== undefined ? masterLabel(deck, master) : null;
  if (ownLayout)
    return label === null ? `${base}@${m.layout ?? ""}` : `${base}@${label}/${m.layout ?? ""}`;
  return label === null ? base : `${base}@${label}`;
}

function vote(
  members: readonly Member[],
  prop: Prop,
  small: boolean,
): { value: Value | undefined; source: "declared" | "habit" | undefined } {
  const bySlide = new Map<number, Value[]>();
  for (const m of members) {
    const v = m.look[prop];
    if (v === undefined) continue;
    bySlide.set(m.slide, [...(bySlide.get(m.slide) ?? []), v]);
  }
  const votes = [...bySlide.values()]
    .map((vs) => majority(vs.map((v) => [v, 1] as const)))
    .filter((v): v is Value => v !== undefined);
  const declared = majority(
    members.flatMap((m) =>
      m.declared[prop] === undefined ? [] : [[m.declared[prop], 1] as const],
    ),
  );
  const top = majority(votes.map((v) => [v, 1] as const));
  const share = top === undefined ? 0 : votes.filter((v) => v === top).length;
  if (!small && votes.length >= K1 && top !== undefined && share >= K2 * votes.length)
    return { value: top, source: top === declared ? "declared" : "habit" };
  const role = members[0]?.role;
  if (role === undefined || !DECLARING.has(role) || declared === undefined)
    return { value: undefined, source: undefined };
  return { value: declared, source: "declared" };
}

export function deckClasses(deck: DeckRead): CensusClass[] {
  const members = membersOf(deck);
  const masters = new Set(members.map((m) => m.master));
  const small = deck.slides.length <= K6;
  const groups = new Map<string, Member[]>();
  for (const m of members) {
    const id = classId(deck, m, layoutDeclares(deck, m), masters.size > 1);
    groups.set(id, [...(groups.get(id) ?? []), m]);
  }
  return [...groups].map(([id, list]) => {
    const look: Partial<Record<Prop, Value>> = {};
    const source: Partial<Record<Prop, "declared" | "habit">> = {};
    for (const prop of PROPS) {
      const v = vote(list, prop, small);
      if (v.value !== undefined && v.source !== undefined) {
        look[prop] = v.value;
        source[prop] = v.source;
      }
    }
    const first = list[0];
    return {
      id,
      master: first?.master ?? null,
      role: first?.role ?? "text",
      level: first?.level ?? 1,
      look,
      source,
      slides: new Set(list.map((m) => m.slide)).size,
    };
  });
}
