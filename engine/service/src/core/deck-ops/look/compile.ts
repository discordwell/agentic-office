// A planned look batch written into the package: each edited body over its paragraphs, each piece's place, fill, alt
// text and image, each copy after its piece, each list level and theme, then each restack, deepest parent first,
// which moves whole piece elements with every edit inside them; a relationship no markup of its part names any more
// is dropped, so the old image goes when nothing else uses it. New media bytes join after the part plan is built,
// since the plan writes text, with a Default content type for an extension the package lacks. A property part the deck
// lacks is made as PowerPoint writes it, with its content type and a relationship from the package root.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  emptyPropertyPart,
  NEW_PROPERTY_PART,
  packagePart,
  partXml,
  relationshipsOf,
  replaceParts,
} from "../../opc/index.ts";
import { appendToRoot } from "../../opc/edits.ts";
import { isEl, MC, R } from "../../pml/xml.ts";
import { attribute, childElements, localName, tagName, elementRange } from "../../xml/access.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { Built } from "../../deck-write/parts.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { isIdentity } from "./order.ts";
import { parentToken, slotsOf, type Slot } from "./slots.ts";
import { levelSplices, themeSplices } from "./write-lists.ts";
import { pieceSplices } from "./write-pieces.ts";
import type { LevelEdit, LookWork, Restack } from "./work.ts";

type Ok = Extract<Built, { ok: true }>;
export type LookCompiled =
  | { readonly ok: true; readonly built: Ok }
  | { readonly ok: false; readonly reason: RefusalReason };

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

const within = (s: XmlSplice, r: Slot): boolean =>
  s.from >= r.from && s.to <= r.to && !(s.from === s.to && (s.from === r.from || s.from === r.to));

/** A restack's splices: each moved element written at its new slot with the edits inside it. */
function restackSplices(
  source: string,
  slots: readonly Slot[],
  r: Restack,
  list: XmlSplice[],
): XmlSplice[] {
  const moved = r.order.flatMap((k, j) => (k === j ? [] : [j]));
  const text = new Map<number, string>();
  for (const j of moved) {
    const k = r.order[j] ?? j;
    const slot = slots[k];
    if (slot === undefined) continue;
    const inner = list
      .filter((s) => within(s, slot))
      .map((s) => ({ ...s, from: s.from - slot.from, to: s.to - slot.from }));
    text.set(j, spliceXml(source.slice(slot.from, slot.to), inner));
  }
  const gone = new Set(moved.map((j) => slots[j]));
  const rest = list.filter((s) => ![...gone].some((slot) => slot !== undefined && within(s, slot)));
  return [
    ...rest,
    ...moved.flatMap((j) => {
      const slot = slots[j];
      const t = text.get(j);
      return slot === undefined || t === undefined
        ? []
        : [{ from: slot.from, to: slot.to, text: t }];
    }),
  ];
}

/** Relationship ids a part's markup names, under the prefix it binds to the relationships namespace. */
function named(text: string, rPfx: string | null): Set<string> {
  if (rPfx === null) return new Set();
  const re = new RegExp(
    `\\s${rPfx.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}:[A-Za-z]+="([^"]*)"`,
    "gu",
  );
  return new Set([...text.matchAll(re)].map((m) => m[1] ?? ""));
}

/** The element of the slide's tree or group that holds a piece: its own, or the mc:AlternateContent a branch of which it is in. */
function inTree(t: XmlTokens, piece: number): number {
  const branch = t.parent[piece] ?? -1;
  const around = branch < 0 ? -1 : (t.parent[branch] ?? -1);
  return around >= 0 && isEl(t, around, "AlternateContent", MC) ? around : piece;
}

function splicesOf(w: LookWork): Map<PartName, XmlSplice[]> | RefusalReason {
  const out = new Map<PartName, XmlSplice[]>();
  const add = (part: PartName, s: readonly XmlSplice[]): void => {
    if (s.length > 0) out.set(part, [...(out.get(part) ?? []), ...s]);
  };
  for (const b of w.d.bodies.values()) {
    const s = b.splice();
    if (s !== null) add(b.loc.part, [s]);
  }
  for (const e of w.pieces.values())
    add(e.slide.part, pieceSplices(w.d.plan.tokens(e.slide.part), e));
  // Copies after one piece share its end as their offset, where the splice writer keeps their order.
  for (const a of w.added) {
    const t = w.d.plan.tokens(a.slide.part);
    const at = elementRange(t, inTree(t, a.after.src.token)).to;
    add(a.slide.part, [{ from: at, to: at, text: a.xml }]);
  }
  const byPart = new Map<PartName, LevelEdit[]>();
  for (const e of w.levels.values()) byPart.set(e.part, [...(byPart.get(e.part) ?? []), e]);
  for (const [part, list] of byPart) add(part, levelSplices(w.d.plan.tokens(part), list));
  for (const e of w.themes.values()) add(e.part, themeSplices(w.d.plan.tokens(e.part), e));
  for (const [part, list] of w.parts) add(part, list);
  const restacks = [...w.restacks.values()]
    .filter((r) => !isIdentity(r))
    .sort((a, b) => b.parent.length - a.parent.length);
  for (const r of restacks) {
    const t = w.d.plan.tokens(r.slide.part);
    const pt = parentToken(t, r.slide, r.parent);
    const slots = pt === null ? null : slotsOf(t, pt);
    if (slots === null) return fault(`restack: ${r.slide.part} ${r.parent.join(".")} has no slots`);
    out.set(r.slide.part, restackSplices(t.source, slots, r, out.get(r.slide.part) ?? []));
  }
  return out;
}

function dropUnnamed(w: LookWork, part: PartName, list: readonly XmlSplice[]): void {
  const t = w.d.plan.tokens(part);
  const rPfx = prefixFor(t, R);
  const before = named(t.source, rPfx);
  const after = named(spliceXml(t.source, list), rPfx);
  for (const r of relationshipsOf(w.state.doc, part))
    if (before.has(r.id) && !after.has(r.id)) w.d.plan.unrelate(part, r.id);
}

/** A property part the deck lacks, made with the splices on its empty form; false for a part the deck has. */
function madeProperties(w: LookWork, part: PartName, list: readonly XmlSplice[]): boolean {
  const form = NEW_PROPERTY_PART[part];
  const empty = emptyPropertyPart(part);
  if (form === undefined || empty === null || packagePart(w.state.doc, part) !== undefined)
    return false;
  w.d.plan.add(part, spliceXml(empty.source, list), form.type);
  w.d.plan.relate(null, form.rel, { part });
  return true;
}

/** [Content_Types].xml with a Default for each new extension it lacks, before its first Override. */
function typesWith(
  doc: Ok["doc"],
  media: LookWork["media"],
): { part: PartName; text: string } | null {
  const read = partXml(doc, CONTENT_TYPES_PART);
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const kids = childElements(t, t.root);
  const has = new Set(
    kids.flatMap((i) =>
      localName(tagName(t, i)) === "Default"
        ? [(attribute(t, i, "Extension") ?? "").toLowerCase()]
        : [],
    ),
  );
  const add = [
    ...new Map(media.filter((m) => !has.has(m.ext)).map((m) => [m.ext, m.contentType])).entries(),
  ]
    .map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`)
    .join("");
  if (add === "") return null;
  const first = kids.find((i) => localName(tagName(t, i)) === "Override");
  const s =
    first === undefined
      ? appendToRoot(t, add)
      : { from: elementRange(t, first).from, to: elementRange(t, first).from, text: add };
  return { part: CONTENT_TYPES_PART, text: spliceXml(t.source, [s]) };
}

export function compileLook(w: LookWork): LookCompiled {
  try {
    const splices = splicesOf(w);
    if (!(splices instanceof Map)) return { ok: false, reason: splices };
    for (const [part, list] of splices) {
      if (madeProperties(w, part, list)) continue;
      for (const s of list) w.d.plan.splice(part, s);
      dropUnnamed(w, part, list);
    }
    const built = w.d.plan.build();
    if (!built.ok)
      return {
        ok: false,
        reason: fault(`package: ${built.refusal.reason} ${built.refusal.detail}`),
      };
    if (w.media.length === 0) return { ok: true, built };
    const types = typesWith(built.doc, w.media);
    const r = replaceParts(built.doc, [
      ...w.media.map((m) => ({ part: m.part, bytes: m.bytes })),
      ...(types === null ? [] : [types]),
    ]);
    if (!r.ok)
      return { ok: false, reason: fault(`media: ${r.refusal.reason} ${r.refusal.detail}`) };
    const parts = [
      ...built.parts,
      ...w.media.map((m) => m.part),
      ...(types === null ? [] : [CONTENT_TYPES_PART]),
    ];
    return { ok: true, built: { ...built, doc: r.doc, parts: [...new Set(parts)] } };
  } catch (e) {
    if (e instanceof RangeError) return { ok: false, reason: fault(`splice: ${e.message}`) };
    throw e;
  }
}
