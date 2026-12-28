// What the slides stand on, brought from theirs onto now's: masters and layouts, piece by piece as a slide is, the
// theme's colours and fonts, the size of the slides, the sections, and what the file says of itself. Layouts and
// masters that came along with a slide are listed.
import type { PartName } from "@agentic-office/types";
import type { Place } from "../deck-compare/acts.ts";
import type { PropDiff } from "../deck-compare/ctx.ts";
import type { GroundDiff } from "../deck-compare/ground.ts";
import { fileProperties, propertiesPart, propertySplice, relationshipsOf, type FileProperty } from "../opc/index.ts";
import { piecesOfSheet } from "../pml/index.ts";
import { A, attr, descendants, kid, P, P14 } from "../pml/xml.ts";
import { childElements } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { relKind } from "../deck-compare/side.ts";
import { sourceOf } from "./body.ts";
import { childNamed } from "./edit.ts";
import type { Merge } from "./merge.ts";
import { mergeSheet } from "./pieces.ts";
import { wantedKeys } from "./words.ts";

const AT: Place = { slide: null, unit: "ground", path: [] };

export function mergeGround(m: Merge, g: GroundDiff): void {
  const act = m.act(g, "ground");
  if (act === null) return;
  const n = m.n.diff.standing.find((x) => x.kind === g.kind && x.part === g.part) ?? null;
  const { masters, layouts } = m.n.diff.grounds;
  const now = g.kind === "theme" ? (n?.partB ?? themeNow(m, g.part)) : ((g.kind === "master" ? masters : layouts).get(g.part) ?? null);
  if (now === null) return;
  const keys = wantedKeys(m, act, g.props, n?.props ?? [], AT);
  if (g.kind === "theme") mergeTheme(m, g.partB, now, keys);
  else {
    mergeOwn(m, g.partB, now, keys);
    const at = (side: Merge["now"], part: PartName) => ({ side, part, slide: null, pieces: piecesOfSheet(side.s.doc, part) });
    const { sheet } = g;
    if (sheet !== null) m.within(act, () => mergeSheet(m, sheet, n?.sheet ?? null, at(m.rule.a, g.part), at(m.theirs, g.partB), at(m.now, now), null, null));
  }
}

/** The theme of now's master that is the one of the base with this theme. */
function themeNow(m: Merge, theme: PartName): PartName | null {
  const base = m.rule.a.s.deck.masters.find((x) => x.theme.part === theme);
  const to = base === undefined ? undefined : m.n.diff.grounds.masters.get(base.part);
  return m.now.s.deck.masters.find((x) => x.part === to)?.theme.part ?? null;
}

function mergeTheme(m: Merge, theirs: PartName, now: PartName, keys: ReadonlySet<string>): void {
  const e = m.edit(now);
  const [t, tt] = [e.t, m.theirs.tokens(theirs)];
  const swap = (own: number | undefined, other: number | undefined): void => {
    if (own !== undefined && other !== undefined) e.replace(own, m.carrier.markup(sourceOf({ side: m.theirs, part: theirs }, other), theirs, now));
  };
  const one = (x: typeof t, name: string): number | undefined => descendants(x, x.root, name, A)[0];
  const [colours, colours2] = [one(t, "clrScheme"), one(tt, "clrScheme")];
  for (const key of keys) {
    if (key === "headingFont" || key === "bodyFont") swap(one(t, key === "bodyFont" ? "minorFont" : "majorFont"), one(tt, key === "bodyFont" ? "minorFont" : "majorFont"));
    else if (key === "formats") swap(one(t, "fmtScheme"), one(tt, "fmtScheme"));
    else if (key === "name") e.attribute(t.root, "name", escapeAttribute(attr(tt, tt.root, "name") ?? "", '"'));
    else if (colours !== undefined && colours2 !== undefined) swap(kid(t, colours, key, A), kid(tt, colours2, key, A));
  }
}

const STYLES: ReadonlySet<string> = new Set(["titleStyle", "bodyStyle", "otherStyle"]);
/** What a master or a layout states beside its pieces. */
function mergeOwn(m: Merge, theirs: PartName, now: PartName, keys: ReadonlySet<string>): void {
  if (keys.size === 0) return;
  const e = m.edit(now);
  const [t, tt] = [e.t, m.theirs.tokens(theirs)];
  const xml = (el: number): string => m.carrier.markup(sourceOf({ side: m.theirs, part: theirs }, el), theirs, now);
  const [cSld, cSld2] = [kid(t, t.root, "cSld", P), kid(tt, tt.root, "cSld", P)];
  if (cSld === undefined || cSld2 === undefined) return;
  for (const key of keys) {
    if (key === "name") e.attribute(cSld, "name", escapeAttribute(attr(tt, cSld2, "name") ?? "", '"'));
    else if (key === "masterPieces") e.attribute(t.root, "showMasterSp", attr(tt, tt.root, "showMasterSp") ?? null);
    else {
      const holder = (x: typeof t, root: number): number | undefined => (STYLES.has(key) ? childNamed(x, childNamed(x, root, "txStyles") ?? root, key) : childNamed(x, key === "background" ? (kid(x, root, "cSld", P) ?? root) : root, key === "background" ? "bg" : key));
      const [own, other] = [holder(t, t.root), holder(tt, tt.root)];
      if (own !== undefined && other !== undefined) e.replace(own, xml(other));
      else if (own !== undefined) e.cut(own);
      else if (other !== undefined && key === "background") e.before(childElements(t, cSld)[0] ?? cSld, xml(other));
      else if (other !== undefined) e.after(cSld, xml(other));
    }
  }
}

const FILE: Readonly<Record<string, FileProperty>> = { "deck title": "title", "deck author": "author" };

/** The deck's own properties: the slides' size, its sections, its title and author. */
export function mergeDeck(m: Merge, props: readonly PropDiff[]): void {
  const at: Place = { slide: null, unit: "deck", path: [] };
  for (const p of props) {
    const act = m.act(p, "deck");
    if (act === null || wantedKeys(m, act, [p], m.n.diff.props, at).size === 0) continue;
    if (p.key === "deck size") mergeSize(m);
    else if (p.key === "deck sections") mergeSections(m);
    else if (FILE[p.key] !== undefined) {
      const name = FILE[p.key] as FileProperty;
      const part = propertiesPart(m.now.s.doc, "core");
      const value = fileProperties(m.theirs.s.doc)[name] ?? "";
      m.plan.splice(part, propertySplice(m.now.tokens(part), name, value));
    }
  }
}

function mergeSize(m: Merge): void {
  const [own, theirs] = [m.now.s.deck.part, m.theirs.s.deck.part];
  const e = m.edit(own);
  const [x, y] = [kid(e.t, e.t.root, "sldSz", P), kid(m.theirs.tokens(theirs), m.theirs.tokens(theirs).root, "sldSz", P)];
  if (x !== undefined && y !== undefined) e.replace(x, sourceOf({ side: m.theirs, part: theirs }, y));
}

/** Theirs' sections over the slides that now has, by the slides both know. */
function mergeSections(m: Merge): void {
  const back = new Map([...m.t.diff.slidePairs].map(([a, b]) => [b, a] as const));
  const theirs = m.theirs.s.deck;
  const keyNow = (key: number): string | null => {
    const a = back.get(theirs.slides.findIndex((s) => s.key === key));
    const to = a === undefined ? undefined : m.n.diff.slidePairs.get(a);
    return to === undefined ? null : String(m.now.s.deck.slides[to]?.key ?? "");
  };
  const e = m.edit(m.now.s.deck.part);
  const { t } = e;
  const list = descendants(t, t.root, "sectionLst", P14)[0];
  const named = theirs.sections.map((s) => ({ s, ids: s.slides.flatMap((k) => keyNow(k) ?? []) }));
  // A slide of now that theirs does not know stays in the section of the one before it.
  const listed = new Set(named.flatMap((x) => x.ids));
  m.now.s.deck.slides.forEach((s, k) => {
    if (listed.has(String(s.key))) return;
    const before = String(m.now.s.deck.slides[k - 1]?.key ?? "");
    const home = named.find((x) => x.ids.includes(before)) ?? named[0];
    home?.ids.splice(before === "" ? 0 : home.ids.indexOf(before) + 1, 0, String(s.key));
  });
  const xml = named.map(({ s, ids }) => `<p14:section name="${escapeAttribute(s.name, '"')}" id="${s.id}"><p14:sldIdLst>${ids.map((id) => `<p14:sldId id="${id}"/>`).join("")}</p14:sldIdLst></p14:section>`).join("");
  const made = xml === "" ? "" : `<p14:sectionLst xmlns:p14="${P14}">${xml}</p14:sectionLst>`;
  if (list !== undefined) {
    const ext = t.parent[list] ?? list;
    if (made === "") e.cut(ext);
    else e.replace(list, made);
    return;
  }
  if (made === "") return;
  const ext = `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">${made}</p:ext>`;
  const all = kid(t, t.root, "extLst", P);
  if (all === undefined) e.append(t.root, `<p:extLst>${ext}</p:extLst>`);
  else e.append(all, ext);
}

/** Lists the layouts and masters that came along where the deck looks for them. */
export function listGrounds(m: Merge): void {
  const { deck } = m.now.s;
  const top = (): number => {
    const ids = deck.masters.flatMap((x) => {
      const t = m.now.tokens(x.part);
      return descendants(t, t.root, "sldLayoutId", P).map((el) => Number(attr(t, el, "id") ?? 0));
    });
    const t = m.now.tokens(deck.part);
    return Math.max(2_147_483_647, ...ids, ...descendants(t, t.root, "sldMasterId", P).map((el) => Number(attr(t, el, "id") ?? 0)));
  };
  let next = top();
  const own = new Set(deck.masters.map((x) => x.part));
  const type = (kind: string): string => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`;
  for (const g of m.carrier.grounds) {
    if (g.kind === "slideMaster") {
      m.plan.reshape(g.name, (xml) => xml.replace(/(<p:sldLayoutId\b[^>]*?\sid=")\d+"/gu, (_, a: string) => `${a}${++next}"`));
      const e = m.edit(deck.part);
      const list = kid(e.t, e.t.root, "sldMasterIdLst", P);
      if (list !== undefined) e.append(list, `<p:sldMasterId id="${++next}" r:id="${m.plan.relate(deck.part, type("slideMaster"), { part: g.name })}"/>`);
    } else if (g.kind === "notesMaster") {
      const e = m.edit(deck.part);
      const id = m.plan.relate(deck.part, type("notesMaster"), { part: g.name });
      const after = kid(e.t, e.t.root, "sldMasterIdLst", P);
      if (after !== undefined) e.after(after, `<p:notesMasterIdLst><p:notesMasterId r:id="${id}"/></p:notesMasterIdLst>`);
    } else {
      const theirs = relationshipsOf(m.theirs.s.doc, g.from).find((r) => relKind(r.type) === "slideMaster")?.part;
      const master = theirs == null ? null : m.carrier.part(theirs, "slideMaster");
      if (master === null || !own.has(master)) continue;
      const e = m.edit(master);
      const list = kid(e.t, e.t.root, "sldLayoutIdLst", P);
      if (list !== undefined) e.append(list, `<p:sldLayoutId id="${++next}" r:id="${m.plan.relate(master, type("slideLayout"), { part: g.name })}"/>`);
    }
  }
}
