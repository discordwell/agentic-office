// List levels and themes written as splices: a master's p:titleStyle or p:bodyStyle level, a layout or master
// placeholder's a:lstStyle level, a shape's own a:lstStyle level, each with its a:defRPr; a list level the list lacks
// is added where the schema's order puts it, and a body with no a:lstStyle gets one after its a:bodyPr. A theme write
// sets a colour slot's a:srgbClr and the heading or body face's a:latin.
import { A, kid } from "../../pml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../../xml/tokenize.ts";
import { newEl, readEl, withAttr, writeEl } from "../../deck-write/el.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { isEmpty, setLevel } from "./sets.ts";
import type { LevelEdit, ThemeEdit } from "./work.ts";

const pfxOf = (t: XmlTokens): string => {
  const p = prefixFor(t, A);
  return p === null ? "" : `${p}:`;
};

/** The list's lvlNpPr for the edit's level, rewritten or new. */
function levelXml(
  t: XmlTokens,
  list: number | null,
  e: LevelEdit,
  pfx: string,
): { xml: string; at: number | null } {
  const name = `lvl${e.level}pPr`;
  const lvl = list === null ? undefined : kid(t, list, name, A);
  const def = lvl === undefined ? undefined : kid(t, lvl, "defRPr", A);
  const el = setLevel(
    lvl === undefined ? newEl(`${pfx}${name}`) : readEl(t, lvl),
    def === undefined ? null : readEl(t, def),
    e.set,
    pfx,
  );
  return { xml: writeEl(el), at: lvl ?? null };
}

/** Where a new level goes in the list: before the first later level or its a:extLst, else before the end tag. */
function insertAt(t: XmlTokens, list: number, level: number): number {
  for (const c of childElements(t, list)) {
    const n = localName(tagName(t, c));
    const m = /^lvl(\d)pPr$/u.exec(n);
    if (n === "extLst" || (m !== null && Number(m[1]) > level)) return elementRange(t, c).from;
  }
  return t.start[t.pair[list] ?? list] ?? elementRange(t, list).to;
}

function listSplices(
  t: XmlTokens,
  list: number,
  edits: readonly LevelEdit[],
  pfx: string,
): XmlSplice[] {
  const out: XmlSplice[] = [];
  const fresh: { level: number; xml: string }[] = [];
  for (const e of edits) {
    const l = levelXml(t, list, e, pfx);
    if (l.at !== null) out.push({ ...elementRange(t, l.at), text: l.xml });
    else if (
      !Object.values(e.set.run).every((v) => v === null) ||
      !Object.values(e.set.para).every((v) => v === null)
    )
      fresh.push({ level: e.level, xml: l.xml });
  }
  fresh.sort((a, b) => a.level - b.level);
  if (fresh.length === 0) return out;
  if (t.kind[list] === TOKEN.empty) {
    const name = tagName(t, list);
    const r = elementRange(t, list);
    const open = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, ">");
    out.push({ ...r, text: `${open}${fresh.map((f) => f.xml).join("")}</${name}>` });
    return out;
  }
  for (const f of fresh) {
    const at = insertAt(t, list, f.level);
    out.push({ from: at, to: at, text: f.xml });
  }
  return out;
}

/** The splices of a part's level edits, grouped by the list or body they edit. */
export function levelSplices(t: XmlTokens, edits: readonly LevelEdit[]): XmlSplice[] {
  const pfx = pfxOf(t);
  const byList = new Map<string, LevelEdit[]>();
  for (const e of edits) {
    if (isEmpty(e.set)) continue;
    const k = "list" in e.at ? `l${e.at.list}` : `b${e.at.body}`;
    byList.set(k, [...(byList.get(k) ?? []), e]);
  }
  const out: XmlSplice[] = [];
  for (const list of byList.values()) {
    const at = list[0]?.at;
    if (at === undefined) continue;
    if ("list" in at) out.push(...listSplices(t, at.list, list, pfx));
    else {
      const bodyPr = kid(t, at.body, "bodyPr", A);
      if (bodyPr === undefined) continue;
      const levels = [...list]
        .sort((a, b) => a.level - b.level)
        .map((e) => levelXml(t, null, e, pfx).xml)
        .join("");
      const end = elementRange(t, bodyPr).to;
      out.push({ from: end, to: end, text: `<${pfx}lstStyle>${levels}</${pfx}lstStyle>` });
    }
  }
  return out;
}

/** The theme's colour slots and its heading and body faces, set. */
export function themeSplices(t: XmlTokens, e: ThemeEdit): XmlSplice[] {
  const pfx = pfxOf(t);
  const elements = kid(t, t.root, "themeElements", A);
  const scheme = elements === undefined ? undefined : kid(t, elements, "clrScheme", A);
  const fonts = elements === undefined ? undefined : kid(t, elements, "fontScheme", A);
  const out: XmlSplice[] = [];
  for (const [slot, hex] of e.colors) {
    const el = scheme === undefined ? undefined : kid(t, scheme, slot, A);
    if (el === undefined || t.kind[el] === TOKEN.empty) continue;
    const r = elementRange(t, el);
    const close = t.start[t.pair[el] ?? el] ?? r.to;
    // A system colour slot written with a value becomes an explicit one (inferred from PowerPoint's custom themes).
    out.push({ from: t.start[el + 1] ?? r.from, to: close, text: `<${pfx}srgbClr val="${hex}"/>` });
  }
  const face = (which: "majorFont" | "minorFont", name: string | undefined): void => {
    const f = name === undefined || fonts === undefined ? undefined : kid(t, fonts, which, A);
    const latin = f === undefined ? undefined : kid(t, f, "latin", A);
    if (latin === undefined || name === undefined) return;
    out.push({
      ...elementRange(t, latin),
      text: writeEl(
        withAttr(readEl(t, latin), "typeface", name, [
          "typeface",
          "panose",
          "pitchFamily",
          "charset",
        ]),
      ),
    });
  };
  face("majorFont", e.major);
  face("minorFont", e.minor);
  return out;
}
