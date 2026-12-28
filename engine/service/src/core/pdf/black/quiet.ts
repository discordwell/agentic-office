// What a page's content says of its parts besides drawing them: the texts of its marks (/ActualText, /Alt, /Contents of
// an artifact), and those of the elements that the file has read aloud for them.
import type { ObjRef } from "@agentic-office/types";
import { placedTokens, type Token } from "../fill/decode.ts";
import { nameRead, type Mark } from "../content/walk.ts";
import { arrayOf, dictOf, nameOf, numOf, pdfArray, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { reachable } from "../notes/history.ts";
import { resolve } from "../read/index.ts";
import { at, textString } from "../read/values.ts";
import { nameWritten } from "../words/rewrite.ts";
import type { Splice } from "../words/write.ts";
import type { PageNode } from "../read/pages.ts";
import { contentStreams } from "../read/pages.ts";
import type { Edited } from "./copies.ts";

const stringsOf = (t: Token): Uint8Array[] => (t.t === "str" ? [t.v] : t.t === "array" ? t.v.flatMap(stringsOf) : []);

/** The property list that a mark names in its content's resources; null where the content holds it itself, or there is none. */
const named = (doc: ObjectDoc, m: Mark): PdfValue | null => {
  const list = m.operands[1];
  return m.operands.length === 2 && list?.t === "name" ? at(doc, at(doc, m.resources, "Properties"), nameRead(list.v)) : null;
};
const isLayer = (list: PdfValue | null): boolean => ["OCG", "OCMD"].includes(nameOf(dictOf(list)?.get("Type")) ?? "");

/** The number by which the file's structure knows what a mark holds. */
export function idOf(doc: ObjectDoc, m: Mark): number | null {
  const list = named(doc, m);
  if (list !== null) return numOf(at(doc, list, "MCID"));
  const k = m.operands.findIndex((t) => t.t === "name" && t.v === "MCID");
  const n = m.operands[k + 1];
  return k > 0 && n?.t === "num" ? n.v : null;
}

/** All that a mark says, but the language of it; or what it says under one key. */
function textsOf(doc: ObjectDoc, m: Mark, only?: string): string[] {
  const list = dictOf(named(doc, m));
  const asked = (key: string | null): boolean => (only === undefined ? key !== "Lang" : key === only);
  const held = list === null
    ? m.operands.flatMap((t, k) => { const key = m.operands[k - 1]; return asked(key?.t === "name" ? key.v : null) ? stringsOf(t) : []; })
    : [...list].flatMap(([k, v]) => { const s = resolve(doc, v); return asked(k) && s?.t === "str" ? [s.v] : []; });
  return held.map(textString);
}

const LETTERS = new Intl.Segmenter(undefined, { granularity: "grapheme" });
/** Whether a mark says that all it holds is one letter, as programs write one that they draw in pieces: its vowels and accents each by itself. */
export const isLetter = (doc: ObjectDoc, m: Mark): boolean => m.op === "BDC" && textsOf(doc, m, "ActualText").some((t) => [...LETTERS.segment(t.trim())].length === 1);

/** Whether a page's content may have marks that say something: it has operators that take a list, or draws forms, which may have them. */
export function marksOwn(doc: ObjectDoc, node: PageNode): boolean {
  const forms = dictOf(at(doc, node.resources, "XObject"));
  return (
    [...(forms?.values() ?? [])].some((v) => nameOf(at(doc, v, "Subtype")) === "Form") ||
    contentStreams(doc, node).some((r) => {
      const data = doc.decoded(r);
      const text = data instanceof Uint8Array ? Buffer.from(data.buffer, data.byteOffset, data.length) : null;
      return text !== null && (text.includes("BDC") || text.includes("DP") || text.includes("BMC") || text.includes("MP"));
    })
  );
}

/** The marks of a page written without what they say: all of it where they hold something that goes, else what tells of it. */
export function quieted(doc: ObjectDoc, { holding, saying }: { readonly holding: ReadonlySet<Mark>; readonly saying: ReadonlySet<Mark> }, tells: (text: string) => boolean): Splice[] {
  return [...new Set([...holding, ...saying])].flatMap((m) => {
    const tag = m.operands[0]?.t === "name" ? nameRead(m.operands[0].v) : "Span";
    const layer = isLayer(named(doc, m));
    const texts = layer ? [] : textsOf(doc, m);
    const loud = tells(tag);
    if (!loud && !(holding.has(m) ? texts.length > 0 : texts.some(tells))) return [];
    const [name, id, list] = [loud ? "/Span" : nameWritten(tag), idOf(doc, m), m.operands[1]];
    const bare = m.op === "DP" || m.op === "MP" ? "MP" : "BMC";
    const text = layer && list?.t === "name" ? `${name} ${nameWritten(list.v)} ${m.op}` : id === null ? `${name} ${bare}` : `${name} <</MCID ${id}>> ${m.op}`;
    return [{ in: m.in, at: m.at, end: m.end, text }];
  });
}

/** What the structure of the file knows a part of a page's content by. */
export const partOf = (doc: ObjectDoc, node: PageNode, m: Mark): string | null => {
  const id = idOf(doc, m);
  return id === null ? null : `${"form" in m.in ? m.in.form.ref : node.ref} ${id}`;
};

const DESCRIBED = ["ActualText", "Alt", "E"];

/** Takes off the texts of the elements that stand for parts of the content that went, or for marks that did, and of those round them. */
export function elementsQuieted(e: Edited, parts: ReadonlySet<string>, gone: ReadonlySet<ObjRef>): boolean {
  const { doc } = e;
  let any = false;
  const up = (ref: ObjRef, page: ObjRef | null, seen: Set<ObjRef>): ObjRef | null => {
    const d = dictOf(doc.get(ref));
    const [own, parent] = [refOf(d?.get("Pg")) ?? page, refOf(d?.get("P"))];
    if (own !== null || parent === null || seen.has(ref)) return own;
    return up(parent, own, seen.add(ref));
  };
  for (const ref of reachable(doc)) {
    const d = dictOf(doc.get(ref));
    if (d?.has("K") !== true || !d.has("S")) continue;
    const kids = resolve(doc, d.get("K"));
    const page = up(ref, null, new Set());
    const holds = (kids?.t === "array" ? kids.v : [d.get("K")]).some((k) => {
      const kid = resolve(doc, k);
      if (kid?.t === "num") return parts.has(`${page} ${kid.v}`);
      const k2 = dictOf(kid);
      if (k2 === null || k2.has("S")) return false;
      const obj = refOf(k2.get("Obj"));
      return obj !== null ? gone.has(obj) : parts.has(`${refOf(k2.get("Stm")) ?? refOf(k2.get("Pg")) ?? page} ${numOf(resolve(doc, k2.get("MCID")))}`);
    });
    if (!holds) continue;
    const seen = new Set<ObjRef>();
    for (let el: ObjRef | null = ref; el !== null && !seen.has(el); el = refOf(dictOf(doc.get(el))?.get("P"))) {
      seen.add(el);
      const had = DESCRIBED.filter((k) => e.dict(el as ObjRef)?.has(k) === true);
      if (had.length === 0) continue;
      e.entries(el, Object.fromEntries(had.map((k) => [k, null])));
      any = true;
    }
  }
  return any;
}

/** The comments of a content, which no viewer shows. */
export function commentsOf(data: Uint8Array): string {
  if (!data.includes(0x25)) return "";
  let [at_, out, picture] = [0, "", false];
  for (const t of [...placedTokens(data), null]) {
    if (!picture) out += new TextDecoder("latin1").decode(data.subarray(at_, t?.at ?? data.length));
    if (t !== null) [at_, picture] = [t.end, t.token.t === "op" && t.token.v === "ID"];
  }
  return out;
}

/** Elements without the parts that are nowhere else in the file any more: a form that was drawn, or a mark that stood on a page. */
export function looseOut(doc: ObjectDoc): Map<ObjRef, PdfValue> {
  const now = new Map<ObjRef, PdfValue>();
  const root = refOf(dictOf(at(doc, doc.trailer, "Root"))?.get("StructTreeRoot"));
  if (root === null) return now;
  const used = reachable(doc, root);
  const loose = (k: PdfValue): boolean => {
    const d = dictOf(resolve(doc, k));
    const to = d === null || d.has("S") ? null : (refOf(d.get("Stm")) ?? refOf(d.get("Obj")));
    return to !== null && !used.has(to);
  };
  for (const ref of reachable(doc)) {
    const d = dictOf(doc.get(ref));
    if (d?.has("K") !== true || !d.has("S")) continue;
    const held = d.get("K") as PdfValue;
    const kids = arrayOf(resolve(doc, held)) ?? [held];
    if (kids.some(loose)) now.set(ref, { t: "dict", v: new Map([...d, ["K", pdfArray(kids.filter((k) => !loose(k)))]]) });
  }
  return now;
}

/** Whether what a page draws still says something in its marks, or in its comments. */
export function stillLoud(doc: ObjectDoc, node: PageNode, saying: ReadonlySet<Mark>, tells: (text: string) => boolean): boolean {
  if (quieted(doc, { holding: new Set(), saying }, tells).length > 0) return true;
  return contentStreams(doc, node).some((r) => {
    const data = doc.decoded(r);
    return data instanceof Uint8Array && tells(commentsOf(data));
  });
}
