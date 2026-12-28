// The objects of a page whose show operators are written again. Each content stream touched is written as a new one,
// and a form XObject touched as a copy under a name of its own, for this page alone: another page, or another place on
// this one, may draw the old. The page's resources are its own from then on, less the form no content names any more,
// so the old words go with it.
import { zlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import { placedTokens } from "../fill/decode.ts";
import type { DrawFont } from "../fill/fonts.ts";
import {
  dictOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  sameValue,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import type { Drawer, FormDrawn, ImageDrawn, Show } from "../content/walk.ts";
import { at, resolve, type PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { nameWritten, rewritten, type PutLetters, type ShowChange } from "./rewrite.ts";

/** New letters of a show operator, in its own font or another. */
export interface Put extends Omit<PutLetters, "named"> {
  readonly own: boolean;
}
export interface ShowEdit {
  readonly show: Show;
  readonly moves: ShowChange["moves"];
  readonly puts: readonly Put[];
}
/** Bytes of a content stream, and what stands in their place. */
export interface Splice {
  readonly in: Drawer;
  readonly at: number;
  readonly end: number;
  readonly text: string;
  /** The property list of the content's resources the old bytes named and the new do not. */
  readonly unnamed?: string;
}

/** A picture that a content draws, and the one it is to draw in its place. */
export interface Repainted {
  readonly drawn: ImageDrawn;
  readonly by: PdfValue;
}

/** What a content's resources gain and lose. */
interface Added {
  readonly fonts: Map<string, PdfValue>;
  readonly forms: Map<string, PdfValue>;
  /** The forms it may draw no more, and the property lists it may name no more. */
  readonly gone: Set<string>;
  readonly lists: Set<string>;
}

function spliced(data: Uint8Array, splices: readonly Splice[]): Uint8Array {
  const parts: Uint8Array[] = [];
  let k = 0;
  for (const s of [...splices].sort((a, b) => a.at - b.at)) {
    parts.push(data.subarray(k, s.at), latin1Bytes(` ${s.text} `));
    k = s.end;
  }
  parts.push(data.subarray(k));
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

const decoded = (doc: ObjectDoc, ref: ObjRef | undefined): Uint8Array => {
  const d = ref === undefined ? null : doc.decoded(ref);
  return d instanceof Uint8Array ? d : new Uint8Array();
};

const flate = (dict: readonly (readonly [string, PdfValue])[], data: Uint8Array): PdfValue =>
  pdfStream([...dict, ["Filter", pdfName("FlateDecode")]], zlibSync(data));

/** The names content gives the operators `ops` as their last operand: an XObject's to Do, a property list's to BDC. */
const namesAt = (data: readonly Uint8Array[], ops: readonly string[]): Set<string> =>
  new Set(
    data.flatMap((d) => {
      const ts = placedTokens(d);
      return ts.flatMap((t, k) => {
        const name = ts[k - 1]?.token;
        return t.token.t === "op" && ops.includes(t.token.v) && name?.t === "name" ? [name.v] : [];
      });
    }),
  );

/** `resources` as a dictionary of their own with what `a` adds to them, less what no content names now. */
function withAdded(doc: ObjectDoc, resources: PdfValue | null, a: Added): PdfValue {
  const own = new Map(dictOf(resolve(doc, resources)) ?? []);
  if (a.fonts.size > 0)
    own.set("Font", pdfDict([...(dictOf(at(doc, resources, "Font")) ?? []), ...a.fonts]));
  if (a.forms.size + a.gone.size > 0) {
    const had = [...(dictOf(at(doc, resources, "XObject")) ?? [])];
    own.set("XObject", pdfDict([...had.filter(([k]) => !a.gone.has(k)), ...a.forms]));
  }
  if (a.lists.size > 0) {
    const had = [...(dictOf(at(doc, resources, "Properties")) ?? [])];
    own.set("Properties", pdfDict(had.filter(([k]) => !a.lists.has(k))));
  }
  return pdfDict(own);
}

function freeName(stem: string, taken: (name: string) => boolean): string {
  let k = 1;
  while (taken(`${stem}${k}`)) k++;
  return `${stem}${k}`;
}

/** One page's change as it is gathered: the bytes each content loses and gains, and what its resources gain. */
class PageWrite {
  private readonly splices = new Map<Drawer, Splice[]>();
  private readonly added = new Map<FormDrawn | null, Added>();
  private readonly doc: ObjectDoc;
  private readonly node: PageNode;
  private readonly next: (value: PdfValue) => ObjRef;
  constructor(doc: ObjectDoc, node: PageNode, next: (value: PdfValue) => ObjRef) {
    [this.doc, this.node, this.next] = [doc, node, next];
  }
  private readonly formOf = (d: Drawer): FormDrawn | null => ("form" in d ? d.form : null);
  private resourcesOf(form: FormDrawn | null): PdfValue | null {
    return form === null ? this.node.resources : form.resources;
  }
  private addedTo(form: FormDrawn | null): Added {
    const had = this.added.get(form) ?? { fonts: new Map(), forms: new Map(), gone: new Set(), lists: new Set() };
    this.added.set(form, had);
    return had;
  }
  splice(s: Splice): void {
    this.splices.set(s.in, [...(this.splices.get(s.in) ?? []), s]);
    if (s.unnamed !== undefined) this.addedTo(this.formOf(s.in)).lists.add(s.unnamed);
  }
  /** Another picture drawn where one was, which the content's resources hold no more unless it draws it elsewhere. */
  repaint({ drawn, by }: Repainted): void {
    const form = this.formOf(drawn.in);
    const held = dictOf(at(this.doc, this.resourcesOf(form), "XObject"));
    const to = this.addedTo(form);
    const name = freeName("AOPicture", (n) => held?.has(n) === true || to.forms.has(n));
    to.forms.set(name, by);
    if (drawn.name !== null) to.gone.add(drawn.name);
    this.splice({ in: drawn.in, at: drawn.at, end: drawn.end, text: `${nameWritten(name)} Do` });
  }
  /** The name the content's resources give a font, one added to them where they hold it under none. */
  fontName(d: Drawer, font: DrawFont): string {
    const form = this.formOf(d);
    const fonts = dictOf(at(this.doc, this.resourcesOf(form), "Font")) ?? new Map<string, PdfValue>();
    const added = this.addedTo(form).fonts;
    const held = [...fonts, ...added].find(([, v]) => sameValue(v, font.entry))?.[0];
    if (held !== undefined) return held;
    const name = freeName("AOFace", (n) => fonts.has(n) || added.has(n));
    added.set(name, font.entry);
    return name;
  }
  /** Each form touched as a new one, the innermost first, drawn by its new name where the old was. */
  private forms(): void {
    const depth = (d: Drawer): number => ("form" in d ? 1 + depth(d.form.by) : 0);
    for (;;) {
      const [deepest] = [...this.splices.keys()]
        .filter((d) => "form" in d)
        .sort((a, b) => depth(b) - depth(a));
      if (deepest === undefined || !("form" in deepest)) return;
      const { form } = deepest;
      const data = spliced(decoded(this.doc, form.ref), this.splices.get(deepest) ?? []);
      this.splices.delete(deepest);
      const added = this.settled(form, [data]);
      const kept = [...(dictOf(this.doc.get(form.ref)) ?? [])].filter(
        ([k]) => !["Length", "Filter", "DecodeParms", "DL"].includes(k),
      );
      const dict: (readonly [string, PdfValue])[] =
        added === null
          ? kept
          : [
              ...kept.filter(([k]) => k !== "Resources"),
              ["Resources", withAdded(this.doc, form.resources, added)],
            ];
      const outer = this.formOf(form.by);
      const names = dictOf(at(this.doc, this.resourcesOf(outer), "XObject"));
      const to = this.addedTo(outer);
      const name = freeName("AOForm", (n) => names?.has(n) === true || to.forms.has(n));
      to.forms.set(name, pdfRef(this.next(flate(dict, data))));
      to.gone.add(form.name);
      this.splice({ in: form.by, at: form.at, end: form.end, text: `${nameWritten(name)} Do` });
    }
  }
  /** What a content's resources gain and lose; null where they stay as they are. */
  private settled(form: FormDrawn | null, data: readonly Uint8Array[]): Added | null {
    const a = this.added.get(form);
    if (a === undefined) return null;
    const without = (names: Set<string>, ops: readonly string[]): Set<string> =>
      names.size === 0 ? names : names.difference(namesAt(data, ops));
    return { ...a, gone: without(a.gone, ["Do"]), lists: without(a.lists, ["BDC", "DP"]) };
  }
  /** The page's dictionary with its content and resources written again. */
  page(value: PdfValue): PdfValue {
    this.forms();
    const refs = contentStreams(this.doc, this.node);
    const byStream = new Map(
      [...this.splices].flatMap(([d, s]) => ("stream" in d ? [[d.stream, s] as const] : [])),
    );
    const data = refs.map((ref, k) => spliced(decoded(this.doc, ref), byStream.get(k) ?? []));
    const list = refs.map((ref, k) =>
      pdfRef(byStream.has(k) ? this.next(flate([], data[k] ?? new Uint8Array())) : ref),
    );
    const [only] = list;
    const contents = list.length === 1 && only !== undefined ? only : pdfArray(list);
    const added = this.settled(null, data);
    const now = withKey(value, "Contents", contents);
    return added === null
      ? now
      : withKey(now, "Resources", withAdded(this.doc, this.node.resources, added));
  }
}

/** The dictionary of page `node` with its show operators and marks changed; `next` gives each new object its number. */
export function pageWritten(
  doc: ObjectDoc,
  node: PageNode,
  change: { readonly shows: readonly ShowEdit[]; readonly splices: readonly Splice[]; readonly pictures?: readonly Repainted[] },
  next: (value: PdfValue) => ObjRef,
): PdfValue {
  const w = new PageWrite(doc, node, next);
  for (const s of change.splices) w.splice(s);
  for (const p of change.pictures ?? []) w.repaint(p);
  for (const { show, moves, puts } of change.shows) {
    const named = puts.map((p) => ({ ...p, named: p.own ? null : w.fontName(show.in, p.font) }));
    w.splice({ in: show.in, at: show.at, end: show.end, text: rewritten(show, { moves, puts: named }) });
  }
  return w.page({ t: "dict", v: node.dict });
}
