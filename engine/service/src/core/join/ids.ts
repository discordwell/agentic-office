// The numbers and names that may stand once in a Word file, each where its markup gives or names it, and new ones for a
// file joined to others: one no other file took stays as it is, any other takes the next free one, everywhere the file
// names it.
import type { Named } from "../wml/index.ts";
import { attributesOf, decodeAttribute, escapeAttribute, localName, type XmlSplice } from "../xml/index.ts";

/** A kind of id, each kind unique by itself. `mark`: a revision's, a range's or a bookmark's number. */
export type IdKind =
  | "mark"
  | "comment"
  | "footnote"
  | "endnote"
  | "bookmark"
  | "move"
  | "drawing"
  | "textbox"
  | "control"
  | "para"
  | "durable"
  | "shape"
  | "store";

type Place = readonly [kind: IdKind, ns: string, local: string];

const OFFICE = "{urn:schemas-microsoft-com:office:office}";
const note = (kind: "footnote" | "endnote"): readonly Place[] => [[kind, "w", "id"]];
const COMMENT: readonly Place[] = [["comment", "w", "id"]];
const MOVE: readonly Place[] = [["mark", "w", "id"], ["move", "w", "name"]];
const PARA: readonly Place[] = [["para", "w14", "paraId"]];
const SHAPE: readonly Place[] = [["shape", "", "id"]];
const VML = ["shape", "rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "image", "group"];

const DATA = "{http://schemas.openxmlformats.org/officeDocument/2006/customXml}";
/** The stores Word gives every file: its core and extended properties, and its cover page's (MS-OI29500 2.1.548). */
export const FILE_STORES: ReadonlySet<string> = new Set([
  "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}",
  "{6668398D-A668-4E3E-A5EB-62B293D839F1}",
  "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}",
]);

/** Where each element holds ids. Any other element of WordprocessingML with a w:id holds a mark's. */
const AT: Readonly<Record<string, readonly Place[]>> = {
  "w:p": PARA,
  "w:tr": PARA,
  "w:comment": COMMENT,
  "w:commentRangeStart": COMMENT,
  "w:commentRangeEnd": COMMENT,
  "w:commentReference": COMMENT,
  "w:footnote": note("footnote"),
  "w:footnoteReference": note("footnote"),
  "w:endnote": note("endnote"),
  "w:endnoteReference": note("endnote"),
  "w:bookmarkStart": [["mark", "w", "id"], ["bookmark", "w", "name"]],
  "w:hyperlink": [["bookmark", "w", "anchor"]],
  "w:moveFromRangeStart": MOVE,
  "w:moveToRangeStart": MOVE,
  "w:dataBinding": [["store", "w", "storeItemID"]],
  "w:control": [["shape", "w", "shapeid"]],
  "wp:docPr": [["drawing", "", "id"]],
  "wps:txbx": [["textbox", "", "id"]],
  "wps:linkedTxbx": [["textbox", "", "id"]],
  "w15:commentEx": [["para", "w15", "paraId"], ["para", "w15", "paraIdParent"]],
  "w16cid:commentId": [["para", "w16cid", "paraId"], ["durable", "w16cid", "durableId"]],
  "w16cex:commentExtensible": [["durable", "w16cex", "durableId"]],
  [`${DATA}:datastoreItem`]: [["store", DATA, "itemID"]],
  [`${OFFICE}:OLEObject`]: [["shape", "", "ShapeID"]],
  ...Object.fromEntries(VML.map((x) => [`v:${x}`, SHAPE])),
};
const MARK: readonly Place[] = [["mark", "w", "id"]];
const CONTROL: readonly Place[] = [["control", "w", "val"]];

/** An id as an element holds it, with the source range of its value. */
export interface IdAt {
  readonly kind: IdKind;
  readonly value: string;
  readonly from: number;
  readonly to: number;
}

function placesAt(n: Named, i: number, name: string): readonly Place[] {
  if (name === "w:id") return n.name[n.t.parent[i] ?? -1] === "w:sdtPr" ? CONTROL : [];
  // The separators of the notes stay the first file's, whose own part or settings name them.
  if ((name === "w:footnote" || name === "w:endnote") && separates(n, i)) return [];
  return AT[name] ?? (name.startsWith("w:") ? MARK : []);
}

function separates(n: Named, i: number): boolean {
  const type = attributesOf(n.t, i).find((a) => localName(a.name) === "type")?.raw ?? "normal";
  return type !== "normal";
}

/** The ids the tag at token `i` holds. */
export function idsAt(n: Named, i: number): IdAt[] {
  const name = n.name[i] ?? "";
  const places = name === "" ? [] : placesAt(n, i, name);
  if (places.length === 0 && !name.startsWith("v:")) return [];
  const out: IdAt[] = [];
  for (const a of attributesOf(n.t, i)) {
    const colon = a.name.indexOf(":");
    const ns = colon < 0 ? "" : (n.scope[i]?.get(a.name.slice(0, colon)) ?? "");
    const local = localName(a.name);
    const at = places.find(([, s, l]) => s === ns && l === local);
    const kind = at?.[0] ?? (ns === OFFICE && local === "spid" ? "shape" : undefined);
    if (kind !== undefined && !(kind === "store" && FILE_STORES.has(a.raw.toUpperCase())))
      out.push({ kind, value: decodeAttribute(a.raw), from: a.valueStart, to: a.valueEnd });
  }
  return out;
}

const HEX8 = (v: number): string => v.toString(16).toUpperCase().padStart(8, "0");
/** FNV-1a: a number that hangs on the text alone, so the same files join to the same bytes. */
export function hash(text: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193) >>> 0;
  return h;
}
/** Word refuses a w14:paraId from 0x80000000 on and a durableId from 0x7FFFFFFF on. */
const hex = (old: string, k: number): string => HEX8((hash(`${old}/${k}`) % 0x7ffffffe) + 1);
const guid = (old: string, k: number): string => {
  const h = [0, 1, 2, 3].map((x) => HEX8(hash(`${old}/${k}/${x}`))).join("");
  return `{${h.slice(0, 8)}-${h.slice(8, 12)}-4${h.slice(13, 16)}-A${h.slice(17, 20)}-${h.slice(20, 32)}}`;
};
/** A bookmark's name holds at most 40 characters. */
const suffixed = (old: string, k: number): string => `${old.slice(0, 40 - `_${k + 1}`.length)}_${k + 1}`;

/** The k-th try, from 1, at a new id in the place of `old`; `top`: the highest number of the kind so far. */
const FRESH: Readonly<Record<IdKind, (old: string, k: number, top: number) => string>> = {
  mark: (_, k, top) => String(top + k),
  comment: (_, k, top) => String(top + k),
  footnote: (_, k, top) => String(top + k),
  endnote: (_, k, top) => String(top + k),
  drawing: (_, k, top) => String(top + k),
  textbox: (_, k, top) => String(top + k),
  control: (_, k, top) => String(top + k),
  shape: (old, k, top) => old.replace(/\d*$/u, String(top + k)),
  bookmark: suffixed,
  move: suffixed,
  para: hex,
  durable: hex,
  store: guid,
};
/** The largest number a kind's ids take, past which the next free one is looked for from 1 again. */
const LARGEST = 0x7fffffff;

/** Word takes two names that differ in case for one; a number written "007" is 7. */
const keyOf = (id: string): string => (/^-?\d+$/u.test(id) ? String(Number(id)) : id.toUpperCase());
const numberIn = (id: string): number => Number(/(\d{1,15})$/u.exec(id)?.[1] ?? 0);

/** The ids the joined file holds so far, by kind. */
export class Taken {
  private readonly used = new Map<IdKind, Set<string>>();
  private readonly top = new Map<IdKind, number>();

  private keep(kind: IdKind, id: string): void {
    const held = this.used.get(kind) ?? new Set<string>();
    this.used.set(kind, held.add(keyOf(id)));
    const at = numberIn(id);
    if (at < LARGEST) this.top.set(kind, Math.max(this.top.get(kind) ?? 0, at));
  }

  /** The ids of a file's parts, taken: each one another file holds, by its key, with the new one it has here. */
  take(parts: readonly Named[]): Renamed {
    const own = new Map<IdKind, Map<string, string>>();
    for (const n of parts)
      for (let i = 0; i < n.t.count; i++)
        for (const { kind, value } of idsAt(n, i)) {
          const held = own.get(kind) ?? new Map<string, string>();
          own.set(kind, held.set(keyOf(value), value));
        }
    const renamed = new Map<IdKind, ReadonlyMap<string, string>>();
    for (const [kind, ids] of own) {
      const clash = [...ids].filter(([key]) => this.used.get(kind)?.has(key) === true);
      for (const id of ids.values()) this.keep(kind, id);
      renamed.set(kind, new Map(clash.map(([key, id]) => [key, this.fresh(kind, id)])));
    }
    return new Renamed(renamed);
  }

  /** `id` itself where no part taken has it, else a new one; taken from here on. */
  free(kind: IdKind, id: string): string {
    if (this.used.get(kind)?.has(keyOf(id)) === true) return this.fresh(kind, id);
    this.keep(kind, id);
    return id;
  }

  /** A new id of a kind, near `old` where the kind's are names. */
  fresh(kind: IdKind, old: string): string {
    const top = this.top.get(kind) ?? 0;
    for (let k = 1; ; k++) {
      const id = FRESH[kind](old, k, top >= LARGEST - 1000 ? 0 : top);
      if (this.used.get(kind)?.has(keyOf(id)) === true) continue;
      this.keep(kind, id);
      return id;
    }
  }
}

/** One file's ids that are others in the joined file. */
export class Renamed {
  private readonly to: ReadonlyMap<IdKind, ReadonlyMap<string, string>>;

  constructor(to: ReadonlyMap<IdKind, ReadonlyMap<string, string>>) {
    this.to = to;
  }

  /** What `id` is in the joined file. */
  of(kind: IdKind, id: string): string {
    return this.to.get(kind)?.get(keyOf(id)) ?? id;
  }

  /** The renamed names of a kind, as written in the file, upper case. */
  names(kind: IdKind): ReadonlyMap<string, string> {
    return this.to.get(kind) ?? new Map();
  }

  /** The splices that give each id in a part its new value. */
  splices(n: Named): XmlSplice[] {
    const out: XmlSplice[] = [];
    if ([...this.to.values()].every((m) => m.size === 0)) return out;
    for (let i = 0; i < n.t.count; i++)
      for (const x of idsAt(n, i)) {
        const now = this.of(x.kind, x.value);
        if (now !== x.value) out.push({ from: x.from, to: x.to, text: escapeAttribute(now, '"') });
      }
    return out;
  }
}
