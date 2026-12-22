// Whether a value of one file reads as a value of another, each file's references followed: a dictionary key by key, a
// stream by its bytes too.
import { dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { resolve } from "./values.ts";

/** A value, and the file whose objects its references name. */
export interface Held {
  readonly doc: ObjectDoc;
  readonly v: PdfValue | null | undefined;
}

const plain = (v: PdfValue): unknown => (v.t === "str" ? [v.t, ...v.v] : [v.t, v.v]);
const none = (v: PdfValue | null): boolean => v === null || v.t === "null";

/** `but`: dictionary keys that may differ. */
export function alike(a: Held, b: Held, but: ReadonlySet<string> = new Set(), seen: Set<string> = new Set()): boolean {
  if (a.v?.t === "ref" && b.v?.t === "ref") {
    const pair = `${a.v.v} ${b.v.v}`;
    if (seen.has(pair)) return true;
    seen.add(pair);
  }
  const [x, y] = [resolve(a.doc, a.v), resolve(b.doc, b.v)];
  if (x === null || y === null || none(x) || none(y)) return none(x) === none(y);
  const same = (p: PdfValue | undefined, q: PdfValue | undefined): boolean =>
    alike({ doc: a.doc, v: p }, { doc: b.doc, v: q }, but, seen);
  if (x.t === "array" && y.t === "array")
    return x.v.length === y.v.length && x.v.every((e, i) => same(e, y.v[i]));
  const [p, q] = [dictOf(x), dictOf(y)];
  if (p === null || q === null) return JSON.stringify(plain(x)) === JSON.stringify(plain(y));
  const keys = [...new Set([...p.keys(), ...q.keys()])].filter((k) => !but.has(k) && k !== "Length");
  if (!keys.every((k) => same(p.get(k), q.get(k)))) return false;
  if (x.t !== "stream" || y.t !== "stream") return x.t === y.t;
  return x.v.raw.length === y.v.raw.length && x.v.raw.every((c, i) => c === y.v.raw[i]);
}
