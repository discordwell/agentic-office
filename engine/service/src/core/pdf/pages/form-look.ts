// How the fields of a page list's result go on looking as their own form sets them. The result has one form, with the
// first form's default look (/DA, /Q) and one list of fonts by name (/DR). A later form's field that names no look of
// its own is given its form's, and a font whose name an earlier form has for another font takes a name of its own,
// which the looks that name it follow.
import {
  dictOf,
  pdfNum,
  pdfStr,
  withKey,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { alike, type Held } from "../read/alike.ts";
import { at, catalogOf, resolve } from "../read/index.ts";

/** What the forms so far set: the first one's default look, and each font by its name in the result. */
export interface TakenLooks {
  first: Look | null;
  readonly fonts: Map<string, Held>;
}
export const noLooks = (): TakenLooks => ({ first: null, fonts: new Map() });

interface Look {
  readonly da: string | null;
  readonly q: number;
}

/** One form's looks in the result. */
export interface KeptLook {
  /** Its fonts, by their names in the result. */
  readonly fonts: ReadonlyMap<string, PdfValue>;
  /** One of its fields or widgets, `root` at the top of its tree, with the look its own form gives it. */
  instead(value: PdfValue, root: boolean): PdfValue;
}

const latin1 = new TextDecoder("latin1");
const daOf = (doc: ObjectDoc, v: PdfValue | null | undefined): string | null => {
  const r = resolve(doc, v);
  return r?.t === "str" ? latin1.decode(r.v) : null;
};
/** The font a look sets: `/Helv 9 Tf`. */
const SETS_FONT = /\/([^\s/()<>[\]{}%]+)(?=\s+[-+.\d]+\s+Tf\b)/gu;

/** The names the form's fonts take beside those of `taken`, which grows; one that stays is not listed. */
function fontNames(fonts: ReadonlyMap<string, Held>, taken: TakenLooks): Map<string, string> {
  const out = new Map<string, string>();
  for (const [name, font] of fonts) {
    let now = name;
    const free = (n: string): boolean => {
      const there = taken.fonts.get(n);
      return there === undefined ? n === name || !fonts.has(n) : alike(there, font);
    };
    for (let k = 2; !free(now); k++) now = `${name}_${k}`;
    if (now !== name) out.set(name, now);
    if (!taken.fonts.has(now)) taken.fonts.set(now, font);
  }
  return out;
}

/** The look of a form with kept fields, beside the forms before it in `taken`, which grows. */
export function keptLook(doc: ObjectDoc, taken: TakenLooks): KeptLook {
  const form = dictOf(at(doc, catalogOf(doc), "AcroForm"));
  const held = [...(dictOf(at(doc, resolve(doc, form?.get("DR")), "Font")) ?? new Map<string, PdfValue>())];
  const names = fontNames(new Map(held.map(([k, v]) => [k, { doc, v }] as const)), taken);
  const now = (da: string): string => da.replace(SETS_FONT, (m, name: string) => (names.has(name) ? `/${names.get(name) ?? name}` : m));
  const da = daOf(doc, form?.get("DA"));
  const q = resolve(doc, form?.get("Q"));
  const own = { da: da === null ? null : now(da), q: q?.t === "num" ? q.v : 0 };
  const first = (taken.first ??= own);
  return {
    fonts: new Map(held.map(([k, v]) => [names.get(k) ?? k, v] as const)),
    instead(value, root) {
      const d = dictOf(value);
      const said = daOf(doc, d?.get("DA"));
      let out = value;
      if (said !== null && now(said) !== said) out = withKey(out, "DA", pdfStr(latin1Bytes(now(said))));
      if (root && said === null && own.da !== null && own.da !== first.da)
        out = withKey(out, "DA", pdfStr(latin1Bytes(own.da)));
      return root && own.q !== first.q && d?.has("Q") !== true ? withKey(out, "Q", pdfNum(own.q)) : out;
    },
  };
}
