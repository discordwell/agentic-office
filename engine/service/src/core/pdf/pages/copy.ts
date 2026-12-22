// One file's objects as a page list writes them into the result: each object a kept page reaches, with its references
// translated. The file the pages are written into keeps its object numbers; an attached file's objects take numbers
// above every number the result already uses. A reference to one of the file's pages reads as the result's page, or
// null when that page was taken out; a reference `cut` names reads as null, so no old page tree, bookmark or dropped
// field travels in by a side door.
import type { ObjRef } from "@agentic-office/types";
import {
  objRef,
  PDF_NULL,
  pdfRef,
  refParts,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";

/** One object as the result writes it. */
export interface Written {
  readonly num: number;
  readonly gen: number;
  readonly value: PdfValue;
}

/** The result's object numbers: each new object takes the next. */
export interface Numbers {
  next(): ObjRef;
}

export function numbersFrom(first: number): Numbers {
  let n = first;
  return { next: () => objRef(n++, 0) };
}

export interface CopyPlan {
  readonly doc: ObjectDoc;
  /** The file the pages are written into: its objects keep their numbers. */
  readonly own: boolean;
  /**
   * Every page of the file, to the result's page, or null when it was taken out; and any object that stands for one the
   * result has, as a note the file has already.
   */
  readonly pages: ReadonlyMap<ObjRef, ObjRef | null>;
  /** Objects that read as null in the result. */
  readonly cut: ReadonlySet<ObjRef>;
  /** An object written with another value than its own: a field with only its kept kids, a link made explicit. */
  readonly instead: (ref: ObjRef) => PdfValue | null;
  /** A dictionary's entries as the result has them: an action's with the names the fields have there. */
  readonly entries: (dict: PdfDict) => PdfDict;
}

export interface Copier {
  /** The result's reference of a source object, which is written with all it reaches; null where it reads as null. */
  ref(ref: ObjRef): ObjRef | null;
  /** The result's reference of a source object already written; null when nothing written so far reaches it. */
  held(ref: ObjRef): ObjRef | null;
  /** A source value with its references translated, the objects they name written. */
  value(value: PdfValue): PdfValue;
}

/** Copies into `out`, by object number, each object the translated values reach. */
export function copier(plan: CopyPlan, numbers: Numbers, out: Map<number, Written>): Copier {
  const mapped = new Map<ObjRef, ObjRef | null>();
  const queue: { readonly from: ObjRef; readonly to: ObjRef }[] = [];
  const ref = (from: ObjRef): ObjRef | null => {
    if (plan.pages.has(from)) return plan.pages.get(from) ?? null;
    if (plan.cut.has(from)) return null;
    const known = mapped.get(from);
    if (known !== undefined) return known;
    if (plan.doc.get(from) === null) {
      mapped.set(from, null);
      return null;
    }
    const to = plan.own ? from : numbers.next();
    mapped.set(from, to);
    queue.push({ from, to });
    return to;
  };
  const translate = (v: PdfValue, depth: number): PdfValue => {
    if (depth > 100) throw new Error("objects nested past 100 levels");
    switch (v.t) {
      case "ref": {
        const to = ref(v.v);
        return to === null ? PDF_NULL : pdfRef(to);
      }
      case "array":
        return { t: "array", v: v.v.map((x) => translate(x, depth + 1)) };
      case "dict":
        return { t: "dict", v: dictTranslated(plan.entries(v.v), depth) };
      case "stream":
        return { t: "stream", v: { dict: dictTranslated(v.v.dict, depth), raw: v.v.raw } };
      default:
        return v;
    }
  };
  const dictTranslated = (d: PdfDict, depth: number): PdfDict =>
    new Map([...d].map(([k, x]) => [k, translate(x, depth + 1)] as const));
  const drain = (): void => {
    for (let job = queue.shift(); job !== undefined; job = queue.shift()) {
      const value = plan.instead(job.from) ?? plan.doc.get(job.from) ?? PDF_NULL;
      const { num, gen } = refParts(job.to);
      out.set(num, { num, gen, value: translate(value, 0) });
    }
  };
  return {
    ref(from) {
      const to = ref(from);
      drain();
      return to;
    },
    held: (from) => mapped.get(from) ?? null,
    value(v) {
      const t = translate(v, 0);
      drain();
      return t;
    },
  };
}
