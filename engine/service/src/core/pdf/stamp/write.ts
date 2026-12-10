// The stamps a turn prints and takes out, as objects. A page a stamp goes on draws a stream holding "q" first and a
// stream after its own content: "Q", so the stamp is drawn as the page began, then each stamp as a section marked
// `/Artifact <</Type /Pagination ...>> BDC ... EMC`, as a header and footer tool writes one, its text in Helvetica,
// which every viewer has. A stamp taken out leaves the page drawing a copy of the stream that held it without its
// section. Only the page's /Contents and /Resources change, written as direct values; no stream of the base is
// written again, since another page may draw it.
import { zlibSync } from "fflate";
import { stampTexts, type StampFault } from "@agentic-office/contracts";
import type { ObjRef, OpId, PageKey, Rect, StampSpec } from "@agentic-office/types";
import { num, stringOf } from "../fill/appearance.ts";
import {
  arrayOf,
  dictOf,
  nameOf,
  newRef,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStream,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import {
  at,
  pageTree,
  resolve,
  type PageModel,
  type PageStamp,
  type PdfModel,
} from "../read/index.ts";
import type { NoteStep } from "../notes/marks.ts";
import { printedFont } from "../notes/printed.ts";
import { userBox, userPoint } from "../notes/space.ts";
import { insetOf, placeStamp, type StampPlaced } from "./place.ts";
import { partsOf } from "./read.ts";

/** A stamp op of the turn as built: its pages, its first and last text, and, added, where it went. */
export interface StampBuilt {
  readonly op: OpId;
  readonly change: "added" | "removed";
  readonly stamp: StampSpec;
  readonly pages: readonly number[];
  readonly first: string;
  readonly last: string;
  readonly inset: number;
  readonly faults: readonly StampFault[];
}

const FONT = "AOHelv";
const HELVETICA: PdfValue = pdfDict([
  ["Type", pdfName("Font")],
  ["Subtype", pdfName("Type1")],
  ["BaseFont", pdfName("Helvetica")],
  ["Encoding", pdfName("WinAnsiEncoding")],
]);

type StampStep = NoteStep & {
  readonly note: { readonly op: "stamp" | "unstamp"; readonly stamp: StampSpec };
};
const isStamp = (s: NoteStep): s is StampStep => s.note.op === "stamp" || s.note.op === "unstamp";

/** The stamps an unstamp takes out, one a page, as the base holds them; or why one is not there. */
function taken(model: PdfModel, s: StampSpec, gone: ReadonlySet<PageStamp>): PageStamp[] | string {
  const texts = stampTexts(s.text, s.numbered, s.pages.length);
  const out: PageStamp[] = [];
  for (const [k, key] of s.pages.entries()) {
    const page = model.pages.find((p) => p.key === key);
    const hit = page?.stamps.find(
      (x) => x.at === s.at && x.text === texts[k] && x.in !== null && !gone.has(x),
    );
    if (hit === undefined)
      return `no stamp "${texts[k] ?? ""}" at the ${s.at} of page ${key} to take out`;
    out.push(hit);
  }
  return out;
}

/** The page's content streams as its /Contents lists them. */
function contentsOf(doc: ObjectDoc, value: PdfValue): PdfValue[] {
  const c = dictOf(value)?.get("Contents") ?? null;
  const v = c?.t === "ref" ? resolve(doc, c) : c;
  if (c?.t === "ref" && v?.t === "stream") return [c];
  return [...(arrayOf(v) ?? [])];
}

/** A stream's data with the byte ranges cut out. */
function cut(
  data: Uint8Array,
  ranges: readonly { readonly from: number; readonly to: number }[],
): Uint8Array {
  const parts: Uint8Array[] = [];
  let k = 0;
  for (const r of [...ranges].sort((a, b) => a.from - b.from)) {
    parts.push(data.subarray(k, r.from));
    k = Math.max(k, r.to);
  }
  parts.push(data.subarray(k));
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at0 = 0;
  for (const p of parts) {
    out.set(p, at0);
    at0 += p.length;
  }
  return out;
}

/** One placed stamp's section: its text set on its baseline in the page's user space, whatever the page's turn. */
function section(
  page: PageModel,
  p: StampPlaced,
  at: StampSpec["at"],
  size: number,
  font: string,
  codes: string,
): string {
  const [ox, oy] = userPoint(page, p.box.x0, p.box.top + p.base);
  const [rx, ry] = userPoint(page, p.box.x0 + 1, p.box.top + p.base);
  const [ux, uy] = userPoint(page, p.box.x0, p.box.top + p.base - 1);
  const { row, col } = partsOf(at);
  const attached = [
    row === "top" ? "/Top" : row === "bottom" ? "/Bottom" : "",
    col === "left" ? "/Left" : col === "right" ? "/Right" : "",
  ].filter((x) => x !== "");
  const subtype = row === "top" ? " /Subtype /Header" : row === "bottom" ? " /Subtype /Footer" : "";
  const bbox = userBox(page, p.box).map(num).join(" ");
  const tm = [rx - ox, ry - oy, ux - ox, uy - oy, ox, oy].map(num).join(" ");
  return [
    `/Artifact <</Type /Pagination${subtype}${attached.length === 0 ? "" : ` /Attached [${attached.join(" ")}]`} /BBox [${bbox}]>> BDC`,
    `BT /${font} ${num(size)} Tf 0 g ${tm} Tm ${codes} Tj ET`,
    "EMC",
  ].join("\n");
}

/** The name the page's resources give our Helvetica, and the resources with it; null resources when they hold it. */
function fontIn(
  doc: ObjectDoc,
  resources: PdfValue | null,
  font: ObjRef,
): { name: string; resources: PdfValue | null } {
  const fonts = dictOf(at(doc, resources, "Font"));
  for (let k = 0; k < 100; k++) {
    const name = k === 0 ? FONT : `${FONT}${k}`;
    const had = fonts?.get(name);
    if (had !== undefined && nameOf(at(doc, had, "BaseFont")) === "Helvetica")
      return { name, resources: null };
    if (had !== undefined) continue;
    const own = [...(dictOf(resolve(doc, resources))?.entries() ?? [])].filter(
      ([key]) => key !== "Font",
    );
    const withFont = pdfDict([...(fonts?.entries() ?? []), [name, pdfRef(font)]]);
    return { name, resources: pdfDict([...own, ["Font", withFont]]) };
  }
  throw new Error("no free font name in the page's resources");
}

/** A stamp placed on a page, with its text as the string it shows. */
interface Added {
  readonly placed: StampPlaced;
  readonly spec: StampSpec;
  readonly codes: string;
}

export interface StampsBuilt {
  readonly changes: ObjectChange[];
  readonly stamped: readonly StampBuilt[];
}

/**
 * The turn's stamps on its base, the first of their new objects being the `k`th new object of the update, over the
 * notes' `changes`: a page whose /Annots the notes write takes the stamp's keys in the same change.
 */
export function buildStamps(
  doc: ObjectDoc,
  model: PdfModel,
  steps: readonly NoteStep[],
  k: number,
  changes: readonly ObjectChange[],
): StampsBuilt | string {
  const ours = steps.filter(isStamp);
  if (ours.length === 0) return { changes: [...changes], stamped: [] };
  const pageNo = (key: PageKey): number => model.pages.findIndex((p) => p.key === key) + 1;
  const gone = new Set<PageStamp>();
  const stamped: StampBuilt[] = [];
  for (const s of ours.filter((x) => x.note.op === "unstamp")) {
    const hits = taken(model, s.note.stamp, gone);
    if (typeof hits === "string") return hits;
    for (const h of hits) gone.add(h);
    const texts = stampTexts(s.note.stamp.text, s.note.stamp.numbered, s.note.stamp.pages.length);
    stamped.push({
      op: s.op,
      change: "removed",
      stamp: s.note.stamp,
      pages: s.note.stamp.pages.map(pageNo),
      first: texts[0] ?? "",
      last: texts.at(-1) ?? "",
      inset: 0,
      faults: [],
    });
  }
  const goneOn = new Map<PageKey, Rect[]>();
  for (const page of model.pages)
    goneOn.set(
      page.key,
      page.stamps.filter((x) => gone.has(x)).map((x) => x.rect),
    );
  const held = new Map<PageKey, Rect[]>();
  const added = new Map<PageKey, Added[]>();
  const font = printedFont(doc);
  for (const s of ours.filter((x) => x.note.op === "stamp")) {
    const spec = s.note.stamp;
    const texts = stampTexts(spec.text, spec.numbered, spec.pages.length);
    const placed = placeStamp(
      model,
      doc,
      { pages: spec.pages, texts, at: spec.at, size: spec.size },
      goneOn,
      held,
    );
    for (const p of placed) {
      held.set(p.page.key, [...(held.get(p.page.key) ?? []), p.box]);
      const codes = stringOf(font, font.encode(p.text).codes);
      added.set(p.page.key, [...(added.get(p.page.key) ?? []), { placed: p, spec, codes }]);
    }
    const faults = placed.flatMap((p) =>
      p.fault === null ? [] : [{ page: pageNo(p.page.key), ...p.fault }],
    );
    stamped.push({
      op: s.op,
      change: "added",
      stamp: spec,
      pages: spec.pages.map(pageNo),
      first: texts[0] ?? "",
      last: texts.at(-1) ?? "",
      inset: Math.max(0, insetOf(placed, spec.at)),
      faults,
    });
  }
  return { changes: written(doc, model, { k, changes, gone, added }), stamped };
}

interface Plan {
  readonly k: number;
  readonly changes: readonly ObjectChange[];
  readonly gone: ReadonlySet<PageStamp>;
  readonly added: ReadonlyMap<PageKey, readonly Added[]>;
}

/** The objects: our font and "q" stream once, then each page's streams and the page itself. */
function written(doc: ObjectDoc, model: PdfModel, p: Plan): ObjectChange[] {
  const out = [...p.changes];
  const fresh: ObjectChange[] = [];
  const next = (value: PdfValue): ObjRef => {
    fresh.push({ ref: "new", value, why: "stamp" });
    return newRef(doc, p.k + out.filter((c) => c.ref === "new").length + fresh.length - 1);
  };
  const adds = p.added.size > 0;
  const font = adds ? next(HELVETICA) : null;
  const opening = adds ? next(pdfStream([], latin1Bytes("q\n"))) : null;
  const nodes = new Map(pageTree(doc).map((n) => [n.ref, n]));
  for (const page of model.pages) {
    const sections = p.added.get(page.key) ?? [];
    const cuts = page.stamps.filter((s) => p.gone.has(s));
    if (sections.length === 0 && cuts.length === 0) continue;
    const k = out.findIndex((c) => c.ref === page.ref);
    const value = out[k]?.value ?? doc.get(page.ref);
    if (value === null) continue;
    let contents = contentsOf(doc, value);
    for (const stream of new Set(cuts.flatMap((s) => (s.in === null ? [] : [s.in.stream])))) {
      const data = doc.decoded(stream);
      if (!(data instanceof Uint8Array)) continue;
      const ranges = cuts.flatMap((s) => (s.in?.stream === stream ? [s.in] : []));
      const copy = next(
        pdfStream([["Filter", pdfName("FlateDecode")]], zlibSync(cut(data, ranges))),
      );
      contents = contents.map((c) => (c.t === "ref" && c.v === stream ? pdfRef(copy) : c));
    }
    let now = value;
    if (sections.length > 0 && font !== null && opening !== null) {
      const res = fontIn(doc, nodes.get(page.ref)?.resources ?? null, font);
      const body = [
        "Q",
        ...sections.map((a) => section(page, a.placed, a.spec.at, a.spec.size, res.name, a.codes)),
        "",
      ].join("\n");
      contents = [pdfRef(opening), ...contents, pdfRef(next(pdfStream([], latin1Bytes(body))))];
      if (res.resources !== null) now = withKey(now, "Resources", res.resources);
    }
    const change: ObjectChange = {
      ref: page.ref,
      value: withKey(now, "Contents", pdfArray(contents)),
      why: "stamp",
    };
    if (k >= 0) out[k] = change;
    else out.push(change);
  }
  return [...out, ...fresh];
}
