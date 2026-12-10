// Notes written on pages a test draws, as an update writes them: the page read through the fake engine, pdf.annotate's
// items resolved on it, and each added note's /Rect, /Name and text size read back from the objects. Test code only.
import type { PdfAnnotateItem } from "@agentic-office/contracts";
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import type { OpId, PdfOp, Rect } from "@agentic-office/types";
import { arrayOf, dictOf, openObjects, type ObjectDoc } from "../../objects/index.ts";
import { buildPdf, streamBody } from "../../objects/testing/build.ts";
import { readPdf, textString, type PdfModel } from "../../read/index.ts";
import { fakeEngineDoc, type FakePage } from "../../read/testing/engine.ts";
import { countingAnchors, noForm } from "../../read/testing/index.ts";
import { resolveNotes } from "../resolve.ts";
import { buildNotes, type NotesBuilt } from "../write.ts";

export const H = 792;

/** One Letter page that draws what `drawn` gives it. */
export async function onePage(drawn: FakePage): Promise<{ doc: ObjectDoc; model: PdfModel }> {
  const r = await openObjects(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
        {
          num: 3,
          body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 ${H}] /Contents 4 0 R >>`,
        },
        { num: 4, body: streamBody("", "") },
      ],
      "/Root 1 0 R",
    ),
  );
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  const model = await readPdf(
    { doc: r.doc, engine: fakeEngineDoc([drawn]) },
    { anchors: countingAnchors(), form: noForm },
  );
  return { doc: r.doc, model };
}

/** A note as written: its box in display space, its icon's name, and a printed note's text size. */
export interface Written {
  readonly rect: Rect;
  readonly name: string | null;
  readonly size: number | null;
}

/** The items' notes written on the page, by their op from 1, with what the update says of each one's place. */
export function written(
  doc: ObjectDoc,
  model: PdfModel,
  items: readonly PdfAnnotateItem[],
): { notes: Map<number, Written>; added: NotesBuilt["added"] } {
  const r = resolveNotes(model, model, { base: 0, items }, FB_VIEW);
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  const by = { author: "", date: "2026-12-01T00:00:00.000Z" };
  const steps = r.ops.map((note: PdfOp, i) => ({ op: (i + 1) as OpId, note, by })) as never;
  const built = buildNotes(doc, model, steps, 0);
  if (typeof built === "string" || "unplaced" in built) throw new Error(JSON.stringify(built));
  const notes = new Map<number, Written>();
  for (const c of built.changes) {
    const one = writtenOne(dictOf(c.value));
    if (one !== null) notes.set(one.op, one.note);
  }
  return { notes, added: built.added };
}

/** An annotation of the update as written, by its op; null for an object that is no note. */
function writtenOne(d: ReturnType<typeof dictOf>): { op: number; note: Written } | null {
  const str = (key: string): string | null => {
    const v = d?.get(key);
    return v?.t === "str" ? textString(v.v) : null;
  };
  const op = /-op(\d+)/u.exec(str("NM") ?? "")?.[1];
  if (op === undefined) return null;
  const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = (arrayOf(d?.get("Rect")) ?? []).map((v) =>
    v.t === "num" ? v.v : 0,
  );
  const name = d?.get("Name");
  const size = /([\d.]+) Tf/u.exec(str("DA") ?? "")?.[1];
  const note = {
    rect: { x0, top: H - y1, x1, bottom: H - y0 },
    name: name?.t === "name" ? name.v : null,
    size: size === undefined ? null : Number(size),
  };
  return { op: Number(op), note };
}

export const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;
