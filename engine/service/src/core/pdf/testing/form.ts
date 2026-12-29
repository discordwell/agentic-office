// A form of one page in memory for the tests of core/pdf: its boxes by their full names, what the page prints beside
// them, the form as it is read, and values written into it. Places are given from the page's top left corner.
import type { EngineDoc, FieldModel, PdfFillInput, PdfViewSwitches } from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { fillPdf, type FillApplied } from "../fill/apply.ts";
import { resolveFill } from "../fill/resolve.ts";
import type { FillRefused } from "../fill/types.ts";
import { readForm } from "../form/index.ts";
import { openObjects, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, type FakePage } from "../read/testing/engine.ts";
import { countingAnchors } from "../read/testing/index.ts";

type Place = readonly [left: number, top: number, right: number, bottom: number];
export interface Box {
  /** Its full name, the names of the fields it is in before it. */
  readonly name: string;
  /** None for a field of several buttons. */
  readonly at?: Place;
  /** Its own keys; those of a text field where none are given. */
  readonly keys?: string;
  /** The buttons of one field, each with the name of its state when it is on. */
  readonly buttons?: readonly (readonly [at: Place, state: string])[];
  /** What it holds, as another reader of the form gives it. */
  readonly held?: string;
}
interface Made extends FakePage {
  readonly boxes: readonly Box[];
  /** More keys of the form, of the catalog and of the page, and more objects, numbered from 50 to 99. */
  readonly form?: string;
  readonly catalog?: string;
  readonly more?: readonly BuildObject[];
  readonly engine?: (engine: EngineDoc) => EngineDoc;
}

export const FB: PdfViewSwitches = { view: "fb", images: "on_request" };
const placed = ([x0, top, x1, bottom]: Place): string => `/Subtype /Widget /P 3 0 R /Rect [${x0} ${792 - bottom} ${x1} ${792 - top}]`;

export async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const o = await openObjects(bytes);
  if (!o.ok) throw new Error(JSON.stringify(o.refusal));
  return o.doc;
}

/** The file as it is read, and what a test asks of its fields by their names. */
interface Form {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  readonly field: (name: string) => FieldModel;
  /** The values written in one call: what was built and what is told of it, or the refusal; `filled` takes no refusal. */
  readonly fill: (values: Readonly<Record<string, string | string[]>>) => FillApplied | FillRefused;
  readonly filled: (values: Readonly<Record<string, string | string[]>>) => FillApplied;
  readonly label: (name: string) => string | null;
  readonly labels: () => (string | null)[];
}

export async function formOf({ boxes, form = "", catalog = "", more = [], engine = (e) => e, ...page }: Made): Promise<Form> {
  const nodes = new Map<string, { readonly num: number; readonly kids: number[]; body: string }>();
  const widgets: number[] = [];
  const roots: number[] = [];
  let next = 100;
  const add = (path: string, body: string): number => {
    const known = nodes.get(path);
    if (known !== undefined) return known.num;
    nodes.set(path, { num: next, kids: [], body });
    return next++;
  };
  for (const b of boxes) {
    const names = b.name.split(/(?<!\\)\./u);
    names.forEach((name, i) => {
      const path = names.slice(0, i + 1).join(".");
      if (nodes.has(path)) return;
      const up = nodes.get(names.slice(0, i).join("."));
      const own = i < names.length - 1 ? "" : `${b.keys ?? "/FT /Tx"} ${b.at === undefined ? "" : placed(b.at)}`;
      const num = add(path, `/T (${name.replaceAll("\\", "\\\\")}) ${up === undefined ? "" : `/Parent ${up.num} 0 R`} ${own}`);
      (up?.kids ?? roots).push(num);
      if (i === names.length - 1 && b.at !== undefined) widgets.push(num);
      for (const [at, state] of i === names.length - 1 ? (b.buttons ?? []) : []) {
        const kid = add(`${path}#${state}`, `/Parent ${num} 0 R /AS /Off /AP << /N << /${state} 8 0 R /Off 8 0 R >> >> ${placed(at)}`);
        nodes.get(path)?.kids.push(kid);
        widgets.push(kid);
      }
    });
  }
  const refs = (nums: readonly number[]): string => nums.map((n) => `${n} 0 R`).join(" ");
  const doc = await opened(
    buildPdf(
      [
        { num: 1, body: `<< /Type /Catalog /Pages 2 0 R ${catalog} /AcroForm << /Fields [${refs(roots)}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 7 0 R >> >> ${form} >> >>` },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
        { num: 3, body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [${refs(widgets)}] >>` },
        { num: 4, body: streamBody("", "") },
        { num: 7, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
        { num: 8, body: streamBody("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "") },
        ...more,
        ...[...nodes.values()].map((n) => ({ num: n.num, body: `<< ${n.body} ${n.kids.length === 0 ? "" : `/Kids [${refs(n.kids)}]`} >>` })),
      ],
      "/Root 1 0 R",
    ),
  );
  const read = boxes.map(({ name, keys = "", buttons, held }) => {
    const kind = keys.includes("/Btn") ? "checkbox" : !keys.includes("/Ch") ? "text" : (Number(/\/Ff (\d+)/u.exec(keys)?.[1] ?? 0) & 131072) === 0 ? "list" : "combo";
    return { fullName: name, kind, value: held ?? (kind === "checkbox" ? "Off" : ""), widgets: buttons?.length ?? 1 };
  });
  const model: PdfModel = await readPdf({ doc, engine: engine(fakeEngineDoc([page], read)) }, { anchors: countingAnchors(), form: readForm });
  const field: Form["field"] = (name) => {
    const f = model.form?.fields.find((x) => x.fullName === name);
    if (f === undefined) throw new Error(`no field ${name}`);
    return f;
  };
  const fill: Form["fill"] = (values) => {
    const input: PdfFillInput = { base: 0, fields: Object.entries(values).map(([n, value]) => ({ field: field(n).anchor, value })) };
    const asked = resolveFill(model, input, { view: FB, targets: "anchor" });
    if (!asked.ok) return asked;
    const ops = asked.ops.map((op, i) => ({ op: (i + 1) as OpId, fill: op }));
    const pdfium = new Map(read.map((r) => [r.fullName, r.value]));
    return fillPdf({ base: { doc, model }, view: FB, call: { base: 0 as DraftRev, input: { ...input } }, pdfium }, [], ops);
  };
  const filled: Form["filled"] = (values) => {
    const out = fill(values);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    return out;
  };
  return { doc, model, field, fill, filled, label: (name) => field(name).label.text, labels: () => (model.form?.fields ?? []).map((f) => f.label.text) };
}
