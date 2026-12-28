// A PDF write's receipt: core/pdf/fill's facts of the batch, then what this session measured beside them: the
// bookmarks and the metadata proven unchanged when no object the update writes is theirs, a total named only when
// this call changed it, and both readers' read-back from the effect guard. Nothing is printed that the core did
// not measure.
import type {
  AppliedEnvelope,
  FieldModel,
  PdfApplied,
  PdfNote,
  PdfSurfaceFact,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import type { AnchorMap, ObjRef, PdfAnchorEntry } from "@agentic-office/types";
import type { FillApplied } from "../../core/pdf/fill/index.ts";
import type { NoteStep } from "../../core/pdf/notes/index.ts";
import { keyOf, refOf, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { shownValue } from "../../core/pdf/projection/index.ts";
import { catalogOf, type PdfModel } from "../../core/pdf/read/index.ts";
import type { PdfDraft, WriteFacts } from "./types.ts";

type ReadBack = PdfApplied["readBack"];

/** The bookmarks' and the metadata's objects: each outline item, the outline root, /Info and the XMP stream. */
function partRefs(doc: ObjectDoc, anchors: AnchorMap<PdfAnchorEntry>) {
  const catalog = catalogOf(doc);
  const bookmarks = anchors.entries.flatMap((e) =>
    e.kind === "bookmark" && e.ref !== null ? [e.ref] : [],
  );
  const root = refOf(keyOf(catalog, "Outlines"));
  const meta = [refOf(keyOf(doc.trailer, "Info")), refOf(keyOf(catalog, "Metadata"))];
  return {
    bookmarks: root === null ? bookmarks : [...bookmarks, root],
    metadata: meta.filter((r): r is ObjRef => r !== null),
  };
}

/** The fill's surfaces, then the bookmarks and the metadata, each proven by no write touching its objects. */
function surfacesOf(start: PdfDraft, applied: FillApplied): PdfSurfaceFact[] {
  const touched = new Set(applied.built.changes.flatMap((c) => (c.ref === "new" ? [] : [c.ref])));
  const parts = partRefs(start.doc, start.anchors);
  const fact = (named: "bookmarks" | "metadata", refs: readonly ObjRef[]): PdfSurfaceFact[] => {
    if (refs.length === 0) return [];
    const surface = { named, count: null };
    return refs.some((r) => touched.has(r))
      ? [{ surface, state: "not_proven" }]
      : [{ surface, state: "proven_unchanged", proof: "bytes_equal" }];
  };
  return [
    ...applied.facts.surfaces,
    ...fact("bookmarks", start.model.outline.length === 0 ? [] : parts.bookmarks),
    ...fact("metadata", parts.metadata),
  ];
}

/** A total this call changed, its before as the draft the call was sent to showed it. */
function computedOf(
  prev: PdfModel,
  applied: FillApplied,
  view: PdfViewSwitches,
): PdfApplied["computed"] {
  const was = new Map((prev.form?.fields ?? []).map((f) => [f.anchor, f]));
  return applied.facts.computed.flatMap((c) => {
    const f = was.get(c.anchor);
    const before = f === undefined ? c.before : shownValue(f, prev, view);
    return before === c.after ? [] : [{ ...c, before }];
  });
}

/** A script's field reads the batch's fields first, in the order sent, then the totals computed from them. */
function notComputedOf(applied: FillApplied): PdfApplied["notComputed"] {
  const order = [
    ...applied.plan.items.map((p) => p.field.anchor as string),
    ...applied.plan.computed.map((c) => c.field.anchor as string),
  ];
  const at = (a: string): number => (order.includes(a) ? order.indexOf(a) : order.length);
  return applied.facts.notComputed.map((n) => ({
    ...n,
    reads: [...n.reads].sort((x, y) => at(x) - at(y)),
  }));
}

/** A value as the form view shows it, with the cells a comb draws it in or the lines a multiline field holds. */
function shownAs(f: FieldModel, model: PdfModel, view: PdfViewSwitches): string {
  const shown = shownValue(f, model, view);
  const text = f.value.v === "text" ? f.value.text : "";
  if (f.flags.comb && f.maxLen !== null && text !== "") return `${shown}, in ${f.maxLen} boxes`;
  const lines = text.split(/\r\n|\r|\n/u).length;
  return lines > 1 ? `${shown} (${lines} lines)` : shown;
}

/**
 * Each field's before and after as a read shows it: before in the draft the call was sent to, after in the reopened
 * draft the readers checked, so the receipt and the next read never name one value two ways.
 */
export function shownFields(
  prev: PdfModel,
  now: PdfModel,
  fields: PdfApplied["fields"],
  view: PdfViewSwitches,
): PdfApplied["fields"] {
  const was = new Map((prev.form?.fields ?? []).map((f) => [f.anchor, f]));
  const is = new Map((now.form?.fields ?? []).map((f) => [f.anchor, f]));
  return fields.map((x) => {
    const old = was.get(x.anchor);
    const f = is.get(x.anchor);
    return {
      ...x,
      before: old === undefined ? x.before : shownValue(old, prev, view),
      after: f === undefined ? x.after : shownAs(f, now, view),
    };
  });
}

export const pageOf = (m: PdfModel, f: FieldModel): number =>
  Math.max(1, m.pages.findIndex((p) => p.key === f.widgets[0]?.page) + 1);

/** Each field a fill wrote with a named one because they share its XFA node, as the reopened draft shows it. */
export function sharedFields(
  now: PdfModel,
  fields: PdfApplied["fields"],
  view: PdfViewSwitches,
): PdfApplied["shared"] {
  const is = new Map((now.form?.fields ?? []).map((f) => [f.anchor, f]));
  return fields.flatMap((x) =>
    x.xfaShared.flatMap((anchor) => {
      const f = is.get(anchor);
      if (f === undefined) return [];
      const label = view.view === "plain" ? null : f.label.text;
      const after = shownAs(f, now, view);
      const page = pageOf(now, f);
      return [
        {
          anchor,
          label,
          fullName: f.fullName,
          page,
          after,
          readOnly: f.flags.readOnly,
          of: x.anchor,
        },
      ];
    }),
  );
}

/** The facts the receipt of this batch prints, from the fill and the draft it was sent at. */
export function writeFacts(
  start: PdfDraft,
  applied: FillApplied,
  view: PdfViewSwitches,
  sent: readonly NoteStep[],
  history: Pick<PdfApplied, "withdrawn" | "replaced" | "folded" | "write"> = {
    withdrawn: null,
    replaced: [],
    folded: false,
    write: "appended",
  },
): WriteFacts {
  // A file written whole holds no byte of its earlier self: what it keeps unchanged is proven by reading each object
  // back equal (core/pdf/notes/history.ts), not by its bytes.
  const surfaces = surfacesOf(start, applied).map((s) =>
    history.write === "compacted" && s.state === "proven_unchanged"
      ? { ...s, proof: "values_equal" as const }
      : s,
  );
  const target = (n: NoteStep["note"]): string => {
    if (n.op === "reply") return n.to;
    if (n.op === "stamp" || n.op === "unstamp") return `pages ${n.stamp.pages.join(",")}`;
    if (n.op === "answer" || n.op === "lay" || n.op === "put_back") return `page ${n.page}`;
    return n.op !== "note" ? n.note : "field" in n.on ? n.on.field : `page ${n.on.page}`;
  };
  return {
    asked: [
      ...applied.plan.items.map((p) => ({
        op: p.step.op,
        kind: "fill" as const,
        target: p.field.anchor as string,
      })),
      ...sent.map((s) => ({ op: s.op, kind: s.note.op, target: target(s.note) })),
    ].sort((a, b) => a.op - b.op),
    sentNotes: sent,
    noted: applied.noted,
    moved: applied.moved,
    stamped: applied.stamped,
    answered: applied.answered,
    fill: {
      ...applied.facts,
      ...history,
      // No prefix of the file is kept when it is written whole.
      written: history.write === "compacted" ? null : applied.facts.written,
      computed: computedOf(start.model, applied, view),
      notComputed: notComputedOf(applied),
      surfaces,
    },
    notes: applied.notes,
  };
}

export function pdfApplied(
  facts: Pick<WriteFacts, "asked" | "fill" | "pages">,
  shared: PdfApplied["shared"],
  readBack: ReadBack,
  envelope: AppliedEnvelope<PdfNote>,
  annotations: PdfApplied["annotations"] = [],
  stamps: PdfApplied["stamps"] = [],
  answers: PdfApplied["answers"] = [],
): PdfApplied {
  return {
    ...envelope,
    format: "pdf",
    mode: "direct",
    asked: facts.asked,
    ...facts.fill,
    shared,
    annotations,
    stamps,
    answers,
    pages: facts.pages ?? null,
    marks: [],
    marksElsewhere: [],
    readBack,
  };
}
