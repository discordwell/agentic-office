// What is known of a PDF as a whole: who signed it and what that leaves a person to do, its links and headings, the files
// and scripts in it.
import type { LinkTarget, OutlineItem, SignatureKind } from "@agentic-office/contracts";
import { catalogOf, readLinks, textAt } from "@agentic-office/service/core/pdf/read";
import { boxOf, markName, unwritten } from "./lines.ts";
import type { Read } from "./open.ts";
import type { PdfFacts, PdfHeading, PdfSignature, PdfTarget } from "./types.ts";

const SIGNATURES: Readonly<Record<SignatureKind, PdfSignature["kind"]>> = {
  approval: "signature",
  certification: "certification",
  doc_timestamp: "timestamp",
  usage_rights: "rights",
};
const UNSEEN = { white_text: "white", invisible_text: "invisible", text_outside_crop: "outside" } as const;
const INTACT = { intact: true, broken: false, not_checked: null } as const;

export function factsOf(read: Read, pages?: ReadonlySet<number>): PdfFacts {
  const { doc, model } = read;
  const pageOf = new Map(model.pages.map((p, i) => [p.key, i + 1] as const));
  const target = (t: LinkTarget): PdfTarget => ("page" in t ? { page: pageOf.get(t.page) ?? 1, y: t.top } : t);
  const heading = (i: OutlineItem): PdfHeading => ({ title: i.title, to: i.target === null ? null : target(i.target), under: i.children.map(heading) });
  const fixed = unwritten(read);
  const may = model.rights.byFamily;
  const marks = new Map(model.notes.map((n) => [n.anchor, markName(n.ref)] as const));
  const { document, formats, calculations, other } = model.scripts;
  return {
    title: model.meta.title,
    author: model.meta.author,
    language: textAt(doc, catalogOf(doc), "Lang") || null,
    signatures: model.signatures.map((s) => ({
      field: s.field,
      kind: SIGNATURES[s.kind],
      by: s.signer,
      date: s.when,
      reason: s.reason,
      intact: INTACT[s.digest],
      addedSince: !(s.covers.whole && s.covers.revision === s.covers.of),
    })),
    may: {
      fill: fixed === null && may.fill.ok,
      mark: fixed === null && may.annotate.ok,
      words: fixed === null && may.text.ok,
      pages: fixed === null && may.pages.ok,
    },
    locked: read.unlocked || model.encryption !== null,
    fixed,
    scripts: document + formats + calculations + other,
    attached: model.attachments.map((a) => ({
      name: a.name,
      bytes: a.bytes,
      type: a.mime,
      mark: a.where === "document" ? null : (marks.get(a.where.note) ?? null),
    })),
    links: readLinks(doc, model)
      .filter((l) => pages?.has(l.page) ?? true)
      .map((l) => ({ page: l.page + 1, box: boxOf(l.rect), words: l.words, to: target(l.to) })),
    outline: model.outline.map(heading),
    unseen: model.pages.flatMap((p, i) => p.unseen.map((u) => ({ page: i + 1, words: u.text, why: UNSEEN[u.fact] }))),
    earlier: Math.max(0, model.revisions.length - 1),
  };
}
