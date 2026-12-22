// The facts header's value: sizes, text kinds by page, each signature with what it allows and forbids in a
// person's words, the form with its second layer, and the document's other parts. The view prints these first
// because they decide what any write may do.
import {
  OP_FAMILIES,
  type OpFamily,
  type PdfFacts,
  type PersonChangeNote,
  type SignatureModel,
} from "@agentic-office/contracts";
import type { DraftRev, FileId } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";
import { permitOf } from "../sig/index.ts";
import { alsoItems } from "./also.ts";
import { kindOf } from "./fields.ts";
import { spansText } from "./spans.ts";

export interface FactsContext {
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  readonly changedSinceBase: readonly PersonChangeNote[];
}

/** The commonest size, then "; pages 7 and 8 Letter landscape" for each other size, in page order. */
function sizesOf(m: PdfModel): string {
  const by = new Map<string, number[]>();
  m.pages.forEach((p, i) => by.set(p.size, [...(by.get(p.size) ?? []), i + 1]));
  const sorted = [...by].sort(
    (a, b) => b[1].length - a[1].length || (a[1][0] ?? 0) - (b[1][0] ?? 0),
  );
  const [main, ...rest] = sorted;
  const others = rest.map(([size, pages]) => {
    const items = pages.map(String);
    const list =
      items.length < 2 ? items[0] : `${items.slice(0, -1).join(", ")} and ${items.at(-1)}`;
    return `; ${items.length === 1 ? "page" : "pages"} ${list} ${size}`;
  });
  return `${main?.[0] ?? "no pages"}${others.join("")}`;
}

const TEXT_ORDER = ["real", "mixed", "ocr_layer", "scanned", "none", "blank"] as const;

function textOf(m: PdfModel): PdfFacts["text"] {
  return TEXT_ORDER.flatMap((kind) => {
    const pages = m.pages.flatMap((p, i) => ((p.blank ? "blank" : p.text) === kind ? [i + 1] : []));
    return pages.length === 0 ? [] : [{ kind, pages: spansText(pages) }];
  });
}

const KIND_WORDS = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights",
} as const;
const FAMILY_WORDS: Readonly<Record<Exclude<OpFamily, "redact">, string>> = {
  fill: "filling fields",
  annotate: "notes and highlights",
  pages: "page changes",
  text: "text changes",
};
const DIGEST_WORDS = {
  intact: "digest intact (trust is not checked here)",
  broken: "digest broken: the signed bytes changed",
  not_checked:
    "digest not checked: its algorithm is not one this tool reads (trust is not checked here)",
} as const;

function coversText(s: SignatureModel): string {
  const { revision, of, whole } = s.covers;
  if (!whole) return `covers part of revision ${revision} of ${of}`;
  return revision === of
    ? `covers revision ${revision} of ${of}, the whole file`
    : `covers revision ${revision} of ${of}; the later revisions were added after it`;
}

/** Whether the signature lets the file be signed again: a certification at P 2 or 3, an approval, rights to sign. */
function allowsSigning(s: SignatureModel): boolean {
  if (s.kind === "certification") return (s.docMdp ?? 2) >= 2;
  if (s.kind === "usage_rights") return (s.usage?.signature.length ?? 0) > 0;
  return true;
}

function signatureFacts(s: SignatureModel): PdfFacts["signatures"][number] {
  const signer = s.signer === null ? "an unnamed signer" : `"${s.signer}"`;
  const when = s.when === null ? "" : `, ${s.when.slice(0, 10)}`;
  const families = OP_FAMILIES.filter((f): f is Exclude<OpFamily, "redact"> => f !== "redact");
  const allows = families.filter((f) => permitOf(s, f).ok).map((f) => FAMILY_WORDS[f]);
  const locked = s.lock === null ? [] : [`not the fields its lock names (${s.lock.fields.length})`];
  return {
    line: `${KIND_WORDS[s.kind]} by ${signer}${when} · ${coversText(s)} · ${DIGEST_WORDS[s.digest]}`,
    allows: [...allows, ...(allowsSigning(s) ? ["signing"] : []), ...locked],
    forbids: families.filter((f) => !permitOf(s, f).ok).map((f) => FAMILY_WORDS[f]),
  };
}

const KIND_COUNT: readonly (readonly [string, string, string])[] = [
  ["text", "text", "text"],
  ["checkbox", "checkbox", "checkboxes"],
  ["radio", "radio group", "radio groups"],
  ["list", "list", "lists"],
  ["drop-down", "drop-down", "drop-downs"],
  ["signature", "signature", "signatures"],
  ["button", "button", "buttons"],
];

/** The byKind group of a field's kind words. */
function kindKey(k: string): string {
  if (k.startsWith("text") || k === "rich text" || k === "a file's path") return "text";
  if (k.includes("(buttons)")) return "radio";
  if (k.includes("(list)")) return "list";
  return k.includes("drop-down") ? "drop-down" : k;
}

function formFacts(m: PdfModel): PdfFacts["form"] {
  const form = m.form;
  if (form === null) return null;
  const kinds = form.fields.map((f) => kindKey(kindOf(f)));
  const counted = KIND_COUNT.flatMap(([key, one, many]) => {
    const n = kinds.filter((k) => k === key).length;
    return n === 0 ? [] : [`${n} ${n === 1 ? one : many}`];
  });
  const empty = (f: (typeof form.fields)[number]): boolean =>
    f.value.v === "empty" ||
    (f.value.v === "text" && f.value.text === "") ||
    (f.value.v === "state" && !f.value.on) ||
    (f.value.v === "chosen" && f.value.exports.length === 0);
  const fillable = form.fields.filter(
    (f) => f.kind !== "signature" && f.kind !== "push_button",
  ).length;
  const x = form.xfa;
  return {
    fields: form.fields.length,
    byKind: counted.join(", "),
    requiredEmpty: form.fields.filter((f) => f.flags.required && empty(f)).length,
    calculated: {
      here: form.fields.filter((f) => f.calc !== null && f.calc.kind !== "script").length,
      script: form.fields.filter((f) => f.calc?.kind === "script").length,
    },
    secondLayer: x.kind === "hybrid" ? { bound: x.bound, of: fillable } : x.kind,
  };
}

const READ_ONLY_WHY = {
  portfolio: "a portfolio of files; its cover pages and files are listed",
  xfa_dynamic: "a dynamic XFA form, whose fields live only in its XFA layer",
  repaired_signed: "a signed file whose cross-reference chain needed repair",
} as const;

/** `quoted`: whether the also line quotes the bookmark titles and the properties (alsoItems). */
export function pdfFacts(m: PdfModel, ctx: FactsContext, quoted: boolean): PdfFacts {
  const w = m.writable;
  const unseen = m.pages.flatMap((p, i) => p.unseen.map((u) => ({ page: i + 1, ...u })));
  return {
    doc: ctx.doc,
    file: ctx.file,
    draft: ctx.draft,
    pageCount: m.pages.length,
    sizes: sizesOf(m),
    writeMode: w.ok ? "append" : "read_only",
    compacts: m.signatures.length === 0,
    readOnlyWhy: w.ok ? null : READ_ONLY_WHY[w.why],
    text: textOf(m),
    signatures: m.signatures.map(signatureFacts),
    form: formFacts(m),
    also: alsoItems(m, quoted),
    hidden: m.hidden,
    ...(unseen.length === 0 ? {} : { unseen }),
    // The XFA template is the second layer's, which the form line names.
    kept: m.kept.filter((k) => k.kind !== "xfa_template").map((k) => k.description),
    changedSinceBase: ctx.changedSinceBase,
  };
}
