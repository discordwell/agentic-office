// A PDF write's refusal in the folder's words: which of the sent lines it names, and its whole reason with what to
// write instead, never the typed tools' "item 3 of the call", "send" or "expect". A reason that names no line holds
// for every line sent. A code this table does not word keeps the engine's own reason line, its anchors named by
// line.
import type { RefusalReason } from "@agentic-office/contracts";

type Of<K extends RefusalReason["code"]> = Extract<RefusalReason, { readonly code: K }>;

/** What a sent line is found by: a field's anchor, a note's anchor, a quote, its place in the call. */
export interface SentKey {
  readonly field: string | null;
  readonly note: string | null;
  readonly quote: {
    readonly text: string;
    /** The page the line names, and which of the places there: null where it names none. */
    readonly page: number | null;
    readonly nth: number | null;
  } | null;
}

const bare = (a: string): string => a.replace(/^\{|\}$/gu, "");

/**
 * The line a quote's refusal is of, as other lines may quote the same words: not one on another page, where they stand
 * once, nor one that says which of the places it means. A line that names no page comes after those that do.
 */
function quoteLine(r: Of<"quote_not_found" | "quote_ambiguous">, sent: readonly SentKey[]): number | null {
  const on = r.code === "quote_not_found" ? [r.page] : [...new Set(r.matches.map((m) => m.page))];
  const places = r.code === "quote_not_found" ? 0 : r.matches.length;
  const of = (page: number | null): number =>
    sent.findIndex(
      ({ quote: q }) => q?.text === r.quote && q.page === page && (q.nth === null || q.nth > places),
    );
  return [...(on.length === 1 ? on : []), null].map(of).find((k) => k >= 0) ?? null;
}

/** The anchor the reason is about, or the item's index, or null: the reason holds for the whole call. */
function aboutOf(
  r: RefusalReason,
): { readonly anchor?: string; readonly index?: number } | null {
  if (r.code === "invalid_input") {
    const at = /^(?:fields|items)\[(\d+)\]/u.exec(r.issues[0]?.path ?? "");
    return at === null ? null : { index: Number(at[1]) };
  }
  if (r.code === "batch_overlap") return { index: r.second };
  if (r.code === "xfa_unbound") return r.fields[0] === undefined ? null : { anchor: r.fields[0] };
  for (const key of ["field", "target", "given", "note", "anchor"] as const)
    if (key in r) {
      const v: unknown = (r as Readonly<Record<string, unknown>>)[key];
      if (typeof v === "string") return { anchor: bare(v) };
    }
  return null;
}

/** The index of the sent line the reason names, or null when it names none of them. */
export function lineNamed(r: RefusalReason, sent: readonly SentKey[]): number | null {
  if (r.code === "quote_not_found" || r.code === "quote_ambiguous") return quoteLine(r, sent);
  const about = aboutOf(r);
  if (about === null) return null;
  if (about.index !== undefined) return about.index < sent.length ? about.index : null;
  const k = sent.findIndex((s) => s.field === about.anchor || s.note === about.anchor);
  return k < 0 ? null : k;
}

const SIGNATURE: Readonly<Record<string, string>> = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights signature",
};
const FAMILY: Readonly<Record<string, string>> = {
  fill: "filling fields",
  annotate: "notes",
  pages: "page changes",
  text: "text changes",
  redact: "a redacted copy",
};
const READ_ONLY: Readonly<Record<Of<"read_only_field">["why"], string>> = {
  flag: "it is read-only",
  signature: "it is a signature, which only a person signs",
  button: "it is a button, which holds no value",
  rich_text: "it is a rich-text field, which ao does not fill",
  password: "it is a password field, which ao does not fill",
  file_select: "it takes a file's path, which ao does not fill",
};

const readingOf = (c: { readonly input: Readonly<Record<string, unknown>> }): string => {
  const fields = c.input["fields"];
  const first: unknown = Array.isArray(fields) ? fields[0] : undefined;
  const v =
    typeof first === "object" && first !== null && "value" in first ? first.value : undefined;
  return typeof v === "string" ? `"${v}"` : JSON.stringify(v);
};

const clip = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);
const signer = (s: string | null): string => (s === null ? "an unnamed signer" : `"${s}"`);
/** A place of a quote that is not running text, named so two of the same words are told apart. */
const PLACE: Readonly<Record<string, string>> = {
  header: ", the running head",
  footer: ", the running foot",
  heading: ", a heading",
  page_number: ", the page number",
  caption: ", a caption",
  table: ", a table",
};

type NameOf = (anchor: string) => string;
type Words = { readonly [K in RefusalReason["code"]]?: (r: Of<K>, nameOf: NameOf) => string };
const WORDS: Words = {
  // The engine's first line only counts the problems; each issue says what is wrong and what to write.
  invalid_input: (r) =>
    r.issues
      .map(
        (i) =>
          `${i.problem}: write ${i.expected} instead${i.didYouMean === null ? "" : ` (did you mean ${i.didYouMean}?)`}`,
      )
      .join("; "),
  value_not_a_choice: (r) =>
    `"${r.sent}" is not one of its choices: write one of ${r.choices.map((c) => c.shown || c.export).join(" | ")}`,
  // A qualifier on a figure goes where words are taken: a text field of the form, or the reply.
  value_format: (r) =>
    r.words !== undefined
      ? `it takes ${r.format}, and "${r.sent}" holds words: write the number alone, like ${r.example}, and put "${r.words}" in a text field of the form or in your reply`
      : r.readings.length > 1
        ? `"${r.sent}" reads more than one way under its format, ${r.format}: write ${r.readings.map(readingOf).join(" or ")}`
        : `"${r.sent}" does not read as its format, ${r.format}: write it like ${r.example}`,
  // A value is offered in fewer words only where they lose nothing it says.
  value_too_long: (r) =>
    `it takes at most ${r.max} characters, and the value has ${r.got}: write it in fewer only where they keep every date, amount and name it gives; else leave it, and ask the user`,
  font_lacks_characters: (r) =>
    `its font, ${r.font}, has no glyph for ${r.chars.map((c) => `"${c}"`).join(", ")}, which a viewer would show as blanks: write it without them, or leave it and ask the user`,
  read_only_field: (r) => `${READ_ONLY[r.why]}: leave it, and tell the user`,
  calculated_field: (r, nameOf) =>
    r.from === "script"
      ? "a script of the form computes it, which ao does not run: leave it, and tell the user"
      : `the form computes it from ${r.from.map(nameOf).join(" and ")}: fill those instead`,
  field_locked: (r) =>
    `the signature of ${signer(r.signer)} locks it, and a fill would break that signature: leave it, and tell the user`,
  xfa_unbound: (r) =>
    `it has no place in the form's second (XFA) layer (${r.why}), and a fill would leave the two layers apart: leave it, and tell the user`,
  readers_disagree: (r) =>
    `PDFium reads it as "${r.pdfium}" and the file's objects as "${r.objects}", and ao does not write a field the two read differently: tell the user`,
  // A stamp is written into the page's content, which a signature covers; a printed note is not, so it is offered.
  signature_forbids: (r) =>
    r.family === "text" && r.allows.includes("annotate")
      ? `${r.kind === "permissions" ? "the file's own permissions forbid a change to its pages' content, which a stamp is written into" : `a stamp is written into the pages' own content, which the ${SIGNATURE[r.kind] ?? r.kind} by ${signer(r.signer)} covers, so it would break that signature`}: tell the user, and offer the text as printed notes instead (\`printed on page 3, 100% down: text\`), which the file allows`
      : `${r.kind === "permissions" ? "the permissions the file's owner set when encrypting it forbid" : `the ${SIGNATURE[r.kind] ?? r.kind} by ${signer(r.signer)} forbids`} ${FAMILY[r.family] ?? r.family}; ${r.kind === "permissions" ? "they allow" : "it allows"} ${r.allows.map((f) => FAMILY[f] ?? f).join(", ") || "no change"}: tell the user, and do not put the change elsewhere`,
  quote_not_found: (r) =>
    `"${r.quote}" is not on ${r.page === null ? "any page" : `page ${r.page}`}${r.onPages.length === 0 ? "" : ` (it is on page ${r.onPages.join(", ")})`}: copy the words from the page's file in pages/`,
  quote_ambiguous: (r) =>
    `"${r.quote}" is in ${r.matches.length} places: add #2 after the quote for the second, and so on (${r.matches.map((m) => `#${m.occurrence} page ${m.page}${PLACE[m.kind] ?? ""}${m.row === null ? "" : `, row "${clip(m.row)}"`}: "${clip(m.context)}"`).join("; ")})`,
  batch_overlap: () =>
    "it and another line set one value of the form: keep the one you mean, and set the other back",
  field_not_found: (r) =>
    `no field has the anchor {${bare(r.given)}}: take the anchor from a line of fields.md`,
  not_a_note: (r) =>
    `it is a ${r.kind.replace("_", " ")}, not a note, and only a note's text changes`,
  foreign_note: (r) =>
    `it is ${r.author === null ? "another author's" : `${r.author}'s`} note, whose text ao does not change: add a note of yours instead`,
};

/** The reason in the folder's words; `engine` is the engine's own reason line, for a code the table does not word. */
export function reasonWords(r: RefusalReason, nameOf: NameOf, engine: string): string {
  const words = WORDS[r.code] as ((r: RefusalReason, n: NameOf) => string) | undefined;
  if (words !== undefined) return words(r, nameOf);
  // The receipt ends each reason with its own full stop.
  return engine
    .replace(/^[a-z_]+: /u, "")
    .replace(/\{([0-9a-hjkmnp-tv-z]{6})\}/gu, (_, a: string) => nameOf(a))
    .replace(/[\s.]+$/u, "");
}
