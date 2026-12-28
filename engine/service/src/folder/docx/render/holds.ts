// README.md's Holds line: what the body holds that is not plain text, each kind counted, and the file's pending
// changes by author, as a save's receipt counts them; and the counts the guide's other sentences are told by.
import type { PendingChange, ProjectedBlock, TextBlock } from "@agentic-office/contracts";
import { boxState, equationForm, isEquation, isForm } from "@agentic-office/contracts/marks";
import { plural, type AuthorChanges } from "@agentic-office/contracts/view";
import { keptWith } from "../../../core/kept.ts";
import { ownChanges } from "./changes.ts";

type Tokens = TextBlock["inline"];
const atomsIn = keptWith<Tokens>();
const NONE: Tokens = [];
/** A block's atoms, among its words and not in a link's. */
const tokensOf = (b: ProjectedBlock): Tokens =>
  "text" in b ? atomsIn(b.inline, [], () => (b.inline.some((t) => t.t === "atom") ? b.inline.filter((t) => t.t === "atom") : NONE)) : NONE;
export const atoms = (blocks: readonly ProjectedBlock[], kind: string): number =>
  blocks.reduce(
    (n, b) => n + tokensOf(b).filter((t) => t.t === "atom" && t.atom === kind).length,
    0,
  );
/** True when a field's token shows its code (projection/field-code.ts): its name is followed by a space. */
export const fieldCodes = (blocks: readonly ProjectedBlock[]): boolean =>
  blocks.some((b) =>
    tokensOf(b).some(
      (t) => t.t === "atom" && t.atom === "field" && /^⟦field [^\s:⟧]+ /u.test(t.token),
    ),
  );
/** The older form fields for text or with a list that the blocks show, by their codes. */
export const olderForms = (blocks: readonly ProjectedBlock[]): number =>
  blocks.reduce(
    (n, b) =>
      n +
      tokensOf(b).filter((t) => t.t === "atom" && t.atom === "field" && isForm(t.token)).length,
    0,
  );
/** The check boxes the blocks show, which are control atoms too. */
export const boxes = (blocks: readonly ProjectedBlock[]): number =>
  blocks.reduce(
    (n, b) => n + tokensOf(b).filter((t) => t.t === "atom" && boxState(t.token) !== null).length,
    0,
  );
/** Whether a block shows a form field or a check box, as a form a person fills in has. */
export const holdsFields = (blocks: readonly ProjectedBlock[]): boolean =>
  blocks.some((b) =>
    tokensOf(b).some((t) => t.t === "atom" && (isForm(t.token) || boxState(t.token) !== null)),
  );
/** The equations the blocks show, which are symbol atoms too; `formed`: only those shown in their linear form. */
export const equations = (blocks: readonly ProjectedBlock[], formed = false): number =>
  blocks.reduce(
    (n, b) =>
      n +
      tokensOf(b).filter(
        (t) => t.t === "atom" && (formed ? equationForm(t.token) !== null : isEquation(t.token)),
      ).length,
    0,
  );
const count = <B extends ProjectedBlock>(blocks: readonly B[], test: (b: B) => boolean): number =>
  blocks.filter(test).length;
const construct = (c: string) => (b: ProjectedBlock) => b.kind === "opaque" && b.construct === c;

/** Every pending change the blocks list, once each: text blocks', rows' and cells', objects' and tables', by key. */
export function pendingOf(blocks: readonly ProjectedBlock[]): PendingChange[] {
  return [...new Map(blocks.flatMap(ownChanges).map((p) => [p.key, p])).values()];
}

/** So many changes of one author get one line that decides them all (body.ts endUnits). */
export const manyOf = (a: AuthorChanges): boolean => a.n >= 5;

/** The file's tracked changes, each author's count, the reader's own last. */
function pendingWords(changes: readonly AuthorChanges[]): string[] {
  return [...changes]
    .sort((a, b) => Number(a.yours) - Number(b.yours))
    .map((a) =>
      a.yours
        ? `${plural(a.n, "pending change")} of yours`
        : `${plural(a.n, "pending change")} by ${a.author === "" ? "no author" : a.author}`,
    );
}

/** What the body holds that is not plain text, each kind counted. */
export function holdsLine(
  blocks: readonly ProjectedBlock[],
  notes: { readonly footnotes: number; readonly endnotes: number } | null,
  changes: readonly AuthorChanges[],
): string {
  const body = blocks.filter((b) => b.scope === "body");
  const texts = body.filter((b): b is TextBlock => "text" in b);
  const comments = texts.reduce(
    (n, b) => n + b.comments.filter((c) => c.replyTo === null).length,
    0,
  );
  const replies = texts.reduce((n, b) => n + b.comments.length, 0) - comments;
  const items: readonly (readonly [number, string, string])[] = [
    [count(body, (b) => b.kind === "table"), "table", "tables"],
    [notes?.footnotes ?? 0, "footnote", "footnotes"],
    [notes?.endnotes ?? 0, "endnote", "endnotes"],
    [atoms(body, "field"), "field", "fields"],
    [atoms(body, "picture"), "picture", "pictures"],
    [atoms(body, "control"), "control", "controls"],
    [atoms(body, "symbol") - equations(body), "symbol", "symbols"],
    [equations(body), "equation", "equations"],
    [atoms(body, "page_break"), "page break", "page breaks"],
    [count(texts, (b) => b.facts.includes("all_hidden")), "hidden paragraph", "hidden paragraphs"],
    [
      count(texts, (b) => b.facts.includes("hidden_text")),
      "paragraph with hidden text",
      "paragraphs with hidden text",
    ],
    [count(body, construct("drawing.floating")), "floating picture", "floating pictures"],
    [count(body, construct("textbox")), "text box", "text boxes"],
    [count(body, construct("control.block")), "block control", "block controls"],
    [count(body, (b) => b.kind === "section_mark"), "section break", "section breaks"],
    [comments, "comment", "comments"],
    [replies, "reply", "replies"],
  ];
  const words = [
    ...items.filter(([n]) => n > 0).map(([n, one, many]) => plural(n, one, many)),
    ...pendingWords(changes),
  ];
  return `Holds: ${words.length === 0 ? "text only" : words.join(" · ")}`;
}
