// README.md's Holds line: what the body holds that is not plain text, each kind counted, and its pending changes
// by author; and the counts the guide's other sentences are told by.
import type { PendingChange, ProjectedBlock, TextBlock } from "@agentic-office/contracts";
import { boxState, equationForm, isEquation } from "@agentic-office/contracts/marks";
import { plural } from "@agentic-office/contracts/view";

const tokensOf = (b: ProjectedBlock): TextBlock["inline"] => ("text" in b ? b.inline : []);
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
/** The check boxes the blocks show, which are control atoms too. */
export const boxes = (blocks: readonly ProjectedBlock[]): number =>
  blocks.reduce(
    (n, b) => n + tokensOf(b).filter((t) => t.t === "atom" && boxState(t.token) !== null).length,
    0,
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

/** Every pending change the blocks list, once each: text blocks', rows' and cells', by key. */
export function pendingOf(body: readonly ProjectedBlock[]): PendingChange[] {
  const all = body.flatMap((b): readonly PendingChange[] => {
    if ("text" in b) return b.pending;
    if (b.kind !== "row") return [];
    const cells = b.grid.flatMap((c) => (c.pending === null ? [] : [c.pending]));
    return [...b.pending, ...(b.after ?? []), ...cells];
  });
  return [...new Map(all.map((p) => [p.key, p])).values()];
}

function pendingWords(body: readonly ProjectedBlock[]): string[] {
  const byAuthor = new Map<string, number>();
  let yours = 0;
  for (const p of pendingOf(body)) {
    const who = p.author === "" ? "no author" : p.author;
    if (p.yours) yours++;
    else byAuthor.set(who, (byAuthor.get(who) ?? 0) + 1);
  }
  const words = [...byAuthor].map(([who, n]) => `${plural(n, "pending change")} by ${who}`);
  return yours === 0 ? words : [...words, `${plural(yours, "pending change")} of yours`];
}

/** What the body holds that is not plain text, each kind counted. */
export function holdsLine(
  blocks: readonly ProjectedBlock[],
  notes: { readonly footnotes: number; readonly endnotes: number } | null,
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
    ...pendingWords(body),
  ];
  return `Holds: ${words.length === 0 ? "text only" : words.join(" · ")}`;
}
