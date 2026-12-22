// The tokens a line may type that the save makes, where it would refuse any other new atom: a copy of a body field
// (FolderBase.copies; core ops/field-copy.ts), in the body where set_equation is expressible a new equation whose
// linear form parses (contracts marks/equation-form.ts; core ops/equation-copy.ts) and a new form field (contracts
// marks/form-new.ts; core ops/form-copy.ts), a cross-reference (new-refs.ts), and in header-footer.md a page field, PAGE
// or NUMPAGES (core ops/page-fields.ts). NewBlock.fields and ReplaceText.fields carry them, but the references.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import {
  captionNumber,
  equationForm,
  isEquation,
  newField,
  parseEquation,
  refShown,
} from "@agentic-office/contracts/marks";

export interface Makes {
  has(token: string): boolean;
  /** A save puts links on the words of a line (set_link expressible), new ones too. */
  readonly links: boolean;
  /** The same without the references a save leads by their number: a new column's cells take no operation of their own. */
  readonly written?: Makes;
}

/** A new equation's token whose form a line can write: its parse is the structure the save makes. */
const writable = (token: string): boolean => {
  const form = equationForm(token);
  return form !== null && parseEquation(form).ok;
};

/** A page field's token as the folder shows one, its stored result in quotes. */
const PAGE_FIELD = /^⟦field (?:PAGE|NUMPAGES): "\d{1,6}"⟧$/u;

/** `led`: the references a line may type for a save to lead (set_ref expressible), by their token. */
export function copiesOf(
  fields: readonly string[],
  equations: boolean,
  pages = false,
  links = false,
  forms = false,
  led: (token: string) => boolean = () => false,
): Makes {
  const set = new Set(fields);
  // A new caption is a copy of another whatever number it shows: the save counts them (core/ops/caption-copy.ts).
  const counted = new Set(fields.map((t) => captionNumber(t)?.field ?? ""));
  counted.delete("");
  const written: Makes = {
    links,
    has: (t) =>
      set.has(t) ||
      counted.has(captionNumber(t)?.field ?? "") ||
      (equations && isEquation(t) && writable(t)) ||
      (pages && PAGE_FIELD.test(t)) ||
      (forms && newField(t) !== null),
  };
  const names = (t: string): boolean => (refShown(t) ?? "") !== "" && led(t);
  return { links, written, has: (t) => written.has(t) || names(t) };
}

/** The tokens of a match text the save makes, each once. */
export const madeIn = (copies: Makes, text: string): string[] =>
  [...new Set(text.match(/⟦[^⟦⟧]*⟧/gu) ?? [])].filter((t) => copies.has(t));

/** A page field as a line may type it: its name in any case, with or without its "N". */
const TYPED = /^⟦field (page|numpages)(?:: "(\d{1,6})")?⟧$/iu;

/**
 * A typed page field as the token the save writes, with the stored result a viewer that does not count the pages
 * shows: its own "N", else 1 for PAGE and `pages` for NUMPAGES; null for any other token.
 */
export function pageToken(token: string, pages: number): string | null {
  const m = TYPED.exec(token);
  if (m === null) return null;
  const name = (m[1] ?? "").toUpperCase();
  return `⟦field ${name}: "${m[2] ?? (name === "PAGE" ? "1" : String(pages))}"⟧`;
}

const atomsOf = (l: FolderLine): string[] =>
  l.kind === "block" ? l.text.flatMap((t) => (t.t === "atom" ? [t.token] : [])) : [];

/**
 * header-footer.md's lines with each typed page field as pageToken writes it, but a token the base's line of the same
 * anchor shows, so the save and its read-back see the field it writes.
 */
export function typedPages(
  lines: readonly FolderLine[],
  base: readonly FolderLine[],
  pages: number,
): FolderLine[] {
  const had = new Map(base.flatMap((l) => (l.kind === "block" ? [[l.anchor, atomsOf(l)]] : [])));
  return lines.map((l) => {
    if (l.kind !== "block") return l;
    const kept = new Set(l.anchor === "new" ? [] : (had.get(l.anchor) ?? []));
    const text = l.text.map((t): InlineToken => {
      const token = t.t === "atom" && !kept.has(t.token) ? pageToken(t.token, pages) : null;
      return token === null || t.t !== "atom" ? t : { ...t, token };
    });
    return { ...l, text };
  });
}
