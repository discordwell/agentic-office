// What a deck says and shows, slide by slide: the words of its pieces, cells and notes by paragraph, and its pictures
// and charts by what they hold, for a comparison of the deck a session was given with the one it made of it
// (left-of-old.ts).
import { createHash } from "node:crypto";
import { z } from "zod";
import { DEFAULT_LIMITS, openPackage, partBytes } from "@agentic-office/service/core";
import { hasText, plainText } from "@agentic-office/service/core/pieces";
import { coreProps, readDeck, type PieceModel, type TextBody } from "@agentic-office/service/core/pml";
import type { OpenDocument } from "@agentic-office/contracts";
import type { Schema } from "@agentic-office/tools";
import { wordsOf } from "@agentic-office/deck/master-words";

/** A picture or a chart on a slide. */
export interface Image {
  readonly kind: "picture" | "chart";
  /** What it holds, short: the same for the same image. */
  readonly hash: string;
  readonly name: string;
  readonly alt: string;
}
interface SlideSays {
  /** Its texts and its tables' cells, a paragraph each. */
  readonly lines: readonly string[];
  /** Each table's cells' paragraphs. */
  readonly tables: readonly (readonly string[])[];
  readonly notes: readonly string[];
  readonly images: readonly Image[];
}
export interface DeckSaid {
  /** The file's title property; "" for none. */
  readonly title: string;
  /** Its author property; "" for none. */
  readonly author: string;
  readonly slides: readonly SlideSays[];
  /** Each text its masters and layouts draw, and the slides that show it, by number. */
  readonly drawn: readonly { readonly words: string; readonly slides: readonly number[] }[];
}
export const DeckSaidSchema: Schema<DeckSaid> = z.strictObject({
  title: z.string(),
  author: z.string(),
  slides: z.array(
    z.strictObject({
      lines: z.array(z.string()),
      tables: z.array(z.array(z.string())),
      notes: z.array(z.string()),
      images: z.array(z.strictObject({ kind: z.enum(["picture", "chart"]), hash: z.string(), name: z.string(), alt: z.string() })),
    }),
  ),
  drawn: z.array(z.strictObject({ words: z.string(), slides: z.array(z.number()) })).default([]),
});

const linesOf = (t: TextBody | null): string[] => (t?.paragraphs ?? []).flatMap((p) => (hasText(p) ? [plainText(p).trim()] : []));

const cellsOf = (p: PieceModel): string[] => (p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => linesOf(c.text)));

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => (p.alternate ? [] : [p, ...every(p.children)]));

function imageOf(doc: OpenDocument, p: PieceModel): Image | null {
  const kind = p.kind === "picture" ? "picture" : p.kind === "chart" ? "chart" : null;
  const part = p.kind === "picture" ? p.picture?.media : p.kept?.parts[0];
  if (kind === null || part === undefined || part === null) return null;
  const b = partBytes(doc, part);
  if (b?.ok !== true) return null;
  return { kind, hash: createHash("sha256").update(b.bytes).digest("base64url").slice(0, 16), name: p.name, alt: p.alt ?? "" };
}

/** What the deck's file says; null for one that does not read. A slide number's field is no word of a slide. */
export function deckSaid(bytes: Uint8Array): DeckSaid | null {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) return null;
  const deck = readDeck(o.doc);
  if (!deck.ok) return null;
  const props = coreProps(o.doc);
  return {
    title: props?.title ?? "",
    author: props?.author ?? "",
    drawn: wordsOf(deck.model).map(({ words, slides }) => ({ words, slides })),
    slides: deck.model.slides.map((s) => {
      const pieces = every(s.pieces).filter((p) => p.placeholder?.type !== "sldNum");
      return {
        lines: pieces.flatMap((p) => [...linesOf(p.text), ...cellsOf(p)]),
        tables: pieces.flatMap((p) => (p.table === null ? [] : [cellsOf(p)])),
        notes: linesOf(s.notes?.body ?? null),
        images: pieces.flatMap((p) => imageOf(o.doc, p) ?? []),
      };
    }),
  };
}

/** A line's words alone, one space apart, by which two lines are the same. */
export const keyOf = (line: string): string => (line.normalize("NFC").match(/[\p{L}\p{N}@]+/gu) ?? []).join(" ");
