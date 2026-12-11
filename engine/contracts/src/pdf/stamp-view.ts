// A stamp as a read shows it on its page, and as a write's receipt reports it. A stamp is a line of text printed as
// part of the page's content, marked as a pagination artifact, as a header and footer tool writes one.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { OpId, StampAt } from "@agentic-office/types";
import { OpIdSchema } from "../schemas.ts";
import { StampAtSchema } from "./ops.ts";

/** A stamp on one page: where it sits, its text and its size in points. */
export interface StampView {
  readonly at: StampAt;
  readonly text: string;
  readonly size: number;
  /** Another page prints one at its place, its words the same but for numbers: a running header or footer. */
  readonly running: boolean;
}

/** A display distance in points, right and down from the stamp's place. */
export interface StampShift {
  readonly right: number;
  readonly down: number;
}

/** A page where a stamp lies nearer the page's edge or its content than a stamp keeps. */
export interface StampFault {
  readonly page: number;
  /** Points from the page's nearest edge, when under a quarter inch. */
  readonly edge: number | null;
  /** Points from the page's own text or drawings, when under 6. */
  readonly clear: number | null;
  /** The nearest place that keeps both, from where the stamp is; null when the page has none. */
  readonly free: StampShift | null;
}

/**
 * A stamp a write printed or took out: the pages it printed or took out, with its text on each, and where it went. An
 * added stamp that changes one the file has, at the same place, leaves the pages that already read its text as they
 * are, and is printed on others in the old one's place and font where that font holds its text.
 */
export interface StampFact {
  readonly op: OpId;
  readonly change: "added" | "removed";
  readonly pages: readonly number[];
  readonly texts: readonly string[];
  readonly at: StampAt;
  readonly size: number;
  /** The pages an added stamp left as they were. */
  readonly kept: readonly number[];
  /** The pages it was printed on in the place of the stamp it changed, by the font it used and that stamp's font. */
  readonly inPlace: readonly {
    readonly pages: readonly number[];
    readonly font: string;
    readonly was: string;
  }[];
  /** Points an added stamp moved from its place half an inch from its edge, inward positive, to keep its room. */
  readonly move: number;
  readonly faults: readonly StampFault[];
  /** The pages where the written file does not read the stamp back as written: its text, place and size. */
  readonly unread: readonly number[];
}

export const StampViewSchema: Schema<StampView> = z.strictObject({
  at: StampAtSchema,
  text: z.string(),
  size: z.number(),
  running: z.boolean(),
});

const page = z.number().int().min(1);
const shift = z.strictObject({ right: z.number(), down: z.number() });
export const StampFactSchema: Schema<StampFact> = z.strictObject({
  op: OpIdSchema,
  change: z.enum(["added", "removed"]),
  pages: z.array(page),
  texts: z.array(z.string()),
  at: StampAtSchema,
  size: z.number(),
  kept: z.array(page),
  inPlace: z.array(z.strictObject({ pages: z.array(page), font: z.string(), was: z.string() })),
  move: z.number(),
  faults: z.array(
    z.strictObject({
      page,
      edge: z.nullable(z.number()),
      clear: z.nullable(z.number()),
      free: z.nullable(shift),
    }),
  ),
  unread: z.array(page),
});

/** The number a stamp's text ends with, after what comes before it; null when it ends with none. */
export function endingNumber(
  text: string,
): { readonly before: string; readonly digits: string } | null {
  const m = /^(.*?)(\d+)$/su.exec(text);
  return m === null ? null : { before: m[1] ?? "", digits: m[2] ?? "" };
}

/**
 * A stamp's text on each of `count` pages in page order: the same on each, or numbered, the number it ends with
 * counting up one a page with as many digits as it has at least.
 */
export function stampTexts(text: string, numbered: boolean, count: number): string[] {
  const n = numbered ? endingNumber(text) : null;
  if (n === null) return Array.from({ length: count }, () => text);
  const start = BigInt(n.digits);
  return Array.from(
    { length: count },
    (_, k) => `${n.before}${(start + BigInt(k)).toString().padStart(n.digits.length, "0")}`,
  );
}

/** The size a stamp is printed at when its item gives none, in points. */
export const STAMP_SIZE = 10;
