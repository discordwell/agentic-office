// A claimed phrase its target does not hold, as a finish result and doc.check say it.
import type { ClaimMismatch } from "../checks.ts";
import type { HeldText } from "../claim.ts";

/** What a claim's text or a question's quote must be when its block does not hold it. */
export const COPY_EXACTLY =
  'copy words exactly from the block: any run of its words, with no "..." inside';

/** A mismatch quotes this many words of a block at most. */
const QUOTED_WORDS = 16;
const wordsOf = (t: string): string[] =>
  t
    .toLowerCase()
    .split(/[^\p{L}\p{N}]+/u)
    .filter((w) => w !== "");

/** A phrase that nearly copies its block's text: it holds "...", or most of its words are the block's. */
function nearMiss(now: string, text: string): boolean {
  if (/\.\.\.|…/u.test(now)) return true;
  const own = new Set(wordsOf(text));
  const said = wordsOf(now);
  return said.filter((w) => own.has(w)).length * 2 > said.length;
}

/**
 * A phrase its block does not hold, with its cause: "copy words exactly" only for a near miss or when the block's
 * text is not known; for any other, what the block holds, then `under`.
 */
export function notHeldText(
  anchor: string,
  now: string,
  text: string | null | undefined,
  under = "",
): string {
  const head = `{${anchor}} does not hold "${now}"`;
  if (typeof text !== "string" || nearMiss(now, text)) return `${head}: ${COPY_EXACTLY}`;
  const words = text.split(" ");
  const own =
    words.length <= QUOTED_WORDS
      ? `its text is "${text}"`
      : `its text starts "${words.slice(0, QUOTED_WORDS).join(" ")}"`;
  return `${head}: ${own}${under}`;
}

/** A form field's value is not copied from a block: its line says what the field holds. */
export function notInBlockText(
  m: Extract<ClaimMismatch, { kind: "claimed_text_not_in_block" }>,
  held: HeldText | undefined,
): string {
  if (held?.field === true) return `{${m.anchor}} holds "${held.text}", not "${m.now}"`;
  return notHeldText(m.anchor, m.now, held?.text);
}
