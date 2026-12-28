// The picture of a deck's first slide that PowerPoint keeps in the file, for a list of files to show, left from the deck
// that another was made of: a program that rewrites the slides copies the picture as it is, and whoever gets the new
// deck sees the old one's title there, and the name of the person who gave that talk.
import { bodyLines, every, slideLines, type Finding } from "@agentic-office/service/ao/check";
import { partBytes, relationshipsOf } from "@agentic-office/service/core/opc";
import type { OpenDocument } from "@agentic-office/contracts";
import { isDeepStrictEqual } from "node:util";
import type { DeckLook } from "./parts.ts";
import { quoted } from "@agentic-office/service/ao/found";

const PREVIEW = /\/metadata\/thumbnail$/u;
/** Letters from which on a word tells one deck from another. */
const LETTERS = 3;
/** Such words of one line that stand nowhere in the new deck, from which on the line is gone and not reworded. */
const WORDS = 2;

function previewOf(doc: OpenDocument): { readonly part: string; readonly bytes: Uint8Array } | null {
  const part = relationshipsOf(doc, null).find((r) => PREVIEW.test(r.type))?.part ?? null;
  const read = part === null ? undefined : partBytes(doc, part);
  return part === null || read?.ok !== true ? null : { part: part.slice(1), bytes: read.bytes };
}

const wordsIn = (line: string): string[] => (line.toLowerCase().match(/\p{L}+/gu) ?? []).filter((w) => w.length >= LETTERS);

export function oldPreview({ was, now }: DeckLook): Finding[] {
  const [old, own] = [was === null ? null : previewOf(was.doc), previewOf(now.doc)];
  const front = was?.deck.slides[0];
  if (old === null || own === null || front === undefined || !isDeepStrictEqual(old.bytes, own.bytes)) return [];
  const there = new Set(now.deck.slides.flatMap(slideLines).flatMap(wordsIn));
  const gone = every(front.pieces).flatMap((p) => bodyLines(p.text)).filter((l) => {
    const words = new Set(wordsIn(l));
    const lost = [...words].filter((w) => !there.has(w)).length;
    return lost >= WORDS && lost * 2 >= words.size;
  });
  const [first] = gone;
  if (first === undefined) return [];
  return [{
    key: "old preview",
    at: "the file",
    seen: `${own.part}, the small picture of its first slide that lists of files show, is the old deck's still, with ${quoted(first, 48)} on it, which stands nowhere in this deck`,
    fix: 'Take the picture out (python-pptx: p = prs.part.package; [p.drop_rel(i) for i, r in list(p._rels.items()) if r.reltype.endswith("/thumbnail")])',
    rank: 3,
  }];
}
