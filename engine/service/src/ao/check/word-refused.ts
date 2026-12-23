// The text of a Word file with the changes it records refused, those left out that the old file held already: what it
// was before them. A change that nobody recorded is what still differs from the old file's text then.
import type { OpenDocument } from "@agentic-office/contracts";
import { paragraphStyleName, type Piece, type Revision, type WBlock } from "../../core/index.ts";
import { isEntry, wordRead, type WordRead } from "./word-read.ts";

/** Who changed what kind of thing when: tools give a change's own number anew. */
const signOf = (r: Revision): string => `${r.kind} ${r.author} ${r.date}`;

/** A text of a paragraph with the pending changes it stands in. A field's words are its program's, no change of anybody's. */
export function* texts(pieces: readonly Piece[], round: readonly Revision[] = []): Generator<{ readonly text: string; readonly revs: readonly Revision[] }> {
  for (const p of pieces) {
    if (p.k === "link") yield* texts(p.children, round);
    else if (p.k === "control") yield* p.props.placeholder ? [] : texts(p.children, [...round, ...p.revs]);
    else if (p.k === "text") yield { text: p.text, revs: [...round, ...p.revs] };
    else if (p.k === "tab" || p.k === "break") yield { text: " ", revs: [...round, ...p.revs] };
  }
}

export const bodyOf = (r: WordRead): readonly WBlock[] => r.view.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];

/** Each pending change with the words it holds, piece by piece: "\n" for a paragraph's mark, "" for a table's row. */
function* changes(blocks: readonly WBlock[]): Generator<readonly [Revision, string]> {
  for (const b of blocks) {
    if (b.k === "sdt") yield* changes(b.blocks);
    else if (b.k === "tbl")
      for (const row of b.rows) {
        if (row.mark !== null) yield [row.mark, ""];
        for (const c of row.cells) yield* changes(c.blocks);
      }
    else {
      for (const { text, revs } of texts(b.pieces)) for (const rev of revs) yield [rev, text];
      if (b.mark !== null) yield [b.mark, "\n"];
    }
  }
}

/** The pending changes of a file's text, by who made them when, each with all its words. */
export type Pending = ReadonlyMap<string, string>;
export function pendingIn(r: WordRead): Pending {
  const all = [...changes(bodyOf(r))];
  return new Map([...Map.groupBy(all, ([rev]) => signOf(rev))].map(([sign, of]) => [sign, of.map(([, text]) => text).join("")]));
}
const isNew = (old: Pending, rev: Revision, text: string): boolean => old.get(signOf(rev))?.includes(text) !== true;
/** Whether a file records a change of its text that `old` does not hold. */
export const records = (r: WordRead, old: Pending): boolean => [...changes(bodyOf(r))].some(([rev, text]) => isNew(old, rev, text));

/** Whether a file records a change of its text that the old one, null where none is known, does not. */
export const recordsAnew = (old: OpenDocument | null, now: OpenDocument): boolean =>
  records(wordRead(now), old === null ? new Map() : pendingIn(wordRead(old)));

/** A paragraph as it stood before the changes refused. */
export interface Raw {
  readonly text: string;
  /** Its text in pieces, those that stand in a change the old file held already apart: accepted or refused, one stays or goes. */
  readonly pieces: readonly { readonly text: string; readonly pending: boolean; /** In an insertion. */ readonly put: boolean }[];
}

/** The paragraphs with every change refused that `old` does not hold: what they put in is out, what they took out is in. */
export function refused(r: WordRead, old: Pending): Raw[] {
  const putIn = (rev: Revision, text: string): boolean => (rev.kind === "ins" || rev.kind === "moveTo") && isNew(old, rev, text);
  const out: Raw[] = [];
  const paragraphs = (blocks: readonly WBlock[]): void => {
    let open: Raw["pieces"][number][] = [];
    const close = (): void => {
      const text = open.map((p) => p.text).join("").replace(/\s+/gu, " ").trim();
      if (text !== "") out.push({ text, pieces: open });
      open = [];
    };
    for (const b of blocks) {
      if (b.k === "sdt") paragraphs(b.blocks);
      else if (b.k === "tbl") {
        for (const row of b.rows) if (row.mark === null || !putIn(row.mark, "")) for (const c of row.cells) paragraphs(c.blocks);
      } else if (!isEntry(paragraphStyleName(r.view.wdoc.sheet, b.styleId))) {
        for (const { text, revs } of texts(b.pieces)) {
          if (revs.some((rev) => putIn(rev, text))) continue;
          open.push({ text, pending: revs.some((rev) => !isNew(old, rev, text)), put: revs.some((rev) => rev.kind === "ins" || rev.kind === "moveTo") });
        }
        // A mark put in goes with the change, and its words with the next paragraph's.
        if (b.mark === null || !putIn(b.mark, "\n")) close();
      }
    }
    close();
  };
  paragraphs(bodyOf(r));
  return out;
}
