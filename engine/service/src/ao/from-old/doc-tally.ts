// The words and things of a document as its reader comes upon them: a word goes on until a gap, whatever runs, marks
// or tags the file cuts it into, and stands in the story it began in.
import type { DocStands, DocThing, Side, Story } from "./types.ts";
import { wordsIn } from "./words.ts";

export class DocTally {
  readonly things: Record<DocThing, number> = { tables: 0, pictures: 0, objects: 0, footnotes: 0, endnotes: 0, comments: 0 };
  linked = 0;
  readonly #text: Record<Story, string[]> = { text: [], headers: [], notes: [], comments: [] };
  readonly #tracked = { inserted: { text: [] as string[], headers: [] as string[] }, deleted: { text: [] as string[], headers: [] as string[] } };
  readonly #open: Record<Side, number> = { inserted: 0, deleted: 0 };
  #tables = 0;

  /** Words where the text stands; a comment's are no tracked words, though it stands on some. */
  add(s: string, story: Story): void {
    this.#text[story].push(s);
    if (story === "comments") return;
    for (const side of ["inserted", "deleted"] as const)
      if (this.#open[side] > 0) this.#tracked[side][story === "headers" ? "headers" : "text"].push(s);
  }

  /** The end of a word in its story: a paragraph's end, a tab, a cell's. */
  gap(story: Story): void {
    this.add(" ", story);
  }

  /** Into a table with 1 and out of it with -1; one that stands in another's cell is part of that one. */
  table(step: 1 | -1): void {
    if (step === 1 && this.#tables === 0) this.things.tables++;
    this.#tables += step;
  }

  /** Into and out of a tracked insertion or deletion; the words of one do not run on into the next. */
  change(inserted: number, deleted: number): void {
    this.#open.inserted += inserted;
    this.#open.deleted += deleted;
    for (const side of Object.values(this.#tracked)) for (const words of Object.values(side)) words.push(" ");
  }

  stands(macros: boolean): DocStands {
    const words = (s: readonly string[]): string[] => wordsIn(s.join(""));
    const { text, headers, notes, comments } = this.#text;
    return {
      words: { text: words(text), headers: words(headers), notes: words(notes), comments: words(comments) },
      tracked: {
        inserted: { text: words(this.#tracked.inserted.text), headers: words(this.#tracked.inserted.headers) },
        deleted: { text: words(this.#tracked.deleted.text), headers: words(this.#tracked.deleted.headers) },
      },
      things: { ...this.things },
      linked: this.linked,
      macros,
    };
  }
}
