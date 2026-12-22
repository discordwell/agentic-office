// A field whose words a program works out anew each time it draws the file: a page's number, the day's date. The old
// file and the new hold the last ones each was drawn with, so they are not compared.
const DRAWN = /^\s*(?:PAGE|NUMPAGES|SECTIONPAGES|DATE|TIME|SAVEDATE|PRINTDATE|EDITTIME)\b/iu;

/** Whether a field with this instruction shows words of that kind. */
export const drawnAnew = (instruction: string): boolean => DRAWN.test(instruction);

/** The fields a place stands in: what each asks for, and whether what it shows has begun. */
export class Fields {
  readonly #open: { asks: string; shown: boolean }[] = [];

  /** A field's start, the start of what it shows, or its end. */
  mark(kind: string | undefined): void {
    const last = this.#open.at(-1);
    if (kind === "begin") this.#open.push({ asks: "", shown: false });
    else if (kind === "separate" && last !== undefined) last.shown = true;
    else if (kind === "end") this.#open.pop();
  }
  simple(asks: string): void {
    this.#open.push({ asks, shown: true });
  }
  /** Text of the instruction. */
  ask(s: string): void {
    const last = this.#open.at(-1);
    if (last?.shown === false) last.asks += s;
  }
  get drawn(): boolean {
    return this.#open.some((f) => drawnAnew(f.asks));
  }
}
