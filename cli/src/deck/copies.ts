// A copied slide's other lines: a save writes a copy as deck.slides duplicate with its changed words, and the copy's
// lines added or deleted cannot name the new slide's units until it exists. Once it does, the copy's file is laid onto
// the new slide's: the duplicate keeps every unit in order, so the original's anchors map one for one onto the new
// slide's, and a second pass of the same save writes what the copy still asks.
import { parseSlide } from "@agentic-office/service/ao/deck";
import { onlyWords } from "./copy.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

const anchorsOf = (text: string): string[] =>
  [...text.matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");

export interface CopiedOnto {
  /** Each new slide's file, with the copy's text in the new slide's anchors, where it asks for more. */
  readonly texts: ReadonlyMap<string, string>;
  /** The agent's files those texts are of, whose lines the second pass answers for. */
  readonly answered: ReadonlySet<string>;
  /** The copies that ask more than their words whose slide did not copy unit for unit, by the agent's file. */
  readonly unmapped: readonly string[];
}

export function copiedOnto(
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  made: ReadonlyMap<string, string>,
): CopiedOnto {
  const texts = new Map<string, string>();
  const answered = new Set<string>();
  const unmapped: string[] = [];
  for (const [file, anchor] of made) {
    const copy = mine.get(file);
    const of = /^#\s*\{([a-z0-9]+)\}/u.exec(copy ?? "")?.[1];
    const original = base.slides.find((s) => s.anchor === of);
    const fresh = layout.base.slides.find((s) => s.anchor === anchor);
    const now = fresh === undefined ? undefined : layout.files.get(fresh.file)?.text;
    if (copy === undefined || original === undefined || fresh === undefined || now === undefined)
      continue;
    const [was, is] = [anchorsOf(base.files[original.file] ?? ""), anchorsOf(now)];
    if (was.length !== is.length) {
      // The copy's other lines cannot be laid onto the new slide's; one that asks only its words has none.
      const read = (text: string) => parseSlide(text, knownOf(base), base.layouts);
      if (!onlyWords(read(base.files[original.file] ?? ""), read(copy))) unmapped.push(file);
      continue;
    }
    const to = new Map(was.map((a, i) => [a, is[i] ?? a] as const));
    const onto = copy.replace(/\{([a-z0-9]+)\}/gu, (m, a: string) => {
      const b = to.get(a);
      return b === undefined ? m : `{${b}}`;
    });
    if (onto === now) continue;
    texts.set(fresh.file, onto);
    answered.add(file);
  }
  return { texts, answered, unmapped };
}
