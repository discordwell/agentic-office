// Ids a write mints. A new shape's p:cNvPr id is one above every id attribute of its slide part, parsed or not,
// every spid its timing names, and every a:stCxn and a:endCxn id, so no stale reference can name it. Ids are per
// slide; an input that already repeats one keeps it, and the writer adds none.
import { attributesOf, isElement } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

const NAMES: ReadonlySet<string> = new Set(["id", "spid"]);

/**
 * The largest id or spid any element of the part states, or of those inside `within`: a master's p:cSld, whose list of
 * layouts beside it has ids from 2147483648 up, which are no shape's.
 */
export function topShapeId(t: XmlTokens, within?: number): number {
  let top = 0;
  const [from, to] = within === undefined ? [0, t.count] : [within, t.pair[within] ?? t.count];
  for (let i = from; i < to; i++) {
    if (!isElement(t, i)) continue;
    for (const a of attributesOf(t, i)) {
      if (!NAMES.has(a.name)) continue;
      const n = Number(a.raw);
      if (Number.isInteger(n) && n > top) top = n;
    }
  }
  return top;
}

/** Hands out new shape ids per slide part, each above every id the part holds and every id handed out before. */
export class ShapeIds {
  private readonly top = new Map<string, number>();

  next(part: string, t: XmlTokens): number {
    const at = this.top.get(part) ?? topShapeId(t);
    this.top.set(part, at + 1);
    return at + 1;
  }
}
