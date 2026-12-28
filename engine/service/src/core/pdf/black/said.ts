// What a drawing that is no page's says: the look of a mark or a field, a tile, the content of a form.
import { point, walkContent, type Show } from "../content/walk.ts";
import { arrayOf, dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { resolve } from "../read/index.ts";
import { at } from "../read/values.ts";

/** Letters further apart than this share of their size are of two words. */
const APART = 0.2;

/** The letters that a stream of content draws, a blank where they stand apart. */
export function drawnIn(doc: ObjectDoc, stream: PdfValue, resources: PdfValue | null): string {
  const ref = stream.t === "ref" ? stream.v : null;
  const data = ref !== null && doc.get(ref)?.t === "stream" ? doc.decoded(ref) : null;
  if (!(data instanceof Uint8Array)) return "";
  let [text, pen]: [string, { x: number; y: number } | null] = ["", null];
  const own = at(doc, stream, "Resources") ?? resources;
  const show = (s: Show): void => {
    const em = Math.max(0.01, s.state.size * Math.hypot(s.start[0], s.start[1]));
    s.glyphs.forEach((g) => {
      const from = point(s.start, g.x, 0);
      if (pen !== null && Math.hypot(from.x - pen.x, from.y - pen.y) > APART * em) text += " ";
      text += s.state.font?.char(g.code) ?? "";
      pen = point(s.start, g.x + g.w, 0);
    });
  };
  walkContent(doc, [data], own, { paint: () => undefined, enters: () => true, mark: () => undefined, show });
  return text;
}

/** The streams that draw a mark or a field, whatever state it is in. */
export function looksOf(doc: ObjectDoc, mark: PdfValue | null): PdfValue[] {
  const looks = dictOf(resolve(doc, dictOf(resolve(doc, mark))?.get("AP")));
  return [...(looks?.values() ?? [])].flatMap((v) => (resolve(doc, v)?.t === "stream" ? [v] : [...(dictOf(resolve(doc, v))?.values() ?? [])]));
}

/** All that the looks of a mark say. */
export const lookSays = (doc: ObjectDoc, mark: PdfValue | null): string => looksOf(doc, mark).map((l) => drawnIn(doc, l, null)).join(" ");

export const refsIn = (doc: ObjectDoc, list: PdfValue | null | undefined): PdfValue[] => [...(arrayOf(resolve(doc, list)) ?? [])];
