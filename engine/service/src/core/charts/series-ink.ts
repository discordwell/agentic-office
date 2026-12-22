// A series given a colour somebody names, a theme colour or six hex digits, where it keeps its own: its fill, or the line
// a line or a scatter draws it with.
import { tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { boundPrefix } from "./colours.ts";
import { A, readChart } from "./read.ts";
import { keptColour } from "./series-look.ts";

/** The splices that draw the series element `ser` in `colour`. */
export function inkSplices(t: XmlTokens, ser: number, colour: string): XmlSplice[] {
  const a = boundPrefix(t, A);
  const root = tagName(t, t.root);
  const x = { p: root.includes(":") ? `${root.split(":")[0] ?? ""}:` : "", a: a ?? "a:", bound: a !== null };
  const slot = /^[0-9A-F]{6}$/u.test(colour) ? "srgbClr" : "schemeClr";
  return keptColour(t, ser, `<${x.a}${slot} val="${colour}"/>`, x);
}

/** A chart part's text with each series, in its order, in the colour given; null keeps one's own. */
export function seriesInked(xml: string, colours: readonly (string | null)[]): string {
  const r = tokenizeXml(xml);
  if (!r.ok) return xml;
  const t = r.tokens;
  return spliceXml(
    xml,
    readChart(t).series.flatMap((s, i) => {
      const colour = colours[i] ?? null;
      return colour === null ? [] : inkSplices(t, s.el, colour);
    }),
  );
}
