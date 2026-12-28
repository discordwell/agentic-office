// The comments in a deck's parts, as PowerPoint writes them now (p188:cmLst, with their answers inside) and as it wrote
// them before (p:cmLst, an answer naming the one it goes to).
import type { OpenDocument } from "@agentic-office/contracts";
import { attributesOf, childElements, decodeAttribute, localName, packageParts, partXml, relationshipsOf, tagName, textContent, type XmlTokens } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

export interface Said {
  readonly author: string;
  readonly date: string;
  readonly text: string;
}
export interface Commented extends Said {
  /** The slide's part. */
  readonly slide: string;
  /** The box it is on, by its id in the file. */
  readonly shape: number | null;
  readonly settled: boolean;
  readonly answers: readonly Said[];
}

const attrOf = (t: XmlTokens, el: number, name: string): string => decodeAttribute(attributesOf(t, el).find((a) => localName(a.name) === name)?.raw ?? "");
const under = (t: XmlTokens, el: number, name: string): number[] => childElements(t, el).flatMap((k) => [...(localName(tagName(t, k)) === name ? [k] : []), ...under(t, k, name)]);
const childrenOf = (t: XmlTokens, el: number, name: string): number[] => childElements(t, el).filter((k) => localName(tagName(t, k)) === name);
function tokensOf(doc: OpenDocument, part: PartName): XmlTokens | null {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.tokens : null;
}

export const AUTHORS: RegExp = /\/(?:commentAuthors|authors)\d*\.xml$/u;
/** The people whom the deck lists for their comments, by their ids, whether these still stand or not. */
export function commentAuthors(doc: OpenDocument): ReadonlyMap<string, string> {
  return new Map(
    packageParts(doc).flatMap(({ name }) => {
      const t = AUTHORS.test(name) ? tokensOf(doc, name) : null;
      return t === null ? [] : childElements(t, t.root).map((el) => [attrOf(t, el, "id"), attrOf(t, el, "name")] as const);
    }),
  );
}

const wordsOf = (t: XmlTokens, el: number): string => {
  const body = childrenOf(t, el, "txBody")[0];
  if (body === undefined) return childrenOf(t, el, "text").map((x) => textContent(t, x)).join("");
  return childrenOf(t, body, "p").map((p) => under(t, p, "t").map((x) => textContent(t, x)).join("")).join("\n");
};

/** Each comment of the deck with its answers, slide by slide. `slides`: their parts. */
export function deckComments(doc: OpenDocument, slides: Iterable<string>): Commented[] {
  const names = commentAuthors(doc);
  return [...slides].flatMap((slide) =>
    relationshipsOf(doc, slide as PartName).flatMap((r) => {
      const t = r.part !== null && r.type.endsWith("/relationships/comments") ? tokensOf(doc, r.part) : null;
      if (t === null) return [];
      const said = (el: number): Said => ({ author: names.get(attrOf(t, el, "authorId")) ?? "", date: attrOf(t, el, "created") || attrOf(t, el, "dt"), text: wordsOf(t, el) });
      const all = childrenOf(t, t.root, "cm").map((el) => {
        const [parent] = under(t, el, "parentCm");
        const inside = childrenOf(t, el, "replyLst").flatMap((l) => childrenOf(t, l, "reply")).map(said);
        const shape = Number(under(t, el, "spMk").map((x) => attrOf(t, x, "id"))[0]);
        const settled = /^(?:resolved|closed)$/u.test(attrOf(t, el, "status"));
        return { ...said(el), key: `${attrOf(t, el, "authorId")} ${attrOf(t, el, "idx")}`, to: parent === undefined ? null : `${attrOf(t, parent, "authorId")} ${attrOf(t, parent, "idx")}`, inside, shape: Number.isInteger(shape) ? shape : null, settled };
      });
      const known = new Set(all.map((c) => c.key));
      return all.flatMap(({ key, to, inside, ...c }): Commented[] => {
        if (to !== null && to !== key && known.has(to)) return [];
        const answers = [...inside, ...all.filter((x) => x.to === key && x.key !== key).map(({ author, date, text }) => ({ author, date, text }))];
        return [{ ...c, slide, answers }];
      });
    }),
  );
}
