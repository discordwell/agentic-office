// A deck's comments of either kind, each with its answers in their order, by the slide and the shapes it is on.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import { mainDocumentPart, partXml, relationshipsOf } from "../opc/index.ts";
import type { DeckModel } from "../pml/index.ts";
import { A, attr, descendants, int, isEl, kid, kids } from "../pml/xml.ts";
import { childElements, isElement, namespaceOf, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { AC, P, P15, P188, PARTS, type CommentKind } from "./names.ts";

/** A comment, or an answer to one. */
export interface DeckRemark {
  /** Its own id where the file gives it one; else its author's number and its own among that author's, "0.3". */
  readonly id: string;
  readonly author: string;
  /** As the file has it; "" for none. */
  readonly date: string;
  /** Its paragraphs, a line each. */
  readonly text: string;
  /** Its element, by its token in `part`. */
  readonly el: number;
}
export interface DeckThread extends DeckRemark {
  readonly kind: CommentKind;
  readonly slide: SlideKey;
  readonly part: PartName;
  /** The ids in the file of the shape it is on, the groups that hold it first; none for one on the slide. */
  readonly shapes: readonly number[];
  readonly settled: boolean;
  readonly answers: readonly DeckRemark[];
}

export const tokensOf = (doc: OpenDocument, part: string): XmlTokens | null => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.tokens : null;
};

/** The parts the comments of this kind of a slide stand in. */
export const commentParts = (doc: OpenDocument, slide: PartName, kind: CommentKind): PartName[] =>
  relationshipsOf(doc, slide).flatMap((r) => (r.type === PARTS[kind].comments && r.part !== null ? [r.part] : []));

/** Who wrote the comments of a kind, by the id a comment names them by. */
export function authorsOf(doc: OpenDocument, kind: CommentKind): ReadonlyMap<string, { readonly name: string; readonly el: number }> {
  const part = authorsPart(doc, kind);
  const t = part === null ? null : tokensOf(doc, part);
  if (t === null) return new Map();
  const [ns, local] = kind === "modern" ? [P188, "author"] : [P, "cmAuthor"];
  return new Map(kids(t, t.root, local, ns).map((el) => [attr(t, el, "id") ?? "", { name: attr(t, el, "name") ?? "", el }] as const));
}
export const authorsPart = (doc: OpenDocument, kind: CommentKind): PartName | null =>
  relationshipsOf(doc, mainDocumentPart(doc)).find((r) => r.type === PARTS[kind].authors)?.part ?? null;

function wordsOf(t: XmlTokens, el: number): string {
  const body = kid(t, el, "txBody", P188);
  if (body === undefined) return "";
  const said = (p: number): string => {
    let out = "";
    for (let i = p + 1; i < (t.pair[p] ?? p); i++) {
      if (!isElement(t, i)) continue;
      if (isEl(t, i, "t", A)) out += textContent(t, i);
      else if (isEl(t, i, "br", A)) out += "\n";
    }
    return out;
  };
  return kids(t, body, "p", A).map(said).join("\n");
}

function modern(doc: OpenDocument, slide: SlideKey, part: PartName, t: XmlTokens): DeckThread[] {
  const authors = authorsOf(doc, "modern");
  const remark = (el: number): DeckRemark => ({
    id: attr(t, el, "id") ?? "",
    author: authors.get(attr(t, el, "authorId") ?? "")?.name ?? "",
    date: attr(t, el, "created") ?? "",
    text: wordsOf(t, el),
    el,
  });
  return kids(t, t.root, "cm", P188).map((el): DeckThread => {
    const list = kid(t, el, "replyLst", P188);
    const shapes = childElements(t, el).flatMap((l) => childElements(t, l).flatMap((m) => (namespaceOf(t, m) === AC ? [int(attr(t, m, "id"))] : [])));
    return {
      ...remark(el),
      kind: "modern",
      slide,
      part,
      shapes: shapes.filter((id) => id !== null),
      settled: ["resolved", "closed"].includes(attr(t, el, "status") ?? ""),
      answers: list === undefined ? [] : kids(t, list, "reply", P188).map(remark),
    };
  });
}

function legacy(doc: OpenDocument, slide: SlideKey, part: PartName, t: XmlTokens): DeckThread[] {
  const authors = authorsOf(doc, "legacy");
  const name = (el: number): string => `${attr(t, el, "authorId") ?? ""}.${attr(t, el, "idx") ?? ""}`;
  const all = kids(t, t.root, "cm", P).map((el) => {
    const parent = descendants(t, el, "parentCm", P15)[0];
    const words = kid(t, el, "text", P);
    const remark: DeckRemark = {
      id: name(el),
      author: authors.get(attr(t, el, "authorId") ?? "")?.name ?? "",
      date: attr(t, el, "dt") ?? "",
      text: words === undefined ? "" : textContent(t, words),
      el,
    };
    return { remark, to: parent === undefined ? null : name(parent) };
  });
  const has = new Set(all.map((x) => x.remark.id));
  const answers = Map.groupBy(all.filter((x) => x.to !== null && has.has(x.to)), (x) => x.to);
  // An answer whose comment is gone stands for itself.
  return all.flatMap(({ remark, to }) =>
    to !== null && has.has(to) ? [] : [{ ...remark, kind: "legacy" as const, slide, part, shapes: [], settled: false, answers: (answers.get(remark.id) ?? []).map((x) => x.remark) }],
  );
}

/** Every comment of the deck, slide by slide. */
export function deckThreads(doc: OpenDocument, deck: Pick<DeckModel, "slides">): DeckThread[] {
  return deck.slides.flatMap((s) =>
    (["modern", "legacy"] as const).flatMap((kind) =>
      commentParts(doc, s.part, kind).flatMap((part) => {
        const t = tokensOf(doc, part);
        return t === null ? [] : (kind === "modern" ? modern : legacy)(doc, s.key, part, t);
      }),
    ),
  );
}
