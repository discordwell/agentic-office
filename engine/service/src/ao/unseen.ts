// What a Word file holds that its folder's lines do not show, for ao find: a header or footer no page prints, a shape's
// alt text and a picture's its line cuts short, WordArt's and a watermark's words, a field's code, and the words of
// every other part (its own properties, a chart, a diagram, other programs' data, the list of the people who
// commented). With no folder, each story's paragraphs too.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, StoryScope } from "@agentic-office/types";
import { altWhole } from "@agentic-office/contracts/marks";
import { picturesOf } from "../core/constructs/alt.ts";
import { packageParts, readDocument, viewOf, type Named } from "../core/index.ts";
import { attributesOf, decodeAttribute, textContent, TOKEN } from "../core/xml/index.ts";
import { placementOf } from "../folder/docx/render/placement.ts";

/** Some words of the file and the place that holds them, "a picture's alt text (word/document.xml)". */
export interface Held {
  readonly where: string;
  readonly text: string;
}

const bare = (part: PartName): string => part.replace(/^\//u, "");
/** A story's lines the folder shows, by its scope; a header's or footer's only where some section prints it. */
const STORIES: Readonly<Record<string, string>> = {
  body: "the body",
  fn: "a footnote",
  en: "an endnote",
  cmt: "a comment",
};

interface Shown {
  readonly part: PartName;
  readonly scope: StoryScope;
  readonly where: string;
  readonly named: Named;
  /** The alt text of each picture whose line shows it to its end, by the picture's element. */
  readonly alts: ReadonlyMap<number, string>;
}

/** The alt texts a story's lines show to their end, by their pictures' elements. */
const altsShown = (doc: OpenDocument, scope: StoryScope): ReadonlyMap<number, string> =>
  new Map(
    (viewOf(doc).stories.find((s) => s.scope === scope)?.blocks ?? [])
      .flatMap((b) => picturesOf(b.source))
      .filter((p) => altWhole(p.alt))
      .map((p) => [p.el, p.alt]),
  );

/** Whether `text`, in element i, is the alt text its picture's line shows. */
function onLine({ named: { t }, alts }: Shown, i: number, text: string): boolean {
  if (alts.size === 0) return false;
  for (let at = i; at >= 0; at = t.parent[at] ?? -1) if (alts.get(at) === text.trim()) return true;
  return false;
}

/** The stories the folder shows, and the header and footer parts no section prints. */
function storiesOf(doc: OpenDocument): { readonly shown: Shown[]; readonly idle: Set<PartName> } {
  const printed = placementOf(doc);
  const shown: Shown[] = [];
  const idle = new Set<PartName>();
  for (const s of readDocument(doc).stories) {
    const kind = s.scope.startsWith("hdr") ? "a header" : "a footer";
    const where = STORIES[s.scope] ?? (printed.has(s.scope) ? kind : null);
    if (where === null) idle.add(s.part);
    else shown.push({ part: s.part, scope: s.scope, where, named: s.named, alts: altsShown(doc, s.scope) });
  }
  return { shown, idle };
}

type Said = readonly [what: string, text: string];

/** The value of an element's attribute `local`, whatever its prefix; "" for none. */
function valueOf(n: Named, i: number, local: string): string {
  const a = attributesOf(n.t, i).find((x) => x.name.replace(/^.*:/u, "") === local);
  return a === undefined ? "" : decodeAttribute(a.raw);
}

/** An element's words that the folder's lines leave out. */
function leftOut(n: Named, i: number): Said[] {
  const name = n.name[i] ?? "";
  if (name === "wp:docPr")
    return ["descr", "title"].map((a) => ["a picture's or shape's alt text", valueOf(n, i, a)]);
  if (name === "v:textpath") return [["the words of WordArt or a watermark", valueOf(n, i, "string")]];
  if (name.startsWith("v:")) return [["a picture's or shape's alt text", valueOf(n, i, "alt")]];
  if (name === "w:instrText" || name === "w:delInstrText")
    return [["a field's code", textContent(n.t, i)]];
  if (name === "w:fldSimple") return [["a field's code", valueOf(n, i, "instr")]];
  return [];
}

/** An element's words that a ↳ line shows: what a pending change deletes, and whose a change or a comment is. */
const attached = (n: Named, i: number): Said[] => [
  ...(n.name[i] === "w:delText" ? [["words a tracked change deletes", textContent(n.t, i)] as const] : []),
  ["the author of a change or a comment", valueOf(n, i, "author")],
];

function insideStory(s: Shown, read: (n: Named, i: number) => Said[]): Held[] {
  const out: Held[] = [];
  for (let i = 0; i < s.named.t.count; i++) {
    if (s.named.t.kind[i] !== TOKEN.start && s.named.t.kind[i] !== TOKEN.empty) continue;
    for (const [what, text] of read(s.named, i))
      if (text.trim() !== "" && !onLine(s, i, text)) out.push({ where: `${what} (${bare(s.part)})`, text });
  }
  return out;
}

/** Parts that hold no words of the document's: how it is stored, its styles, fonts and colours. */
const PLUMBING =
  /\.rels$|\[Content_Types\]|\/(?:styles\w*|numbering|fontTable|webSettings|theme\/[^/]+)\.xml$/u;
/** An element whose end ends a paragraph or a value; other tags stand inside one. */
const ENDS = /<\/(?:\w+:)?(?:p|v|pt|si|lpwstr|title|subject|creator|keywords|description|category|lastModifiedBy)>/gu;
const ENTITIES = /&(?:#x?[\da-f]+|\w+);/giu;
const OWN = /\/(?:customXml|docProps)\/|\/people\.xml$/u;

/** A part's words, a paragraph or value each; of a part of data, its attributes' values too. */
function wordsOfPart(name: string, xml: string): string[] {
  const values = OWN.test(name)
    ? [...xml.matchAll(/\s(?!xmlns)[\w:.-]+="([^"]*)"/gu)].map((m) => m[1] ?? "")
    : [];
  const cut = OWN.test(name) ? xml.replace(/<[^>]*>/gu, "\n") : xml.replace(ENDS, "\n");
  return [...cut.replace(/<[^>]*>/gu, "").split("\n"), ...values]
    .map((t) => (ENTITIES.test(t) ? decodeAttribute(t) : t).trim())
    .filter((t) => t !== "");
}

/** The file's words its folder does not show. */
export function wordsOutside(doc: OpenDocument): Held[] {
  const { shown, idle } = storiesOf(doc);
  const read = new Set(shown.map((s) => s.part));
  const parts = packageParts(doc).flatMap((p): Held[] => {
    if (p.xml === null || read.has(p.name) || PLUMBING.test(p.name)) return [];
    const where = idle.has(p.name)
      ? `a header or footer no page prints (${bare(p.name)})`
      : `${bare(p.name)}, not in the folder`;
    return wordsOfPart(p.name, p.xml.text).map((text) => ({ where, text }));
  });
  return [...shown.flatMap((s) => insideStory(s, leftOut)), ...parts];
}

/** What the folder's lines would show of each story, where there is no folder to read. */
export function wordsShown(doc: OpenDocument): Held[] {
  const { shown } = storiesOf(doc);
  const where = new Map(shown.map((s) => [s.scope, `${s.where} (${bare(s.part)})`]));
  const lines = viewOf(doc).stories.flatMap((s) => {
    const at = where.get(s.scope);
    return at === undefined
      ? []
      : s.blocks.flatMap(({ body: b }): Held[] => {
          if (b.k === "text") return [{ where: at, text: b.text }];
          return b.k !== "opaque"
            ? []
            : [...(b.alt === undefined ? [] : [b.alt]), ...(b.words ?? [])].map((text) => ({ where: at, text }));
        });
  });
  return [...lines, ...shown.flatMap((s) => insideStory(s, attached))];
}
