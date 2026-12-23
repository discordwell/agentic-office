// The stories of a document and the parts that hold them: the body, each header and footer the section
// properties name, the footnotes, the endnotes and the comments, found through the main part's relationships.
import type { OpenDocument, StoryPlace } from "@agentic-office/contracts";
import type { PartName, StoryScope } from "@agentic-office/types";
import { mainDocumentPart, packagePart, relationshipsOf, type Relationship } from "../opc/index.ts";
import { printedPart, printWords } from "../pdf/pictures/index.ts";
import { readDeckTheme, readNumbering, readStyles, readThemeFontLang } from "../styles/index.ts";
import { blockReader, readBlocks, type BlockReader } from "./blocks.ts";
import { asideEntries, readComments } from "./comments.ts";
import { FieldReader } from "./fields.ts";
import type { CommentInfo, Story, WBlock, WDoc } from "./model.ts";
import { attr, child, children, nameElements, relTypeIs, type Named } from "./names.ts";
import { noteNumbers } from "./notes.ts";
import { editingRestricted, evenAndOddPages, hyphenated, placesOf } from "./sections.ts";

/** A part's elements named, or null when the package lacks it or it is not XML. */
export function namedPart(doc: OpenDocument, name: PartName | null): Named | null {
  if (name === null) return null;
  const xml = packagePart(doc, name)?.xml ?? null;
  return xml === null ? null : nameElements(xml.tokens);
}

function targets(rels: readonly Relationship[]): Map<string, string> {
  return new Map(rels.map((r) => [r.id, r.target]));
}

/** The part a relationship of this kind names, the first when there are several, or null. */
export function related(
  rels: readonly Relationship[],
  kind: Parameters<typeof relTypeIs>[1],
): PartName | null {
  return rels.find((r) => relTypeIs(r.type, kind) && r.part !== null)?.part ?? null;
}

function reader(doc: OpenDocument, part: PartName, n: Named, sheet: WDoc["sheet"]): BlockReader {
  const rels = relationshipsOf(doc, part);
  const colours = (id: string): string | null => {
    const file = rels.find((r) => r.id === id)?.part ?? null;
    const inks = file === null ? null : printedPart(doc, file);
    return inks === null ? null : printWords(inks);
  };
  return blockReader(n, sheet, targets(rels), new FieldReader(n), colours);
}

function story(
  scope: StoryScope,
  part: PartName,
  r: BlockReader,
  blocks: readonly WBlock[],
  shows?: readonly StoryPlace[],
): Story {
  return {
    scope,
    part,
    named: r.n,
    rels: r.ctx.rels,
    blocks,
    counted: r.counted,
    ...(shows === undefined ? {} : { shows }),
  };
}

/** Header and footer parts in the order the section properties first name them. */
function headerFooterParts(
  n: Named,
  rels: readonly Relationship[],
): { readonly hdr: PartName[]; readonly ftr: PartName[] } {
  const byId = new Map(rels.map((r) => [r.id, r.part]));
  const hdr: PartName[] = [];
  const ftr: PartName[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i];
    if (name !== "w:headerReference" && name !== "w:footerReference") continue;
    const part = byId.get(attr(n, i, "r", "id") ?? "") ?? null;
    const list = name === "w:headerReference" ? hdr : ftr;
    if (part !== null && !list.includes(part)) list.push(part);
  }
  return { hdr, ftr };
}

function partStories(
  doc: OpenDocument,
  parts: readonly PartName[],
  prefix: "hdr" | "ftr",
  sheet: WDoc["sheet"],
  places: ReadonlyMap<PartName, StoryPlace[]>,
): Story[] {
  const out: Story[] = [];
  for (const [k, part] of parts.entries()) {
    const n = namedPart(doc, part);
    if (n === null || n.name[n.t.root] !== `w:${prefix}`) continue;
    const r = reader(doc, part, n, sheet);
    const shows = places.get(part) ?? [];
    out.push(story(`${prefix}${k + 1}`, part, r, readBlocks(r, n.t.root), shows));
  }
  return out;
}

/** Every footnote or endnote that is not a separator, in part order, as one story. */
function noteStory(
  doc: OpenDocument,
  part: PartName | null,
  kind: "fn" | "en",
  sheet: WDoc["sheet"],
): Story | null {
  const n = namedPart(doc, part);
  const root = kind === "fn" ? "w:footnotes" : "w:endnotes";
  if (part === null || n === null || n.name[n.t.root] !== root) return null;
  const r = reader(doc, part, n, sheet);
  const blocks: WBlock[] = [];
  const el = kind === "fn" ? "w:footnote" : "w:endnote";
  for (const c of children(n, n.t.root)) {
    if (n.name[c] !== el) continue;
    const type = attr(n, c, "w", "type") ?? "normal";
    if (type !== "normal") continue;
    r.note = attr(n, c, "w", "id") ?? "";
    blocks.push(...readBlocks(r, c));
  }
  r.note = null;
  return story(kind, part, r, blocks);
}

function commentStory(
  doc: OpenDocument,
  rels: readonly Relationship[],
  sheet: WDoc["sheet"],
): { readonly story: Story | null; readonly comments: ReadonlyMap<string, CommentInfo> } {
  const part = related(rels, "comments");
  const n = namedPart(doc, part);
  if (part === null || n === null || n.name[n.t.root] !== "w:comments")
    return { story: null, comments: new Map() };
  const r = reader(doc, part, n, sheet);
  const extended = namedPart(doc, related(rels, "commentsExtended"));
  const ids = namedPart(doc, related(rels, "commentsIds"));
  const comments = readComments(r, extended, ids, asideEntries(doc));
  const blocks = [...comments.values()].flatMap((c) => c.blocks);
  return { story: story("cmt", part, r, blocks), comments };
}

/** Reads every story of the document. Pure; the caller caches it per document. */
export function readStories(doc: OpenDocument): WDoc {
  const main = mainDocumentPart(doc);
  const rels = relationshipsOf(doc, main);
  const theme = readDeckTheme(namedPart(doc, related(rels, "theme")));
  const linkColor = theme?.colors.get("hlink");
  const settings = namedPart(doc, related(rels, "settings"));
  const fontLang = readThemeFontLang(settings);
  const sheet = {
    ...readStyles(namedPart(doc, related(rels, "styles")), theme?.fonts ?? null, fontLang),
    ...(linkColor === undefined ? {} : { linkColor }),
  };
  const numbering = readNumbering(namedPart(doc, related(rels, "numbering")));
  const n = namedPart(doc, main);
  const stories: Story[] = [];
  let comments: ReadonlyMap<string, CommentInfo> = new Map();
  const body = n === null ? -1 : child(n, n.t.root, "w:body");
  if (n !== null && body >= 0) {
    const r = reader(doc, main, n, sheet);
    stories.push(story("body", main, r, readBlocks(r, body)));
    const { hdr, ftr } = headerFooterParts(n, rels);
    const places = placesOf(n, rels, evenAndOddPages(settings));
    stories.push(
      ...partStories(doc, hdr, "hdr", sheet, places),
      ...partStories(doc, ftr, "ftr", sheet, places),
    );
    for (const [kind, rel] of [
      ["fn", "footnotes"],
      ["en", "endnotes"],
    ] as const) {
      const s = noteStory(doc, related(rels, rel), kind, sheet);
      if (s !== null) stories.push(s);
    }
    const c = commentStory(doc, rels, sheet);
    if (c.story !== null) stories.push(c.story);
    comments = c.comments;
  }
  return {
    sheet,
    numbering,
    stories,
    comments,
    noteNumbers: noteNumbers(stories),
    restricted: editingRestricted(settings),
    hyphenated: hyphenated(settings),
  };
}
