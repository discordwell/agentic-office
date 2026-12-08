// Where each header and footer story shows, in the words header-footer.md tags its lines with: "sections 1, 2 ·
// footer, first-page footer". Only what a section draws is named: Word draws a first-page part only in a section
// with Different First Page (w:titlePg), an even-page one only under Different Odd & Even Pages (ISO 29500 17.10.5,
// 17.10.1), and a part no section draws is left out of the folder (notes.ts).
import type { OpenDocument, PageKind } from "@agentic-office/contracts";
import type { OwnPages } from "@agentic-office/contracts/folder";
import type { PartName, StoryScope } from "@agentic-office/types";
import {
  attr,
  children,
  evenAndOddPages,
  firstPageSections,
  mainDocumentPart,
  namedPart,
  related,
  relationshipsOf,
  viewOf,
  type Named,
} from "../../../core/index.ts";

const KINDS: Readonly<Record<string, string>> = {
  default: "",
  first: "first-page ",
  even: "even-page ",
};

const REFERENCES: Readonly<Record<string, "hdr" | "ftr">> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

/**
 * Each header and footer story's sections and kinds, as the section properties name its part. A reference to a
 * first-page or even-page part that its section does not draw (no Different First Page there, or no Different Odd &
 * Even Pages) is counted for the story's number, as core/wml/stories.ts counts it, and named nowhere.
 */
class Placement {
  private readonly order = { hdr: [] as PartName[], ftr: [] as PartName[] };
  private readonly uses = new Map<StoryScope, { sections: number[]; kinds: string[] }>();
  private readonly n: Named;
  private readonly byId: ReadonlyMap<string, PartName | null>;
  private readonly own: OwnPages;

  constructor(n: Named, byId: ReadonlyMap<string, PartName | null>, own: OwnPages) {
    this.n = n;
    this.byId = byId;
    this.own = own;
  }

  /** One reference of section `section` to a header or footer part. */
  reference(c: number, section: number): void {
    const kind = REFERENCES[this.n.name[c] ?? ""];
    const part =
      kind === undefined ? null : (this.byId.get(attr(this.n, c, "r", "id") ?? "") ?? null);
    if (kind === undefined || part === null) return;
    if (!this.order[kind].includes(part)) this.order[kind].push(part);
    const page = attr(this.n, c, "w", "type") ?? "default";
    if (page === "first" && !this.own.first.includes(section)) return;
    if (page === "even" && !this.own.even) return;
    this.use(`${kind}${this.order[kind].indexOf(part) + 1}` as StoryScope, section, page);
  }

  /** A section that shows a story from the section before, which names no part of that kind itself. */
  follows(scope: StoryScope, section: number, pages: PageKind): void {
    this.use(scope, section, pages === "first" || pages === "even" ? pages : "default");
  }

  private use(scope: StoryScope, section: number, page: string): void {
    const u = this.uses.get(scope) ?? { sections: [], kinds: [] };
    const word = `${KINDS[page] ?? ""}${scope.startsWith("hdr") ? "header" : "footer"}`;
    if (!u.sections.includes(section)) u.sections.push(section);
    if (!u.kinds.includes(word)) u.kinds.push(word);
    this.uses.set(scope, u);
  }

  words(): Map<StoryScope, string> {
    const out = new Map<StoryScope, string>();
    for (const [scope, u] of this.uses) {
      const all = [...u.sections].sort((a, b) => a - b);
      const sections = `${all.length === 1 ? "section" : "sections"} ${all.join(", ")}`;
      out.set(scope, `${sections} · ${u.kinds.join(", ")}`);
    }
    return out;
  }
}

/**
 * The sections that show each header and footer part, and the kinds that name it, numbered as core/wml/stories.ts
 * numbers them: a section that shows the section before's (Word's Same as Previous) is among them, so the folder
 * shows which sections share it.
 */
export function placementOf(doc: OpenDocument): Map<StoryScope, string> {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  if (n === null) return new Map();
  const placement = new Placement(
    n,
    new Map(relationshipsOf(doc, main).map((r) => [r.id, r.part])),
    ownPagesOf(doc),
  );
  let section = 0;
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:sectPr" || n.name[n.t.parent[i] ?? -1] === "w:sectPrChange") continue;
    section++;
    for (const c of children(n, i)) placement.reference(c, section);
  }
  for (const s of viewOf(doc).stories)
    for (const p of s.shows ?? []) if (p.linked) placement.follows(s.scope, p.section, p.pages);
  return placement.words();
}

/** The page kinds the document gives their own header and footer: each section's first page, and even pages. */
export function ownPagesOf(doc: OpenDocument): OwnPages {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  const settings = namedPart(doc, related(relationshipsOf(doc, main), "settings"));
  return { first: n === null ? [] : firstPageSections(n), even: evenAndOddPages(settings) };
}
