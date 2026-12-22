// A header or footer a section is given new, as Word's Insert > Header makes one where the section has none: a part of
// one empty paragraph in the Header or Footer style, related from the main part, its reference in the section's
// properties. No revision can record a reference (CT_SectPrBase, which w:sectPrChange holds, has none), so the part
// is written untracked in either mode, as Word writes it; words a later write types in it are tracked as any header's.
// Different First Page turned on gives each kind the section draws a blank first-page part where none would show, as
// Word's box blanks the first page.
import type { NewStory, OpId, PartName, SetSection } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { markupAt } from "../constructs/xml.ts";
import { nextPartName, relationshipsOf, XML_DECLARATION } from "../opc/index.ts";
import type { Definition } from "../styles/define.ts";
import type { StyleSheet } from "../styles/index.ts";
import { partsAt, setupOf, type Named } from "../wml/index.ts";
import type { HdrFtr } from "./section-own.ts";
import type { Context } from "./targets.ts";
import type { Writer } from "./writer.ts";

/** One part the section is given: which, for which pages, and its paragraph's style id. */
export interface MadeStory {
  readonly which: HdrFtr;
  readonly kind: "default" | "first";
  readonly style: string;
}

const WORDS: Readonly<Record<HdrFtr, string>> = { hdr: "header", ftr: "footer" };
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const whichOf = (s: NewStory): HdrFtr => (s.which === "header" ? "hdr" : "ftr");
const kindOf = (s: NewStory): MadeStory["kind"] => (s.pages === "first" ? "first" : "default");

/** Word's own Header or Footer style, as a file that defines none is given it, for text `across` twentieths wide. */
export function marginStyleXml(sheet: StyleSheet, id: "Header" | "Footer", across: number): string {
  const normal = sheet.defaultParagraph;
  const base = normal === null ? "" : `<w:basedOn w:val="${normal}"/>`;
  const tabs = `<w:tabs><w:tab w:val="center" w:pos="${Math.round(across / 2)}"/><w:tab w:val="right" w:pos="${across}"/></w:tabs>`;
  return `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id.toLowerCase()}"/>${base}<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr>${tabs}<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>`;
}

/**
 * The id of the file's Header or Footer style, by Word's built-in name, or one `defines` adds as Word defines it: on
 * the default paragraph style, no space after, single lines, centre and right tab stops at the middle and the right
 * edge of the section's text.
 */
function styleOf(c: Context, which: HdrFtr, across: number, defines: Definition[]): string {
  const name = WORDS[which];
  for (const [id, s] of c.wdoc.sheet.byId)
    if (s.type === "paragraph" && (s.name?.toLowerCase() === name || id.toLowerCase() === name))
      return id;
  const id = which === "hdr" ? "Header" : "Footer";
  if (!defines.some((d) => d.k === "style" && d.id === id))
    defines.push({ k: "style", id, xml: marginStyleXml(c.wdoc.sheet, id, across) });
  return id;
}

/**
 * The parts section properties `sect` of `n` is given by `op`: each `make` asks, in its order, then the blank first
 * pages Different First Page turned on leaves; and whether the section ends with Different First Page (null: as it
 * was). A problem and the words to send instead where a kind asked is one the section names already.
 */
export function madeStories(
  c: Context,
  at: { readonly n: Named; readonly part: PartName; readonly sect: number },
  section: number,
  op: SetSection,
  defines: Definition[],
):
  | { readonly stories: readonly MadeStory[]; readonly firstPage: boolean | null }
  | { readonly problem: readonly [string, string] } {
  const { parts, own } = partsAt(at.n, relationshipsOf(c.state.doc, at.part), at.sect);
  const asked = op.make ?? [];
  const setup = setupOf(at.n, at.sect);
  const was = setup.firstPage;
  const firstAsked = asked.some((s) => s.pages === "first");
  if (firstAsked && op.firstPage === false)
    return { problem: ["a first-page header or footer needs Different First Page", "firstPage"] };
  const now = op.firstPage ?? (firstAsked ? true : was);
  for (const s of asked)
    if (own.has(`${whichOf(s)} ${kindOf(s)}`)) {
      const page = s.pages === "first" ? "first-page " : "";
      return {
        problem: [
          `section ${section} has its own ${page}${s.which}`,
          "its words written in that header or footer",
        ],
      };
    }
  const across = setup.width - setup.margins.left - setup.margins.right;
  const stories: MadeStory[] = asked.map((s) => ({
    which: whichOf(s),
    kind: kindOf(s),
    style: styleOf(c, whichOf(s), across, defines),
  }));
  if (now && !was)
    for (const which of ["hdr", "ftr"] as const) {
      const made = (kind: string): boolean =>
        stories.some((s) => s.which === which && s.kind === kind);
      const shows = parts.has(`${which} default`) || made("default");
      if (shows && !parts.has(`${which} first`) && !made("first"))
        stories.push({ which, kind: "first", style: styleOf(c, which, across, defines) });
    }
  return { stories, firstPage: now === was ? null : now };
}

/**
 * Each made part written beside the main part, related from it, its paragraph declared by a new anchor in the effect;
 * the references the section's properties gain, as markup beside `sect` of `n`.
 */
export function writeMade(
  w: Writer,
  op: OpId,
  stories: readonly MadeStory[],
  at: { readonly n: Named; readonly sect: number; readonly part: PartName },
  from: number,
): string {
  if (stories.length === 0) return "";
  const s = w.constructs;
  if (s === null) throw new RangeError("a new header needs the construct writer");
  const m = markupAt(at.n, at.sect);
  const dir = at.part.slice(0, at.part.lastIndexOf("/") + 1);
  return stories
    .map((story, k) => {
      const word = WORDS[story.which];
      const part = nextPartName(s.host.state.doc, dir, word, "xml", s.made);
      s.made.add(part.toLowerCase());
      const id = s.rels.next(at.part);
      const root = story.which === "hdr" ? "w:hdr" : "w:ftr";
      s.fresh.push({
        part,
        text: `${XML_DECLARATION}<${root} xmlns:w="${W}" xmlns:r="${R}"><w:p><w:pPr><w:pStyle w:val="${story.style}"/></w:pPr></w:p></${root}>`,
      });
      s.registry.push({
        source: at.part,
        fresh: [{ name: part, rel: `${R}/${word}`, type: `${ML}.${word}+xml`, id }],
      });
      const anchor = mintForOp(w.ctx.proposal, op, from + k, w.issued);
      w.issued.add(anchor);
      w.effect.made.push({ op, part, anchor });
      const ref = story.which === "hdr" ? "headerReference" : "footerReference";
      return m.tag(
        ref,
        [
          ["w:type", story.kind],
          ["r:id", id],
        ],
        true,
      );
    })
    .join("");
}
