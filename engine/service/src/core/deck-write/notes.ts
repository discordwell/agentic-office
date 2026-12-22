// A notes slide for a slide that has none: ppt/notesSlides/notesSlideN.xml with the notes master's slide-image and
// body placeholders and no local properties, related to the slide and to the notes master, and the slide related to
// it. N is one above every number the package and the proposal used. A deck with no notes master gets one with its
// first notes.
import type { RefusalReason } from "@agentic-office/contracts";
import type { InsertParagraphs, OpId, PartName } from "@agentic-office/types";
import { nextPartName } from "../opc/edits.ts";
import { markupIn } from "../ops/text.ts";
import { coreProps } from "../pml/core-props.ts";
import { addNotesMaster } from "../starters/notes-master.ts";
import { NOTES_PLACES } from "../starters/pptx-master.ts";
import { newEl, RPR_ATTRS, withAttr } from "./el.ts";
import { linkedNew, PartLinks } from "./links.ts";
import { written } from "./marks.ts";
import { newParagraph } from "./newpara.ts";
import { emptyPara, paraText, writePara } from "./para.ts";
import { relType } from "./parts.ts";
import { langNamed } from "./shapes/add.ts";
import type { Unit } from "./units.ts";
import type { DeckWork, NewNotes } from "./work.ts";

const NOTES_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
};
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

function placeholder(id: number, name: string, ph: string, body: string): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp>`
  );
}

/** The notes slide's part text, its body holding the paragraphs' XML. */
export function notesXml(
  paragraphs: readonly string[],
  image: number | null,
  body: number | null,
): string {
  const idx = (n: number | null): string => (n === null || n === 0 ? "" : ` idx="${n}"`);
  return (
    `${DECL}<p:notes xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    placeholder(2, "Slide Image Placeholder 1", `type="sldImg"${idx(image)}`, "") +
    placeholder(
      3,
      "Notes Placeholder 2",
      `type="body"${idx(body)}`,
      `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs.join("")}</p:txBody>`,
    ) +
    "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"
  );
}

/** Plans the paragraphs of a new notes slide; the part is written when the batch compiles. */
export function addNotes(
  w: DeckWork,
  u: Unit,
  op: InsertParagraphs,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (u.kind !== "notes")
    return { code: "core_fault", guard: "post_write_check", id: `notes of {${u.anchor}}` };
  const had: NewNotes = w.notes.get(u.slide.key) ?? {
    op: id,
    slide: u.slide,
    paragraphs: [],
    anchors: [],
  };
  const paragraphs = [...had.paragraphs];
  const anchors = [...had.anchors];
  // In the language of the slide's words, else the file's, as PowerPoint marks every run it writes; else unmarked.
  const lang = langNamed(w, u.slide.part) ?? coreProps(w.state.doc)?.language ?? null;
  const end = lang === null ? null : withAttr(newEl("a:endParaRPr"), "lang", lang, RPR_ATTRS);
  const marked = end === null ? null : emptyPara("a:", null, end);
  for (const [j, np] of op.paragraphs.entries()) {
    const level = np.level ?? 1;
    if (!Number.isInteger(level) || level < 1 || level > 9)
      return { code: "level_out_of_range", anchor: u.anchor, level, max: 9 };
    const path = `ops[${index}].paragraphs[${j}].text`;
    const markup = markupIn(np.text, index, path, true, "");
    if (markup !== null) return markup;
    const nw = written(w, np.text, path, null);
    if (!nw.ok) return nw.reason;
    const para = newParagraph(w, "a:", nw.value.text, nw.value.marks, level, { kind: "copy", para: marked });
    paragraphs.push({ para, links: nw.value.links ?? [] });
    const anchor = w.mint(id);
    anchors.push(anchor);
    w.facts.made.push({
      op: id,
      anchor,
      kind: "paragraph",
      slide: w.slideNumber(u.slide),
      label: paraText(para),
      from: null,
    });
    w.declare({ op: id, anchor, kind: "paragraph", text: paraText(para), box: null, level });
  }
  w.notes.set(u.slide.key, { op: had.op, slide: u.slide, paragraphs, anchors });
  return null;
}

/** The notes master the batch's new notes slides relate to, with the `idx` of its two places. */
interface NotesHome {
  readonly part: PartName;
  readonly image: number | null;
  readonly body: number | null;
}

function homeOf(w: DeckWork): NotesHome {
  const { deck } = w.state;
  if (deck.notesMaster === null) return { part: addNotesMaster(w.plan, deck), ...NOTES_PLACES };
  const { part, placeholders } = deck.notesMaster;
  const at = (type: string): number | null => placeholders.find((p) => p.type === type)?.idx ?? null;
  return { part, image: at("sldImg"), body: at("body") };
}

/** Writes a new notes slide into the plan: its part, its relationships both ways, its content type. */
function writeOne(w: DeckWork, n: NewNotes, home: NotesHome, taken: Set<string>): void {
  const name = nextPartName(w.state.doc, "/ppt/notesSlides/", "notesSlide", "xml", [
    ...w.ctx.usedParts,
    ...taken,
  ]);
  taken.add(name);
  w.plan.relate(name, relType("notesMaster"), { part: home.part });
  w.plan.relate(name, relType("slide"), { part: n.slide.part });
  const links = new PartLinks(w, name, true);
  const xml = n.paragraphs.map((x) => writePara(linkedNew(() => links, x.para, x.links)));
  w.plan.add(name, notesXml(xml, home.image, home.body), NOTES_TYPE);
  w.plan.relate(n.slide.part, relType("notesSlide"), { part: name });
}

/** Writes the batch's new notes slides into the plan. */
export function writeNotes(w: DeckWork): void {
  if (w.notes.size === 0) return;
  const home = homeOf(w);
  const taken = new Set<string>();
  for (const n of w.notes.values()) writeOne(w, n, home, taken);
}
