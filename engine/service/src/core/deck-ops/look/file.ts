// set_file: the properties a file's reader and an accessibility checker read, the title, author and language in
// docProps/core.xml, and the language as the proofing language of every run of the slides, their notes, the layouts,
// the masters and the charts, so a screen reader speaks the text in it. A run with no a:rPr gains one; every a:rPr,
// a:endParaRPr and list level's a:defRPr takes the tag. A deck with no core.xml, as `ao new` makes one, gets the part
// as PowerPoint writes it (compile.ts).
// The slide size (slide-size.ts) and the footer (footer.ts) need no core.xml.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, PartName, StyleOp } from "@agentic-office/types";
import { emptyPropertyPart, partXml } from "../../opc/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { readEl, RPR_ATTRS, withAttr, writeEl } from "../../deck-write/el.ts";
import { CORE_PART as CORE, DC } from "../../pml/core-props.ts";
import type { DeckModel } from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { elementRange, isElement, localName, namespaceOf, tagName } from "../../xml/access.ts";
import { escapeText } from "../../xml/escape.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../../xml/tokenize.ts";
import { footerTo } from "./footer.ts";
import { slideSizeFact, slideSizeSplices, type SlideSize } from "./slide-size.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

type SetFile = Extract<StyleOp, { op: "set_file" }>;

const TAGGED: ReadonlySet<string> = new Set(["rPr", "endParaRPr", "defRPr"]);

/** The splice that gives dc:`local` the text `value`, written before the root's end tag when it has none. */
function coreSplice(t: XmlTokens, local: string, value: string): XmlSplice {
  const el = kid(t, t.root, local, DC);
  const text = escapeText(value);
  if (el !== undefined) {
    const name = tagName(t, el);
    return { ...elementRange(t, el), text: `<${name}>${text}</${name}>` };
  }
  const dc = prefixFor(t, DC);
  const name = dc === null ? local : `${dc}:${local}`;
  const open = dc === null ? `<${name} xmlns="${DC}">` : `<${name}>`;
  const end = elementRange(t, t.root).to - `</${tagName(t, t.root)}>`.length;
  return { from: end, to: end, text: `${open}${text}</${name}>` };
}

/** Every proofing language tag of a slide or notes part set to `lang`, a run with none given an a:rPr. */
function langSplices(t: XmlTokens, lang: string): XmlSplice[] {
  const a = prefixFor(t, A);
  const pfx = a === null ? "" : `${a}:`;
  const out: XmlSplice[] = [];
  const last = t.pair[t.root] ?? t.root;
  for (let el = t.root + 1; el < last; el++) {
    if (!isElement(t, el) || namespaceOf(t, el) !== A) continue;
    const local = localName(tagName(t, el));
    if (TAGGED.has(local))
      out.push({
        ...elementRange(t, el),
        text: writeEl(withAttr(readEl(t, el), "lang", lang, RPR_ATTRS)),
      });
    else if (
      (local === "r" || local === "fld") &&
      t.kind[el] === TOKEN.start &&
      kid(t, el, "rPr", A) === undefined
    ) {
      const at = t.start[el + 1] ?? elementRange(t, el).from;
      out.push({ from: at, to: at, text: `<${pfx}rPr lang="${lang}"/>` });
    }
  }
  return out;
}

/**
 * The parts whose runs a reader speaks: slides and their notes, and the layouts, masters and charts whose text they
 * show or inherit; a chart's text properties are a:rPr, a:endParaRPr and a:defRPr too.
 */
function spokenParts(deck: DeckModel): PartName[] {
  return [
    ...deck.slides.flatMap((s) => [s.part, ...(s.notes === null ? [] : [s.notes.part])]),
    ...deck.masters.flatMap((m) => [m.part, ...m.layouts.map((l) => l.part)]),
    ...(deck.notesMaster === null ? [] : [deck.notesMaster.part]),
    ...deck.kept.filter((k) => k.kind === "chart").map((k) => k.part),
  ];
}

/** The size's splices; each slide piece that takes its box from its layout or master moves with them, so it is named. */
function sizeTo(w: LookWork, to: SlideSize, op: OpId): void {
  const { deck } = w.state;
  for (const [part, list] of slideSizeSplices(deck, to, (p) => w.d.plan.tokens(p)))
    for (const s of list) w.splice(part, s);
  for (const slide of deck.slides)
    slide.pieces.forEach((p, k) => {
      const anchor =
        p.boxFrom === "layout" || p.boxFrom === "master" ? anchorAt(w, slide, [k]) : null;
      if (anchor !== null) w.d.declare({ op, anchor, kind: "piece", text: null, box: null });
    });
  w.facts.deckWide.push(slideSizeFact(deck, to));
}

export function planFile(w: LookWork, op: SetFile, index: number): RefusalReason | null {
  if (w.d.bodies.size > 0 || w.restacks.size > 0)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].file`,
          problem: "file beside ops that change text or order",
          expected: "the file op in a call of its own",
          didYouMean: null,
        },
      ],
    };
  const { deck } = w.state;
  const footer = op.footer === undefined ? null : footerTo(w, op.footer, w.opId(index), index);
  if (footer !== null) return footer;
  if (op.size !== undefined) sizeTo(w, op.size, w.opId(index));
  if (op.title === undefined && op.author === undefined && op.language === undefined) return null;
  const core = partXml(w.state.doc, CORE);
  const t = core === undefined ? emptyPropertyPart(CORE) : core.ok ? core.xml.tokens : null;
  if (t === null)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].file`,
          problem: "this deck's docProps/core.xml does not read as XML",
          expected: "a deck whose core properties read, as PowerPoint writes them",
          didYouMean: null,
        },
      ],
    };
  const set: [string, string | undefined][] = [
    ["title", op.title],
    ["creator", op.author],
    ["language", op.language],
  ];
  for (const [local, value] of set)
    if (value !== undefined) w.splice(CORE, coreSplice(t, local, value));
  const lang = op.language;
  if (lang !== undefined)
    for (const part of spokenParts(deck))
      for (const s of langSplices(w.d.plan.tokens(part), lang)) w.splice(part, s);
  w.facts.deckWide.push(
    [
      op.title === undefined ? null : `file title "${op.title}"`,
      op.author === undefined ? null : `author "${op.author}"`,
      lang === undefined
        ? null
        : `language ${lang}, the file's and every run's of the slides, notes, layouts, masters and charts`,
    ]
      .filter((x) => x !== null)
      .join(" · "),
  );
  return null;
}
