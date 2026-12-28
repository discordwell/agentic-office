// set_file: the properties a file's reader and an accessibility checker read, the title, author and language in
// docProps/core.xml, and the language as the proofing language of the deck's words (file-language.ts). A deck with no
// core.xml, as `ao new` makes one, gets the part as PowerPoint writes it (compile.ts).
// The slide size (slide-size.ts) and a starter deck's look (starter-look.ts) need no core.xml.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, StyleOp } from "@agentic-office/types";
import { emptyPropertyPart, partXml, propertiesPart } from "../../opc/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { coreProps, DC } from "../../pml/core-props.ts";
import { kid } from "../../pml/xml.ts";
import { elementRange, tagName } from "../../xml/access.ts";
import { escapeText } from "../../xml/escape.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { languageSplices } from "./file-language.ts";
import { planLook } from "./starter-look.ts";
import { slideSizeFact, slideSizeSplices, type SlideSize } from "./slide-size.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

type SetFile = Extract<StyleOp, { op: "set_file" }>;

/** The splice that gives dc:`local` the text `value`, written before the root's end tag when it has none. */
export function coreSplice(t: XmlTokens, local: string, value: string): XmlSplice {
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
  if (op.size !== undefined) sizeTo(w, op.size, w.opId(index));
  const unlooked = op.look === undefined ? null : planLook(w, op.look, index);
  if (unlooked !== null) return unlooked;
  if (op.title === undefined && op.author === undefined && op.language === undefined) return null;
  const part = propertiesPart(w.state.doc, "core");
  const core = partXml(w.state.doc, part);
  const t = core === undefined ? emptyPropertyPart(part) : core.ok ? core.xml.tokens : null;
  if (t === null)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].file`,
          problem: `this deck's ${part.slice(1)} does not read as XML`,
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
    if (value !== undefined) w.splice(part, coreSplice(t, local, value));
  const lang = op.language;
  if (lang !== undefined) {
    const asked = [lang, coreProps(w.state.doc)?.language ?? null] as const;
    for (const [part, splices] of languageSplices(deck, (p) => w.d.plan.tokens(p), asked, op.allWords === true))
      for (const s of splices) w.splice(part, s);
  }
  w.facts.deckWide.push(
    [
      op.title === undefined ? null : `file title "${op.title}"`,
      op.author === undefined ? null : `author "${op.author}"`,
      lang === undefined
        ? null
        : `language ${lang}, the file's and ${op.allWords === true ? "every run's" : "each run's in the deck's main language"} of the slides, notes, layouts, masters and charts`,
    ]
      .filter((x) => x !== null)
      .join(" · "),
  );
  return null;
}
