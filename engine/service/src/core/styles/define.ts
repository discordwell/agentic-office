// The definitions a format adds or changes, which Word records no revision for: a built-in style appended to the styles
// part, a style's spacing, and a new list's w:abstractNum and w:num in the numbering part. The package gains either
// part when it has none. Each is written once, however many formats of the batch name it, and the turn's card lists it
// as not tracked.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  appendToRoot,
  freeName,
  mainDocumentPart,
  registryEdits,
  relationshipsOf,
  XML_DECLARATION,
  type FreshPart,
  type PartText,
} from "../opc/index.ts";
import { withParagraph, type Inherited, type ParaSet } from "../revisions/write/para.ts";
import { wAt } from "../revisions/write/xml.ts";
import { attr, child, children, nameElements, type Named } from "../wml/names.ts";
import { namedPart, related } from "../wml/stories.ts";
import {
  elementRange,
  escapeAttribute,
  prefixOf,
  spliceXml,
  tagName,
  tokenizeXml,
  type XmlSplice,
} from "../xml/index.ts";
import { languageSplices, type LanguageChange, type Unmark } from "./language.ts";
import { followSplices, type LevelFollows } from "./level-follows.ts";
import type { LevelsMade } from "./levels.ts";
import { levelsOfKind, outlineDefault, type NewList } from "./lists.ts";
import { runXml, type RunFace } from "./style-run.ts";
import { withNumber, withOutline, withTypedNumbers } from "./typed-numbers.ts";

/** A built-in style's w:style, written with the w prefix (builtins.ts), a style's new spacing, or a new list. */
export type Definition =
  | { readonly k: "style"; readonly id: string; readonly xml: string }
  | Restyle
  | NewList
  | LevelsMade
  | LevelFollows
  | Relanguage;
/**
 * The document's languages changed (language.ts): its default's slots, each style's copy of an old value, and the
 * languages taken off the styles and runs marked with them.
 */
export interface Relanguage {
  readonly k: "language";
  readonly changes: readonly LanguageChange[];
  readonly unmark?: Unmark;
}
/** A paragraph style the styles part defines, its spacing set; `inherited`: what its base gives. */
export interface Restyle {
  readonly k: "restyle";
  readonly id: string;
  readonly set: ParaSet;
  readonly inherited: Inherited;
  /** Its face, when the format names one (one font). */
  readonly run?: RunFace;
  /** A heading style's first use (ops/first-look.ts): every paragraph the batch gives it names one face, said once. */
  readonly first?: true;
}

export type DefinitionEdits =
  | { readonly ok: true; readonly edits: readonly PartText[] }
  | { readonly ok: false; readonly id: string };

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NUMBERING_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const NUMBERING_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const STYLES_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";

/** One part's new text; `fresh` when the part is new, so the package's registry gains it. */
type Made =
  | { readonly ok: true; readonly edit: PartText; readonly fresh?: FreshPart }
  | { readonly ok: false; readonly id: string };

/** A part the package lacks, with `body` inside its root element. */
function freshPart(doc: OpenDocument, file: string, rel: string, type: string, body: string): Made {
  const main = mainDocumentPart(doc);
  const name = freeName(doc, main.slice(0, main.lastIndexOf("/") + 1), file);
  const text = `${XML_DECLARATION}<w:${file} xmlns:w="${W_NS}">${body}</w:${file}>`;
  return { ok: true, edit: { part: name, text }, fresh: { name, rel, type } };
}

/** Markup written with the w prefix, under `prefix`. */
const under = (xml: string, prefix: string): string =>
  prefix === "w" ? xml : xml.replace(/(<\/?|\s)w:/gu, `$1${prefix}:`);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The w:abstractNum a new list needs, under the w prefix or, for copied levels, the part's own; "" for a reuse. */
function abstractXml(n: Named | null, list: NewList): string {
  if (list.from?.how === "reuse") return "";
  const own =
    list.from === null || n === null
      ? undefined
      : children(n, n.t.root).find(
          (c) =>
            n.name[c] === "w:abstractNum" &&
            attr(n, c, "w", "abstractNumId") === list.from?.abstract,
        );
  const plain = list.outline === undefined ? levelsOfKind(list.kind) : outlineDefault();
  // A copied level drops its w:pStyle: that style keeps its own list, which a second level tied to it would take. A
  // level the copied definition lacks is Word's, so an item below a one-level list's has a level to join.
  const copied = new Map<number, string>();
  if (own !== undefined && n !== null)
    for (const c of children(n, own))
      if (n.name[c] === "w:lvl")
        copied.set(
          Number(attr(n, c, "w", "ilvl")),
          source(n, c).replace(/<(\w+:)pStyle\b[^>]*\/>/gu, ""),
        );
  const levels =
    copied.size === 0 ? plain.join("") : plain.map((x, k) => copied.get(k) ?? x).join("");
  const typed = list.numbers;
  // A multi-level list's levels each number in their typed text, as Word's multi-level lists do.
  if (list.outline !== undefined)
    return (
      `<w:abstractNum w:abstractNumId="${list.abstract}"><w:multiLevelType w:val="multilevel"/>` +
      `${withOutline(levels, list.outline)}</w:abstractNum>`
    );
  return (
    `<w:abstractNum w:abstractNumId="${list.abstract}"><w:multiLevelType w:val="hybridMultilevel"/>` +
    `${typed === undefined ? levels : withTypedNumbers(levels, typed.level, typed.as)}</w:abstractNum>`
  );
}

/** New abstract definitions before the part's first w:num, new lists after its last (CT_Numbering's order). */
function numberingSplices(n: Named, abstracts: string, nums: string): XmlSplice[] {
  const kids = children(n, n.t.root);
  const firstNum = kids.find((c) => n.name[c] === "w:num");
  const cleanup = kids.find((c) => n.name[c] === "w:numIdMacAtCleanup");
  if (firstNum === undefined && cleanup === undefined) return [appendToRoot(n.t, abstracts + nums)];
  const before = (el: number, text: string): XmlSplice => {
    const at = n.t.start[el] ?? 0;
    return { from: at, to: at, text };
  };
  if (firstNum === undefined) return [before(cleanup ?? 0, abstracts + nums)];
  const lastNum = kids.filter((c) => n.name[c] === "w:num").at(-1) ?? firstNum;
  const after = elementRange(n.t, lastNum).to;
  return [before(firstNum, abstracts), { from: after, to: after, text: nums }];
}

/** The definition's w:abstractNum; undefined where the part has none of that id. */
const abstractAt = (n: Named, id: string): number | undefined =>
  children(n, n.t.root).find(
    (c) => n.name[c] === "w:abstractNum" && attr(n, c, "w", "abstractNumId") === id,
  );
const levelsAt = (n: Named, abstract: number): number[] =>
  children(n, abstract).filter((c) => n.name[c] === "w:lvl");

/** The level that `look` names as level `look.at`, less what ties it to its own list; null where the part lacks it. */
function levelLike(n: Named, look: NonNullable<LevelsMade["look"]>): string | null {
  const el = abstractAt(n, look.abstract);
  const lvl =
    el === undefined
      ? undefined
      : levelsAt(n, el).find((c) => Number(attr(n, c, "w", "ilvl")) === look.level);
  if (lvl === undefined) return null;
  return source(n, lvl)
    .replace(/<(\w+:)(?:pStyle|lvlRestart|isLgl|legacy|lvlPicBulletId)\b[^>]*\/>/gu, "")
    .replace(/(\bilvl=")\d+"/u, `$1${look.at}"`);
}

/**
 * The splices that give definitions their made levels (levels.ts): a level a definition has rewritten in place, its
 * number's start, format and text; a new one after the definition's levels below it, with the indents of the shown
 * level the made ones go on from, or, where it looks as another definition's level, that level numbered so. A message
 * where a definition is not in the part.
 */
function levelSplices(n: Named, made: readonly LevelsMade[], prefix: string): XmlSplice[] | string {
  const merged = new Map<
    string,
    { texts: Map<number, string>; looks: Map<number, string>; from: number }
  >();
  for (const m of made) {
    const at = merged.get(m.abstract) ?? { texts: new Map(), looks: new Map(), from: m.from };
    for (const [k, text] of m.texts) at.texts.set(k, text);
    const like = m.look === undefined || at.looks.has(m.look.at) ? null : levelLike(n, m.look);
    if (like !== null && m.look !== undefined) at.looks.set(m.look.at, like);
    merged.set(m.abstract, { ...at, from: Math.min(at.from, m.from) });
  }
  const out: XmlSplice[] = [];
  for (const [abstract, m] of merged) {
    const el = abstractAt(n, abstract);
    if (el === undefined) return `no list definition ${abstract} to give a level`;
    const lvls = levelsAt(n, el);
    const ilvl = (c: number): number => Number(attr(n, c, "w", "ilvl"));
    const from = lvls.find((c) => ilvl(c) === m.from);
    const pPr = from === undefined ? -1 : child(n, from, "w:pPr");
    const indents = pPr < 0 ? "" : source(n, pPr);
    const added = new Map<number, string>();
    for (const [k, text] of [...m.texts].sort((a, b) => a[0] - b[0])) {
      const own = lvls.find((c) => ilvl(c) === k);
      const number = { start: 1, fmt: "decimal", text };
      if (own !== undefined) {
        out.push({ ...elementRange(n.t, own), text: withNumber(source(n, own), k, number) });
        continue;
      }
      const plain = under(
        `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${escapeAttribute(text, '"')}"/><w:lvlJc w:val="left"/>`,
        prefix,
      );
      const like = m.looks.get(k);
      const lvl =
        like === undefined
          ? `${plain}${indents}</${prefix}:lvl>`
          : withNumber(like, k, number);
      const below = lvls.filter((c) => ilvl(c) < k).at(-1);
      const at =
        below === undefined
          ? (n.t.start[lvls[0] ?? n.t.pair[el] ?? el] ?? 0)
          : elementRange(n.t, below).to;
      added.set(at, `${added.get(at) ?? ""}${lvl}`);
    }
    for (const [at, text] of added) out.push({ from: at, to: at, text });
  }
  return out.sort((a, b) => a.from - b.from);
}

function numberingEdits(
  doc: OpenDocument,
  lists: readonly NewList[],
  levels: readonly LevelsMade[],
  follows: readonly LevelFollows[],
): Made {
  const main = mainDocumentPart(doc);
  const part = related(relationshipsOf(doc, main), "numbering");
  const n = namedPart(doc, part);
  const prefix = n === null ? "w" : prefixOf(tagName(n.t, n.t.root));
  if (prefix === "") return { ok: false, id: "the numbering part has no WordprocessingML prefix" };
  const abstracts = under(lists.map((l) => abstractXml(n, l)).join(""), prefix);
  const nums = under(
    lists
      .map((l) => `<w:num w:numId="${l.numId}"><w:abstractNumId w:val="${l.abstract}"/></w:num>`)
      .join(""),
    prefix,
  );
  if (n !== null && part !== null) {
    const made = levelSplices(n, levels, prefix);
    if (typeof made === "string") return { ok: false, id: made };
    const added = lists.length === 0 ? [] : numberingSplices(n, abstracts, nums);
    return {
      ok: true,
      edit: {
        part,
        text: spliceXml(
          n.t.source,
          [...added, ...made, ...followSplices(n, follows)].sort((a, b) => a.from - b.from),
        ),
      },
    };
  }
  if (levels.length > 0) return { ok: false, id: "a list's level made with no numbering part" };
  return freshPart(doc, "numbering", NUMBERING_REL, NUMBERING_TYPE, abstracts + nums);
}

/**
 * The splices that give the w:style `el` its new spacing and face: its w:pPr rewritten, or one added before its run
 * properties; its w:rPr rewritten, or one added after its paragraph properties. One splice when they meet.
 */
function restyleSplices(n: Named, el: number, r: Restyle): XmlSplice[] {
  const w = wAt(n.t, el);
  const pPr = child(n, el, "w:pPr");
  const rPr = child(n, el, "w:rPr");
  const kids = pPr < 0 ? [] : children(n, pPr);
  const items = kids.map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));
  const spacing = kids.find((c) => n.name[c] === "w:spacing") ?? -1;
  const next = withParagraph(w, n, items, spacing, r.set, r.inherited);
  const spaced = pPr >= 0 || Object.keys(r.set).length > 0;
  const xml = spaced ? `<${w.el("pPr")}>${next.map((x) => x.xml).join("")}</${w.el("pPr")}>` : "";
  const face = r.run === undefined ? null : runXml(n, el, r.run);
  if (pPr >= 0 && rPr >= 0 && face !== null)
    return [
      { ...elementRange(n.t, pPr), text: xml },
      { ...elementRange(n.t, rPr), text: face },
    ];
  if (pPr >= 0) {
    const at = elementRange(n.t, pPr);
    return [{ ...at, text: `${xml}${face ?? ""}` }];
  }
  if (rPr >= 0 && face !== null) return [{ ...elementRange(n.t, rPr), text: `${xml}${face}` }];
  const AFTER = new Set(["w:rPr", "w:tblPr", "w:trPr", "w:tcPr", "w:tblStylePr"]);
  const later = children(n, el).find((c) => AFTER.has(n.name[c] ?? ""));
  const at = later === undefined ? (n.t.start[n.t.pair[el] ?? el] ?? 0) : (n.t.start[later] ?? 0);
  return [{ from: at, to: at, text: `${xml}${face ?? ""}` }];
}

function stylesEdit(
  doc: OpenDocument,
  xml: readonly string[],
  restyles: readonly Restyle[],
  language: Relanguage | null,
): Made {
  const part: PartName | null = related(relationshipsOf(doc, mainDocumentPart(doc)), "styles");
  const n = namedPart(doc, part);
  if (n === null || part === null)
    return restyles.length > 0 || language !== null
      ? { ok: false, id: "a style's spacing or the language changed with no styles part" }
      : freshPart(doc, "styles", STYLES_REL, STYLES_TYPE, xml.join(""));
  const prefix = prefixOf(tagName(n.t, n.t.root));
  if (prefix === "") return { ok: false, id: "the styles part has no WordprocessingML prefix" };
  const splices: XmlSplice[] = [];
  if (language !== null) {
    const faced = new Set(restyles.filter((r) => r.run !== undefined).map((r) => r.id));
    const made = languageSplices(n, language.changes, faced, language.unmark);
    if (typeof made === "string") return { ok: false, id: made };
    splices.push(...made);
  }
  for (const r of restyles) {
    const el = children(n, n.t.root).find(
      (c) => n.name[c] === "w:style" && attr(n, c, "w", "styleId") === r.id,
    );
    if (el === undefined) return { ok: false, id: `no style ${r.id} to change` };
    splices.push(...restyleSplices(n, el, r));
    // The character style that is its other half draws words as it does, as Word keeps the two.
    const link = attr(n, child(n, el, "w:link"), "w", "val");
    const half = link === undefined || r.run === undefined ? undefined : children(n, n.t.root).find((c) => n.name[c] === "w:style" && attr(n, c, "w", "styleId") === link && attr(n, c, "w", "type") === "character");
    if (half !== undefined && r.run !== undefined) splices.push(...restyleSplices(n, half, { ...r, set: {} }));
  }
  if (xml.length > 0) splices.push(appendToRoot(n.t, under(xml.join(""), prefix)));
  return { ok: true, edit: { part, text: spliceXml(n.t.source, splices) } };
}

/** A style this batch adds, written with the w prefix, with the change the batch makes to it; null if it is not XML. */
function changed(style: string, change: Parameters<typeof restyleSplices>[2]): string | null {
  const read = tokenizeXml(`<w:styles xmlns:w="${W_NS}">${style}</w:styles>`);
  if (!read.ok) return null;
  const n = nameElements(read.tokens);
  const el = child(n, n.t.root, "w:style");
  const text = spliceXml(n.t.source, restyleSplices(n, el, change));
  return text.slice(text.indexOf(">") + 1, text.lastIndexOf("</"));
}

/** The part edits that write every definition the batch's formats added, each once. */
export function definitionEdits(doc: OpenDocument, defs: readonly Definition[]): DefinitionEdits {
  const styles = new Map<string, string>();
  const restyles = new Map<string, Restyle>();
  const lists = new Map<number, NewList>();
  const levels: LevelsMade[] = [];
  const follows: LevelFollows[] = [];
  let language: Relanguage | null = null;
  // A built-in style is written as the first format that adds it says; a heading's formats all say one look.
  for (const d of defs)
    if (d.k === "style") styles.set(d.id, styles.get(d.id) ?? d.xml);
    else if (d.k === "language") language = d;
    else if (d.k === "restyle" && d.first === true && restyles.has(d.id)) continue;
    else if (d.k === "restyle") {
      const run = { ...restyles.get(d.id)?.run, ...d.run };
      restyles.set(d.id, {
        ...d,
        set: { ...restyles.get(d.id)?.set, ...d.set },
        ...(Object.keys(run).length === 0 ? {} : { run }),
      });
    } else if (d.k === "levels") levels.push(d);
    else if (d.k === "level_follows") follows.push(d);
    else lists.set(d.numId, d);
  for (const [id, style] of styles) {
    const change = restyles.get(id);
    if (change === undefined) continue;
    const made = changed(style, change);
    if (made === null) return { ok: false, id: `the new style ${id} is not XML` };
    styles.set(id, made);
    restyles.delete(id);
  }
  const edits: PartText[] = [];
  const fresh: FreshPart[] = [];
  for (const made of [
    styles.size + restyles.size === 0 && language === null
      ? null
      : stylesEdit(doc, [...styles.values()], [...restyles.values()], language),
    lists.size + levels.length + follows.length === 0
      ? null
      : numberingEdits(doc, [...lists.values()], levels, follows),
  ]) {
    if (made === null) continue;
    if (!made.ok) return made;
    edits.push(made.edit);
    if (made.fresh !== undefined) fresh.push(made.fresh);
  }
  // One registry edit for both new parts: two would each rewrite the same rels and content types from the old text.
  const registry =
    fresh.length === 0 ? [] : registryEdits(doc, [{ source: mainDocumentPart(doc), fresh }]).edits;
  return { ok: true, edits: [...edits, ...registry] };
}
