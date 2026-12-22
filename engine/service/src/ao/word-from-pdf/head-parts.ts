// The headers and footers of a finished Word file, written as Word keeps them: a part for each a section shows, its
// lines in the Header or Footer style with a centre and a right tab stop, the section's reference to it, Different
// First Page and Different Odd and Even Pages where the PDF's are, and the number its pages start at. A section that
// shows what the one before it does names none, which is Word's Link to Previous: an edit in one is one in both.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { nextPartName, registryEdits, RelationshipIds, XML_DECLARATION, type FreshPart, type PartText } from "../../core/opc/index.ts";
import { escapeAttribute, escapeText } from "../../core/xml/index.ts";
import type { HeadLine, HeadPiece, HeadStory, HeadText, Place, SectionHeads, Shown } from "./head-lines.ts";
import { inWord } from "./looks.ts";
import { placed } from "./markup.ts";
import type { Face } from "./types.ts";

type Side = "head" | "foot";
type Kind = "default" | "first" | "even";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NAMES = {
  head: { root: "w:hdr", ref: "w:headerReference", word: "header", style: "Header" },
  foot: { root: "w:ftr", ref: "w:footerReference", word: "footer", style: "Footer" },
} as const;
type Faces = Readonly<Record<Side, Face | null>>;
const SIDES: readonly Side[] = ["head", "foot"];
const twips = (pt: number): number => Math.round(pt * 20);
const bodyOf = (p: Place): number => (p === "left" ? 0 : p === "centre" ? 1 : p === "right" ? 2 : 3);

/** A face's run properties, `over` a style's: what the style gives already is left out. */
function runProps(f: Face, over: Face | null): string {
  const slots = ["ascii", "hAnsi", "eastAsia", "cs"].map((slot) => `w:${slot}="${escapeAttribute(f.font, '"')}"`).join(" ");
  const font = f.font === "" || f.font === over?.font ? "" : `<w:rFonts ${slots}/>`;
  const flag = (name: string, on: boolean, was: boolean): string => (on === was ? "" : `<w:${name}${on ? "" : ' w:val="0"'}/>`);
  const color = f.color === (over?.color ?? "000000") ? "" : `<w:color w:val="${f.color}"/>`;
  const size = f.size === over?.size ? "" : `<w:sz w:val="${Math.round(f.size * 2)}"/><w:szCs w:val="${Math.round(f.size * 2)}"/>`;
  return `${font}${flag("b", f.bold, over?.bold ?? false)}${flag("i", f.italic, over?.italic ?? false)}${color}${size}`;
}

function runsOf(text: HeadText, props: string): string {
  const run = (inner: string): string => `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}${inner}</w:r>`;
  const words = (s: string): string => run(`<w:t xml:space="preserve">${escapeText(s)}</w:t>`);
  if ("text" in text) return words(text.text);
  const mark = (type: string): string => run(`<w:fldChar w:fldCharType="${type}"/>`);
  return `${mark("begin")}${run(`<w:instrText xml:space="preserve"> ${text.field} </w:instrText>`)}${mark("separate")}${words(text.shown)}${mark("end")}`;
}

/** Where a piece stands from the text's left edge, as a tab stop. */
function stopOf(p: Place, width: number): { tab: "left" | "center" | "right"; at: number } {
  if (typeof p === "object") return p;
  return p === "left" ? { tab: "left", at: 0 } : p === "centre" ? { tab: "center", at: width / 2 } : { tab: "right", at: width };
}

/** The rule on a line's side towards the page's text, as the paragraph's border. */
function borderOf(rule: HeadLine["rule"], side: Side): string {
  if (rule === null) return "";
  const edge = side === "head" ? "bottom" : "top";
  const size = Math.min(48, Math.max(2, Math.round(rule.width * 8)));
  return `<w:pBdr><w:${edge} w:val="single" w:sz="${size}" w:space="${Math.min(31, Math.round(rule.gap))}" w:color="${rule.color}"/></w:pBdr>`;
}

/** A line's paragraph properties after its style and border, and the tabs before each of its pieces. */
function laid(line: HeadLine, width: number, usual: number): { props: string; tabs: number[] } {
  const places = line.pieces.map((p) => p.place);
  const [first] = places;
  const jc = first === "centre" ? '<w:jc w:val="center"/>' : first === "right" ? '<w:jc w:val="right"/>' : "";
  const over = line.before === 0 ? "" : `<w:spacing w:before="${twips(line.before)}"/>`;
  if (places.length === 1 && typeof first !== "object") return { props: `${over}${jc}`, tabs: [0] };
  // The style's own stops, the middle and the right edge, serve a line whose pieces stand there, as Word's own does.
  const ranks = places.map(bodyOf);
  const rises = ranks.every((r, k) => r < 3 && r > (ranks[k - 1] ?? -1));
  const long = ranks[0] === 0 && ranks[1] === 2 && letters(line.pieces[0]) * 0.5 * (line.pieces[0]?.face.size ?? 10) > 0.45 * width;
  if (rises && !long && Math.abs(width - usual) < 1) return { props: over, tabs: ranks.map((r, k) => r - (ranks[k - 1] ?? 0)) };
  const stops = places.map((p) => stopOf(p, width));
  const indent = stops[0]?.tab === "left" ? stops[0].at : null;
  const own = stops.slice(indent === null ? 0 : 1);
  const kept = own.map((s) => twips(s.at));
  const cleared = [usual / 2, usual].map(twips).filter((at) => !kept.includes(at)).map((at) => ({ at, tab: "clear" }));
  const set = [...cleared, ...own.map((s) => ({ at: twips(s.at), tab: s.tab }))].sort((a, b) => a.at - b.at);
  const tabs = own.length === 0 ? "" : `<w:tabs>${set.map((s) => `<w:tab w:val="${s.tab}" w:pos="${s.at}"/>`).join("")}</w:tabs>`;
  const ind = [indent === null || indent === 0 ? "" : ` w:left="${twips(indent)}"`, line.past === 0 ? "" : ` w:right="${-twips(line.past)}"`].join("");
  return { props: `${tabs}${over}${ind === "" ? "" : `<w:ind${ind}/>`}`, tabs: stops.map((_, k) => (k === 0 && indent !== null ? 0 : 1)) };
}

const letters = (p: HeadPiece | undefined): number => p?.text.reduce((n, t) => n + ("text" in t ? t.text.length : t.shown.length), 0) ?? 0;

function lineXml(line: HeadLine, side: Side, width: number, usual: number, style: Face | null): string {
  const { props, tabs } = laid(line, width, usual);
  const runs = line.pieces.map((p, k) => {
    const own = runProps(inWord(p.face), style);
    return `${"<w:r><w:tab/></w:r>".repeat(tabs[k] ?? 0)}${p.text.map((t) => runsOf(t, own)).join("")}`;
  });
  return `<w:p><w:pPr><w:pStyle w:val="${NAMES[side].style}"/>${borderOf(line.rule, side)}${props}</w:pPr>${runs.join("")}</w:p>`;
}

/** The face most lines of a side are drawn in, which its style has. */
function styleFace(sections: readonly SectionHeads[], side: Side): Face | null {
  const by = new Map<string, { face: Face; n: number }>();
  for (const s of sections)
    for (const shown of [s.default, s.first, s.even])
      for (const p of shown?.[side]?.lines.flatMap((l) => l.pieces) ?? []) {
        const face = inWord(p.face);
        const key = JSON.stringify(face);
        by.set(key, { face, n: (by.get(key)?.n ?? 0) + 1 });
      }
  return [...by.values()].sort((a, b) => b.n - a.n)[0]?.face ?? null;
}

/** The style as Word defines it, its stops at the middle and the right edge of the text, in the PDF's face. */
function styleXml(side: Side, face: Face, width: number, justified: boolean): string {
  const { style, word } = NAMES[side];
  const tabs = `<w:tabs><w:tab w:val="center" w:pos="${twips(width / 2)}"/><w:tab w:val="right" w:pos="${twips(width)}"/></w:tabs>`;
  const props = runProps(face, null);
  return (
    `<w:style w:type="paragraph" w:styleId="${style}"><w:name w:val="${word}"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
    `<w:pPr>${tabs}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${justified ? '<w:jc w:val="left"/>' : ""}</w:pPr>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}</w:style>`
  );
}

const AFTER_NUMBER = /<w:(?:cols|formProt|vAlign|noEndnote|titlePg|textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/u;
const AFTER_TITLE = /<w:(?:textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/u;

/** A section's properties with its references, its pages' number, Different First Page and how far its stories stand. */
function sectionSet(inner: string, s: SectionHeads, refs: string): string {
  const margin = (xml: string, name: string, story: HeadStory | null | undefined): string =>
    story === null || story === undefined ? xml : xml.replace(new RegExp(`(<w:pgMar [^>]*w:${name}=")\\d+"`, "u"), `$1${twips(story.off)}"`);
  const format = s.roman === null ? "" : ` w:fmt="${s.roman}Roman"`;
  const number = s.start === null && format === "" ? "" : `<w:pgNumType${format}${s.start === null ? "" : ` w:start="${s.start}"`}/>`;
  const set = margin(margin(inner, "header", s.default.head ?? s.first?.head), "footer", s.default.foot ?? s.first?.foot);
  const counted = number === "" ? set : placed(set, number, AFTER_NUMBER);
  return `${refs}${s.first === null ? counted : placed(counted, "<w:titlePg/>", AFTER_TITLE)}`;
}

/** A field's last result, which Word works out afresh: no two headers differ by it. */
const SHOWN = /(w:fldCharType="separate"\/><\/w:r><w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t xml:space="preserve">)[^<]*/gu;

/** The parts made for the sections' headers and footers, and each section's references to its own. */
function storiesMade(doc: OpenDocument, main: PartName, sections: readonly SectionHeads[], usual: number, faces: Faces) {
  const ids = new RelationshipIds(doc);
  const fresh: FreshPart[] = [];
  const made: PartText[] = [];
  const linked = new Map<string, string>();
  const reference = (side: Side, kind: Kind, story: HeadStory | null, width: number): string => {
    const { root, ref, word, style } = NAMES[side];
    const lines = story?.lines.map((l) => lineXml(l, side, width, usual, faces[side])).join("") ?? "";
    const same = lines.replace(SHOWN, "$1");
    const before = linked.get(`${side} ${kind}`);
    if (before === same || (before === undefined && lines === "" && kind === "default")) return "";
    linked.set(`${side} ${kind}`, same);
    const name = nextPartName(doc, main.slice(0, main.lastIndexOf("/") + 1), word, "xml", made.map((m) => m.part));
    const id = ids.next(main);
    fresh.push({ name, rel: `${R}/${word}`, type: `${ML}.${word}+xml`, id });
    const blank = `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr></w:p>`;
    made.push({ part: name, text: `${XML_DECLARATION}<${root} xmlns:w="${W}" xmlns:r="${R}">${lines === "" ? blank : lines}</${root}>` });
    return `<${ref} w:type="${kind}" r:id="${id}"/>`;
  };
  const sided = sections.some((s) => s.even !== null);
  const used = SIDES.filter((side) => faces[side] !== null);
  const refs = sections.map((s) => {
    const kinds: readonly (readonly [Kind, Shown])[] = [
      ["default", s.default],
      ...(s.first === null ? [] : [["first", s.first] as const]),
      ...(sided ? [["even", s.even ?? s.default] as const] : []),
    ];
    return kinds.flatMap(([kind, shown]) => used.map((side) => reference(side, kind, shown[side], s.width))).join("");
  });
  return { refs, made, registry: registryEdits(doc, [{ source: main, fresh }]).edits, sided };
}

/** styles.xml with the Header and Footer styles the parts use, in the PDF's faces. */
function stylesWith(xml: string, usual: number, faces: Faces): string {
  const justified = /<w:style [^>]*w:default="1"[^>]*w:styleId="Normal">(?:(?!<\/w:style>)[\s\S])*<w:jc w:val="both"\/>/u.test(xml);
  const styles = SIDES.flatMap((side) => {
    const face = faces[side];
    return face === null || xml.includes(`w:styleId="${NAMES[side].style}"`) ? [] : [styleXml(side, face, usual, justified)];
  });
  return placed(xml, styles.join(""), /<\/w:styles>/u);
}

const AFTER_SIDES = /<w:(?:bookFold\w*|drawingGrid\w*|characterSpacingControl|footnotePr|endnotePr|compat)\b|<\/w:settings>/u;

/** The parts of a finished file with its sections' headers and footers; the parts as they were where no section has any. */
export function withHeads(doc: OpenDocument, parts: readonly PartText[], sections: readonly SectionHeads[]): readonly PartText[] {
  const main = parts.find((p) => /\/document\.xml$/u.test(p.part));
  const faces: Faces = { head: styleFace(sections, "head"), foot: styleFace(sections, "foot") };
  const ends = main?.text.match(/<w:sectPr\b/gu)?.length ?? 0;
  if (main === undefined || (faces.head === null && faces.foot === null) || ends !== sections.length) return parts;
  const usual = sections[0]?.width ?? 468;
  const { refs, made, registry, sided } = storiesMade(doc, main.part, sections, usual, faces);
  let k = -1;
  const body = main.text.replace(/(<w:sectPr(?: [^>]*)?>)([\s\S]*?)(<\/w:sectPr>)/gu, (all, open: string, inner: string, close: string) => {
    k++;
    const s = sections[k];
    return s === undefined ? all : `${open}${sectionSet(inner, s, refs[k] ?? "")}${close}`;
  });
  const edited = new Map<PartName, string>([...registry.map((e) => [e.part, e.text] as const), [main.part, body]]);
  for (const { part, text } of parts) {
    if (/\/styles\.xml$/u.test(part)) edited.set(part, stylesWith(text, usual, faces));
    if (sided && /\/settings\.xml$/u.test(part)) edited.set(part, placed(text, "<w:evenAndOddHeaders/>", AFTER_SIDES));
  }
  const kept = parts.filter((p) => !edited.has(p.part));
  return [...kept, ...[...edited].map(([part, text]) => ({ part, text })), ...made];
}
