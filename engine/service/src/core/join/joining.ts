// The joined file while files go into it: the first file's package, and the parts that hold every file's own, as the
// body, the notes, the styles and the lists do, each written once when the last file is in.
import type { PartName } from "@agentic-office/types";
import { evenAndOddPages, namedPart, NOTE_PARTS, sectionProps, settingsWithNotes, type Named } from "../wml/index.ts";
import { attr, child, children, nameElements, toggleOn } from "../wml/names.ts";
import { withSetting } from "../wml/settings.ts";
import { spliceXml, tokenizeXml, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { FileRead, Listed } from "./file.ts";
import { wordsAtIndent } from "./edge.ts";
import { Taken } from "./ids.ts";
import { FileLists, ListIds, type ListXml } from "./lists.ts";
import { endnotesPerSection, hasEndnotes } from "./notes.ts";
import { Filling, namedXml, Root, Shared, tagsOf } from "./parts.ts";
import { opened, Source } from "./source.ts";
import { JoinedStyles } from "./joined-styles.ts";
import { Rethemed, themeOf, type Theme } from "./theme.ts";

const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** A part that holds every file's styles or lists: the first file's, or a new one where that has none. */
export interface Holding {
  readonly part: PartName;
  readonly n: Named;
  readonly root: Root;
  readonly isNew: boolean;
}

/** Whether a note is a line between text and notes, not a note. */
export const separates = (n: Named, c: number): boolean =>
  /^w:(?:foot|end)note$/u.test(n.name[c] ?? "") && (attr(n, c, "w", "type") ?? "normal") !== "normal";

/** Blank header or footer text, in Word's own style for it where the file has that. `low`: on a line that takes no room. */
const blank = (which: "header" | "footer", style: string | null, low: boolean): string => {
  const root = which === "header" ? "w:hdr" : "w:ftr";
  const styled = style === null ? "" : `<w:pStyle w:val="${style}"/>`;
  const space = `<w:spacing w:before="0" w:after="0" w:line="${low ? '20" w:lineRule="exact' : '240" w:lineRule="auto'}"/>`;
  const look = low || style === null ? `${styled}${space}` : styled;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<${root} ${W}><w:p><w:pPr>${look}</w:pPr></w:p></${root}>`;
};

/** The splice that puts `xml` last in a part's root. */
function lastIn(n: Named, xml: string): XmlSplice {
  const { t } = n;
  if (t.kind[t.root] === TOKEN.empty) return opened(n, t.root, xml);
  const end = t.start[t.pair[t.root] ?? t.root] ?? 0;
  return { from: end, to: end, text: xml };
}

/** The heads and feet of the file whose look all take, for the first section: the references, and whether its first page has its own. */
export interface GivenHeads {
  readonly xml: string;
  readonly firstApart: boolean;
}
const NO_HEADS: GivenHeads = { xml: "", firstApart: false };

function headsOf({ n }: FileRead): GivenHeads {
  const sect = sectionProps(n).at(-1) ?? -1;
  const title = child(n, sect, "w:titlePg");
  const shown = sect < 0 ? [] : children(n, sect).filter((c) => /^w:(?:header|footer)Reference$/u.test(n.name[c] ?? ""));
  const src = new Source(n);
  return shown.length === 0 ? NO_HEADS : { xml: shown.map((c) => src.element(c)).join(""), firstApart: title >= 0 && toggleOn(n, title) };
}

export class Joining {
  readonly first: FileRead;
  readonly fill: Filling;
  readonly theme: Theme;
  readonly ids: Taken = new Taken();
  readonly listIds: ListIds = new ListIds();
  readonly styles: JoinedStyles;
  readonly lists: ListXml = { pictures: [], abstracts: [], nums: [] };
  /** Some file shows other headers on even pages. */
  readonly evens: boolean;
  /** A file before the last has endnotes, which stand at its own end. */
  readonly endnotes: boolean;
  /** Every file takes the look the first has, its styles by their names and its theme: it is none of those joined. */
  readonly oneLook: boolean;
  /** Its settings place a table by the words of its first cell (edge.ts). */
  readonly wordsAtIndent: boolean;
  /** The body's elements in order; `last`: the properties of its last section, which end it. */
  readonly body: string[] = [];
  last = "";
  readonly root: Root;
  readonly stylesPart: Holding;
  readonly numbering: Holding;
  /** The files' page numbers go through, so a count of pages counts them all. */
  readonly through: boolean;
  /** Each file is of one section, whose pages are the file's. */
  private readonly single: boolean;
  /** Until the first section has them. */
  #heads: GivenHeads = NO_HEADS;
  /** The headers and footers a section that names none would take from those before it. */
  leaves: ReadonlySet<string> = new Set();
  /** The captions counted so far, by their identifier. */
  readonly counted: Set<string> = new Set();
  /** Those that count on from one file into the next (fields.ts). */
  readonly goOn: Map<string, string> = new Map();
  private readonly themed: Named | null;
  private readonly shared = new Map<Listed, Shared>();
  /** The people and the fonts the joined file holds, each by its name. */
  private readonly once = { people: new Set<string>(), fontTable: new Set<string>() };

  constructor(files: readonly FileRead[], first: FileRead, oneLook: boolean) {
    this.through = files.slice(oneLook ? 2 : 1).some((f) => f.on.numbers && !f.on.page);
    this.single = files.every((f) => f === first || sectionProps(f.n).length <= 1);
    if (oneLook) this.#heads = headsOf(first);
    this.first = first;
    this.oneLook = oneLook;
    this.fill = new Filling(first.doc);
    this.root = new Root(first.n);
    this.stylesPart = this.holding("styles", first.styles);
    this.numbering = this.holding("numbering", first.numbering);
    this.evens = files.some((f) => evenAndOddPages(f.settings));
    this.endnotes = files.slice(0, -1).some((f) => hasEndnotes(f.n));
    this.wordsAtIndent = wordsAtIndent(first.settings);
    this.themed = files.find((f) => f.theme !== null)?.theme ?? null;
    this.theme = themeOf(this.themed, first.settings);
    this.listIds.hold(first.numbering);
    const own = new Rethemed(themeOf(first.theme, first.settings), this.theme);
    this.styles = new JoinedStyles(first.styles, own, new FileLists(first.numbering, own, first.wdoc.sheet, null), oneLook);
    for (const kind of ["people", "fontTable"] as const) {
      const n = first.listed.get(kind)?.n;
      if (n !== undefined) for (const c of children(n, n.t.root)) this.isNew(kind, n, c);
    }
  }

  /** The heads of the file whose look all take, once: the sections after the first go on with them. */
  headsGiven(): GivenHeads {
    const heads = this.#heads;
    this.#heads = NO_HEADS;
    return heads;
  }

  /** Whether an element of a people part or a font table names one the joined file does not hold yet; it does from here on. */
  isNew(kind: "people" | "fontTable", n: Named, c: number): boolean {
    const name = (kind === "people" ? attr(n, c, "w15", "author") : attr(n, c, "w", "name")) ?? "";
    const held = this.once[kind];
    if (held.has(name)) return false;
    held.add(name);
    return true;
  }

  /** The part that holds every file's notes, comments, people or fonts: the first file's, or one made like `from`. */
  listed(kind: Listed, from: { readonly part: PartName; readonly n: Named }, types: { readonly rel: string; readonly content: string | null }): Shared {
    const own = this.first.listed.get(kind);
    const to = this.shared.get(kind) ?? (own === undefined ? this.madeLike(from, types) : new Shared(own.part, own.n));
    this.shared.set(kind, to);
    return to;
  }

  /** A part as another file has it with none of its notes or comments but the lines above the notes. */
  private madeLike({ part: was, n }: { readonly part: PartName; readonly n: Named }, types: { readonly rel: string; readonly content: string | null }): Shared {
    const { t } = n;
    const { open, close } = tagsOf(n, t.root);
    const src = new Source(n);
    const lines = children(n, t.root).flatMap((c) => (separates(n, c) ? [src.element(c)] : []));
    const text = `${t.source.slice(0, t.start[t.root] ?? 0)}${open}${lines.join("")}${close}`;
    const part = this.fill.name(was);
    this.fill.link(this.first.main, { type: types.rel, part });
    this.fill.put({ part, text }, types.content);
    return new Shared(part, namedXml(text));
  }

  private holding(kind: "styles" | "numbering", own: Named | null): Holding {
    const part = this.partOf(kind);
    if (own !== null && part !== null) return { part, n: own, root: new Root(own), isNew: false };
    const n = namedXml(`<w:${kind} ${W}></w:${kind}>`);
    return { part: this.fill.name(`/word/${kind}.xml` as PartName), n, root: new Root(n), isNew: true };
  }

  /** The part as it is once every file is in; a new one is related and has its type. */
  private held({ part, n, root, isNew }: Holding, kind: "styles" | "numbering", splices: readonly XmlSplice[]): void {
    if (isNew) this.fill.link(this.first.main, { type: `${REL}/${kind}`, part });
    this.fill.put({ part, text: spliceXml(n.t.source, [...root.splices(), ...splices]) }, isNew ? `${ML}.${kind}+xml` : null);
  }

  /** A new header or footer that shows nothing; the id the body names it by. */
  blank(which: "header" | "footer", low: boolean): string {
    const part = this.fill.name(`/word/${which}1.xml` as PartName);
    this.fill.put({ part, text: blank(which, this.styles.sheet.idOf("paragraph", which), low) }, `${ML}.${which}+xml`);
    return this.fill.link(this.first.main, { type: `${REL}/${which}`, part });
  }

  /** Heads that every file goes on with count the pages of the file they stand over, where each counts its own. */
  private countOwn(): void {
    if (!this.oneLook || this.through || !this.single) return;
    for (const r of this.first.rels) {
      const xml = r.part === null || !/\/(?:header|footer)$/u.test(r.type) ? null : (namedPart(this.first.doc, r.part)?.t.source ?? null);
      const text = xml?.replace(/(<w:instrText\b[^>]*>|\bw:instr=")(\s*)NUMPAGES\b/gu, "$1$2SECTIONPAGES") ?? null;
      if (r.part !== null && text !== null && text !== xml) this.fill.put({ part: r.part, text }, null);
    }
  }

  finish(): void {
    this.countOwn();
    const { first, fill } = this;
    const { t } = first.n;
    for (const s of this.shared.values()) if (s.touched) fill.put({ part: s.name, text: s.text() }, null);
    const inside = { from: t.start[first.body + 1] ?? 0, to: t.start[t.pair[first.body] ?? first.body] ?? 0 };
    fill.put({ part: first.main, text: spliceXml(t.source, [...this.root.splices(), { ...inside, text: this.body.join("") + this.last }]) }, null);
    this.finishStyles();
    this.finishLists();
    this.finishSettings();
    if (first.theme === null && this.themed !== null)
      this.made("theme", "/word/theme/theme1.xml", this.themed.t.source, "application/vnd.openxmlformats-officedocument.theme+xml");
  }

  /** A part the first file has none of, under the body. */
  private made(rel: string, name: string, text: string, type: string): void {
    const part = this.fill.name(name as PartName);
    this.fill.link(this.first.main, { type: `${REL}/${rel}`, part });
    this.fill.put({ part, text }, type);
  }

  private partOf(rel: string): PartName | null {
    return this.first.rels.find((r) => r.type.endsWith(`/${rel}`))?.part ?? null;
  }

  private finishStyles(): void {
    const added = this.styles.added.join("");
    if (added !== "") this.held(this.stylesPart, "styles", [lastIn(this.stylesPart.n, added)]);
  }

  private finishLists(): void {
    const { pictures, abstracts, nums } = this.lists;
    const { n } = this.numbering;
    if (nums.length === 0) return;
    const kids = children(n, n.t.root);
    const before = (names: readonly string[], xml: readonly string[]): XmlSplice => {
      const next = kids.find((c) => names.includes(n.name[c] ?? ""));
      const at = next === undefined ? -1 : (n.t.start[next] ?? -1);
      return at < 0 ? lastIn(n, xml.join("")) : { from: at, to: at, text: xml.join("") };
    };
    const splices =
      kids.length === 0
        ? [lastIn(n, [...pictures, ...abstracts, ...nums].join(""))]
        : [before(["w:abstractNum", "w:num", "w:numIdMacAtCleanup"], pictures), before(["w:num", "w:numIdMacAtCleanup"], abstracts), before(["w:numIdMacAtCleanup"], nums)];
    this.held(this.numbering, "numbering", splices);
  }

  private finishSettings(): void {
    const { first } = this;
    const part = this.partOf("settings");
    const own = part === null ? null : first.settings;
    const before = own ?? namedXml(`<w:settings ${W}></w:settings>`);
    let n = before;
    const set = (text: string | null): void => {
      const r = text === null ? null : tokenizeXml(text);
      if (r?.ok === true) n = nameElements(r.tokens);
    };
    if (this.evens && !evenAndOddPages(n)) set(withSetting(n, "evenAndOddHeaders", (el) => `<${el("evenAndOddHeaders")}/>`));
    const notes = [NOTE_PARTS.fn, NOTE_PARTS.en].filter((k) => this.shared.has(k.rel) && !first.listed.has(k.rel));
    if (notes.length > 0) set(settingsWithNotes(n, notes));
    if (this.endnotes) set(withSetting(n, "endnotePr", (el) => endnotesPerSection(n, el)));
    if (n === before) return;
    if (own === null || part === null) this.made("settings", "/word/settings.xml", n.t.source, `${ML}.settings+xml`);
    else this.fill.put({ part, text: n.t.source }, null);
  }
}
