// The joined file while files go into it: the first file's package, and the parts that hold every file's own, as the
// body, the notes, the styles and the lists do, each written once when the last file is in.
import type { PartName } from "@agentic-office/types";
import { evenAndOddPages, NOTE_PARTS, settingsWithNotes, type Named } from "../wml/index.ts";
import { attr, children, nameElements } from "../wml/names.ts";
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
  /** Its settings place a table by the words of its first cell (edge.ts). */
  readonly wordsAtIndent: boolean;
  /** The body's elements in order; `last`: the properties of its last section, which end it. */
  readonly body: string[] = [];
  last = "";
  readonly root: Root;
  readonly stylesRoot: Root | null;
  readonly numberingRoot: Root | null;
  /** The headers and footers a section that names none would take from those before it. */
  leaves: ReadonlySet<string> = new Set();
  /** The captions counted so far, by their identifier. */
  readonly counted: Set<string> = new Set();
  private readonly themed: Named | null;
  private readonly shared = new Map<Listed, Shared>();
  private readonly people = new Set<string>();

  constructor(files: readonly FileRead[], first: FileRead) {
    this.first = first;
    this.fill = new Filling(first.doc);
    this.root = new Root(first.n);
    this.stylesRoot = first.styles === null ? null : new Root(first.styles);
    this.numberingRoot = first.numbering === null ? null : new Root(first.numbering);
    this.evens = files.some((f) => evenAndOddPages(f.settings));
    this.endnotes = files.slice(0, -1).some((f) => hasEndnotes(f.n));
    this.wordsAtIndent = wordsAtIndent(first.settings);
    this.themed = files.find((f) => f.theme !== null)?.theme ?? null;
    this.theme = themeOf(this.themed, first.settings);
    this.listIds.hold(first.numbering);
    const own = new Rethemed(themeOf(first.theme, first.settings), this.theme);
    this.styles = new JoinedStyles(first.styles, own, new FileLists(first.numbering, own, first.wdoc.sheet, null), false);
    const people = first.listed.get("people")?.n;
    if (people !== undefined) for (const c of children(people, people.t.root)) this.newPerson(people, c);
  }

  /** Whether an element of a people part names someone the joined file does not hold yet; it does from here on. */
  newPerson(n: Named, c: number): boolean {
    const author = attr(n, c, "w15", "author") ?? "";
    if (this.people.has(author)) return false;
    this.people.add(author);
    return true;
  }

  /** The part that holds every file's notes, comments or people: the first file's, or one made like `from`. */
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

  /** A new header or footer that shows nothing; the id the body names it by. */
  blank(which: "header" | "footer", low: boolean): string {
    const part = this.fill.name(`/word/${which}1.xml` as PartName);
    this.fill.put({ part, text: blank(which, this.styles.sheet.idOf("paragraph", which), low) }, `${ML}.${which}+xml`);
    return this.fill.link(this.first.main, { type: `${REL}/${which}`, part });
  }

  finish(): void {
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
    const part = this.partOf("styles");
    const n = this.first.styles;
    if (added === "") return;
    if (n === null || part === null || this.stylesRoot === null) this.made("styles", "/word/styles.xml", `<w:styles ${W}>${added}</w:styles>`, `${ML}.styles+xml`);
    else this.fill.put({ part, text: spliceXml(n.t.source, [...this.stylesRoot.splices(), lastIn(n, added)]) }, null);
  }

  private finishLists(): void {
    const { pictures, abstracts, nums } = this.lists;
    const part = this.partOf("numbering");
    const n = this.first.numbering;
    if (nums.length === 0) return;
    if (n === null || part === null || this.numberingRoot === null) {
      this.made("numbering", "/word/numbering.xml", `<w:numbering ${W}>${[...pictures, ...abstracts, ...nums].join("")}</w:numbering>`, `${ML}.numbering+xml`);
      return;
    }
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
    this.fill.put({ part, text: spliceXml(n.t.source, [...this.numberingRoot.splices(), ...splices]) }, null);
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
