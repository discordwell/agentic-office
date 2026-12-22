// What stands in an OpenDocument presentation (.odp): each slide's words, its notes and whether it is hidden, and the
// deck's tables, pictures, objects, comments and footers.
import type { DeckStands, DeckThing } from "./deck-types.ts";
import { isElsewhere, odfParts, UNSHOWN } from "./odf.ts";
import type { OldRead } from "./types.ts";
import { walkXml } from "./walk.ts";
import { wordsIn } from "./words.ts";

type Attr = (name: string) => string | undefined;

/** Holds no words of the slide: a number or date drawn anew, a page's own settings. */
const PASSED = new Set([
  ...UNSHOWN,
  "text:page-number",
  "text:page-count",
  "text:date",
  "text:time",
  "presentation:date-time",
  "presentation:header",
  "presentation:footer",
  "presentation:date-time-decl",
  "presentation:header-decl",
  "office:scripts",
]);
const GAPS = new Set(["text:p", "text:h", "text:tab", "text:line-break", "text:s"]);
/** A comment, by the name OpenDocument gives it and by the one LibreOffice writes on a slide. */
const NOTED = new Set(["office:annotation", "officeooo:annotation"]);
/** A chart, a file of another program, a film or a sound. */
const OBJECTS = new Set(["draw:object", "draw:object-ole", "draw:plugin"]);

/** Frames that show a header, a number or a date, which are no words of the slide. */
const FIELD_FRAMES = new Set(["header", "page-number", "date-time"]);
const PLACES = new Set([...NOTED, "draw:page", "presentation:notes", "draw:frame", "presentation:footer-decl"]);

interface Page {
  readonly words: string[];
  readonly notes: string[];
  readonly style: string;
  readonly footer: string | undefined;
}

/** The pages' settings by the style that sets them. */
interface PageStyle {
  readonly hidden: boolean;
  readonly footer: boolean;
}

class OdpReader {
  readonly things: Record<DeckThing, number> = { tables: 0, pictures: 0, objects: 0, comments: 0 };
  readonly pages: Page[] = [];
  readonly styles = new Map<string, PageStyle>();
  readonly footers = new Map<string, string[]>();
  readonly comments: string[] = [];
  /** The words of footers that stand in a frame of the slide's own. */
  readonly framed: string[] = [];
  linked = 0;
  #style = "";
  /** Where the words being read stand, the innermost last; null for a place that is none of the slide's. */
  readonly #into: (string[] | null)[] = [];
  #framed = 0;
  /** Within a slide's notes page, whose tables and pictures are not the slide's. */
  #noted = false;

  open(name: string, attr: Attr): boolean {
    if (PASSED.has(name)) return false;
    if (name === "style:style") this.#style = attr("style:name") ?? "";
    if (name === "style:drawing-page-properties")
      this.styles.set(this.#style, { hidden: attr("presentation:visibility") === "hidden", footer: attr("presentation:display-footer") === "true" });
    this.#place(name, attr);
    if (GAPS.has(name)) this.text(" ");
    return this.#into.length === 0 || this.#thing(name, attr);
  }

  #place(name: string, attr: Attr): void {
    if (name === "presentation:footer-decl") {
      const words: string[] = [];
      this.footers.set(attr("presentation:name") ?? "", words);
      this.#into.push(words);
    } else if (name === "draw:page") {
      const words: string[] = [];
      this.pages.push({ words, notes: [], style: attr("draw:style-name") ?? "", footer: attr("presentation:use-footer-name") });
      this.#into.push(words);
    } else if (name === "presentation:notes") {
      this.#noted = true;
      this.#into.push(this.pages.at(-1)?.notes ?? null);
    } else if (name === "draw:frame") this.#into.push(this.#frame(attr("presentation:class")));
    else if (NOTED.has(name)) this.#into.push(this.comments);
  }

  /** Where a frame's words stand: some hold a footer, a number or a date, and no words of the slide or its notes. */
  #frame(kind: string | undefined): string[] | null {
    const around = this.#into.at(-1) ?? null;
    if (kind === "footer") return this.#noted ? null : this.framed;
    return kind !== undefined && FIELD_FRAMES.has(kind) ? null : around;
  }

  /** Counts what stands on a slide; the picture beside an object or a table in one frame is what that one looks like. */
  #thing(name: string, attr: Attr): boolean {
    if (this.#noted) return true;
    if (name === "draw:frame") this.#framed = 0;
    if (NOTED.has(name)) this.things.comments++;
    if (name === "table:table") {
      this.things.tables++;
      this.#framed = 1;
    }
    if (OBJECTS.has(name)) {
      this.things.objects++;
      this.#framed = 1;
      return false;
    }
    if (name === "draw:image" && ++this.#framed === 1) {
      this.things.pictures++;
      if (isElsewhere(attr("xlink:href"))) this.linked++;
    }
    return true;
  }

  close(name: string): void {
    if (GAPS.has(name)) this.text(" ");
    if (name === "presentation:notes") this.#noted = false;
    if (PLACES.has(name)) this.#into.pop();
  }

  text(s: string): void {
    this.#into.at(-1)?.push(s);
  }

  /** The words of the footers that slides show. */
  shownFooters(): string[] {
    const shown = this.pages.flatMap((p) => (this.styles.get(p.style)?.footer === true ? (this.footers.get(p.footer ?? "") ?? []) : []));
    return [...new Set(wordsIn([...shown, ...this.framed].join(" ")))];
  }
}

export function odpStands(bytes: Uint8Array): OldRead<DeckStands> {
  const odf = odfParts(bytes);
  if (!odf.ok) return odf.read;
  const reader = new OdpReader();
  const ok = walkXml(odf.parts.content, {
    open: (name, attr) => reader.open(name, attr),
    close: (name) => reader.close(name),
    text: (s) => reader.text(s),
  });
  if (!ok) return { kind: "unread", why: "its content.xml is damaged" };
  return {
    kind: "read",
    stands: {
      slides: reader.pages.map((p) => ({
        words: wordsIn(p.words.join("")),
        notes: wordsIn(p.notes.join("")),
        hidden: reader.styles.get(p.style)?.hidden === true,
      })),
      things: reader.things,
      footers: reader.shownFooters(),
      comments: wordsIn(reader.comments.join("")),
      linked: reader.linked,
      macros: odf.parts.macros,
    },
  };
}
