// A paragraph's content, read into pieces: runs and what they hold, the wrappers around runs (links, content
// controls, fields), revisions as the context of every piece inside them, and range marks. Unknown markup is
// skipped, never thrown on, so any well-formed paragraph reads.
import {
  enterProblems,
  markProblems,
  readRevision,
  RUN_REVISIONS,
  textProblem,
} from "../revisions/read/shape.ts";
import {
  effectiveProps,
  readRunProps,
  type CellStyle,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import { controlProps } from "./controls.ts";
import { FieldReader } from "./fields.ts";
import { linkOfField } from "./link-field.ts";
import type { Counted, ObjectPiece, Piece, Revision, ShapeProblem, WBlock } from "./model.ts";
import { attr, child, children, text, toggleOn, type Named } from "./names.ts";
import { objectFacts, outermost, type ObjectFacts } from "./objects.ts";

export interface ReadContext {
  readonly n: Named;
  readonly sheet: StyleSheet;
  /** Relationship targets of the part, by id: hyperlinks. */
  readonly rels: ReadonlyMap<string, string>;
  readonly fields: FieldReader;
  /** What a picture's line says of its colours, by the relationship that holds its file; null for screen colours. */
  readonly colours?: (id: string) => string | null;
  /** Reads the block-level children of an element, such as a text box's w:txbxContent. */
  readonly blocks: (container: number) => readonly WBlock[];
}

interface RunState {
  readonly run: number;
  readonly props: RunProps;
  readonly direct: RunProps;
  readonly rStyle: string | null;
  readonly format: Revision | null;
}

/** What names the file a picture draws, and by which attribute: DrawingML's and VML's. */
const PICTURE_FILES = [
  ["a:blip", "embed"],
  ["v:imagedata", "id"],
] as const;
const TRANSPARENT = new Set(["w:smartTag", "w:dir", "w:bdo", "w:customXml"]);
const NOTE_REFS: Readonly<Record<string, readonly ["fn" | "en", boolean]>> = {
  "w:footnoteReference": ["fn", false],
  "w:endnoteReference": ["en", false],
  "w:footnoteRef": ["fn", true],
  "w:endnoteRef": ["en", true],
};

/** A begin w:fldChar's form check box state (17.16.7: w:checked, else w:default, else unticked), or null for none. */
export function formBox(n: Named, fldChar: number): boolean | null {
  const data = child(n, fldChar, "w:ffData");
  const box = data < 0 ? -1 : child(n, data, "w:checkBox");
  if (box < 0) return null;
  const set = child(n, box, "w:checked");
  const at = set >= 0 ? set : child(n, box, "w:default");
  return at >= 0 && toggleOn(n, at);
}

export class InlineReader {
  readonly pieces: Piece[] = [];
  readonly counted: Counted = {};
  readonly shapes: ShapeProblem[] = [];
  private readonly ctx: ReadContext;
  private readonly pStyle: string | null;
  private readonly revs: Revision[] = [];
  private target: Piece[];
  private fieldOuter: Piece[] | null = null;
  private readonly noteId: string | null;
  private readonly cell: CellStyle | null;

  constructor(
    ctx: ReadContext,
    pStyle: string | null,
    noteId: string | null,
    cell: CellStyle | null = null,
  ) {
    this.ctx = ctx;
    this.pStyle = pStyle;
    this.noteId = noteId;
    this.cell = cell;
    this.target = this.pieces;
    const sink = ctx.fields.sink();
    if (sink !== null) {
      this.fieldOuter = this.pieces;
      this.target = sink === "drop" ? [] : sink;
    }
  }

  /** Reads the children of a paragraph or of a wrapper inside one. */
  content(parent: number): void {
    const n = this.ctx.n;
    for (const c of children(n, parent)) {
      const name = n.name[c] ?? "";
      if (name === "w:pPr" || name === "w:rPr") continue;
      this.contentChild(c, name);
    }
  }

  /** Ends the paragraph: a field still open gives its part so far, and goes on in the next paragraph. */
  finish(): void {
    const part = this.ctx.fields.flush();
    if (part !== null) (this.fieldOuter ?? this.pieces).push(part);
  }

  private count(construct: keyof Counted): void {
    this.counted[construct] = (this.counted[construct] ?? 0) + 1;
  }

  private contentChild(c: number, name: string): void {
    const rev = RUN_REVISIONS.get(name);
    if (rev !== undefined) {
      this.revision(c, rev);
      return;
    }
    const handle = this.handlers[name];
    if (handle !== undefined) handle(c);
    else if (TRANSPARENT.has(name)) {
      if (name === "w:customXml") this.count("custom_xml");
      this.content(c);
    }
  }

  private readonly handlers: Readonly<Record<string, (c: number) => void>> = {
    "w:r": (c) => this.run(c),
    "w:hyperlink": (c) => this.link(c),
    "w:fldSimple": (c) => this.simpleField(c),
    "w:sdt": (c) => this.control(c),
    "w:bookmarkStart": (c) => {
      if (!(attr(this.ctx.n, c, "w", "name") ?? "").startsWith("_")) this.count("bookmark");
    },
    "w:commentRangeStart": (c) => this.commentMark(c, "comment_start"),
    "w:commentRangeEnd": (c) => this.commentMark(c, "comment_end"),
    "mc:AlternateContent": (c) => this.inside(c, "mc:Choice"),
    "w:ruby": (c) => this.inside(c, "w:rubyBase"),
    "m:oMath": (c) => this.object(c, this.bareRun(c)),
    "m:oMathPara": (c) => this.object(c, this.bareRun(c)),
  };

  private commentMark(c: number, mark: "comment_start" | "comment_end"): void {
    this.target.push({ k: "mark", mark, id: attr(this.ctx.n, c, "w", "id") ?? "", at: c });
  }

  private inside(c: number, name: string): void {
    const inner = child(this.ctx.n, c, name);
    if (inner >= 0) this.content(inner);
  }

  private bareRun(c: number): RunState {
    const props = effectiveProps(this.ctx.sheet, this.pStyle, null, {}, this.cell);
    return { run: c, props, direct: {}, rStyle: null, format: null };
  }

  private revision(c: number, kind: Revision["kind"]): void {
    const r = readRevision(this.ctx.n, c, kind);
    this.shapes.push(...enterProblems(this.revs, r));
    this.revs.push(r);
    this.content(c);
    this.revs.pop();
  }

  private wrapped(c: number, read: () => void): Piece[] {
    const outer = this.target;
    const inner: Piece[] = [];
    this.target = inner;
    read();
    this.target = outer;
    return inner;
  }

  private link(c: number): void {
    const n = this.ctx.n;
    const rid = attr(n, c, "r", "id");
    const anchor = attr(n, c, "w", "anchor");
    // A w:hyperlink with both leads to a place in the file or page its relationship names (17.16.22).
    const place = anchor === undefined ? "" : `#${anchor}`;
    const target = `${rid === undefined ? "" : (this.ctx.rels.get(rid) ?? "")}${place}`;
    const kids = this.wrapped(c, () => this.content(c));
    this.target.push({ k: "link", at: c, target, children: kids });
  }

  private simpleField(c: number): void {
    const instr = attr(this.ctx.n, c, "w", "instr") ?? "";
    const result = this.wrapped(c, () => this.content(c));
    const field = {
      k: "field",
      construct: "field.simple",
      instr: instr.trim(),
      result,
      at: c,
      end: c,
      revs: [...this.revs],
    } as const;
    this.target.push(linkOfField(this.ctx.n, field, c) ?? field);
  }

  private control(c: number): void {
    const props = controlProps(this.ctx.n, c);
    const body = props.content;
    const kids = body < 0 ? [] : this.wrapped(c, () => this.content(body));
    const tag = props.tag ?? props.title ?? "";
    this.target.push({ k: "control", at: c, tag, props, children: kids, revs: [...this.revs] });
  }

  private run(r: number): void {
    const n = this.ctx.n;
    const read = readRunProps(n, child(n, r, "w:rPr"));
    let format: Revision | null = null;
    if (read.change >= 0) {
      format = readRevision(n, read.change, "format");
      this.shapes.push(...markProblems(format));
    }
    const props = effectiveProps(this.ctx.sheet, this.pStyle, read.rStyle, read.props, this.cell);
    const state: RunState = { run: r, props, direct: read.props, rStyle: read.rStyle, format };
    this.runChildren(r, state);
  }

  private runChildren(parent: number, state: RunState): void {
    const n = this.ctx.n;
    for (const c of children(n, parent)) {
      const name = n.name[c] ?? "";
      if (name === "mc:AlternateContent") {
        const choice = child(n, c, "mc:Choice");
        if (choice >= 0) this.runChildren(choice, state);
      } else this.runChild(c, name, state);
    }
  }

  private leaf(
    c: number,
    s: RunState,
  ): {
    run: number;
    el: number;
    revs: readonly Revision[];
    props: RunProps;
    direct: RunProps;
    rStyle: string | null;
    format: Revision | null;
  } {
    return {
      run: s.run,
      el: c,
      revs: [...this.revs],
      props: s.props,
      direct: s.direct,
      rStyle: s.rStyle,
      format: s.format,
    };
  }

  private runChild(c: number, name: string, s: RunState): void {
    const n = this.ctx.n;
    const problem = textProblem(name, this.revs, c);
    if (problem !== null) this.shapes.push(problem);
    switch (name) {
      case "w:t":
      case "w:delText": {
        const t = text(n, c);
        if (t !== "") this.target.push({ ...this.leaf(c, s), k: "text", text: t });
        return;
      }
      case "w:noBreakHyphen":
        this.target.push({ ...this.leaf(c, s), k: "text", text: "‑" });
        return;
      case "w:softHyphen":
        this.target.push({ ...this.leaf(c, s), k: "text", text: "­" });
        return;
      case "w:tab":
      case "w:ptab":
        this.target.push({ ...this.leaf(c, s), k: "tab" });
        return;
      case "w:cr":
        this.target.push({ ...this.leaf(c, s), k: "break" });
        return;
      case "w:br":
        this.breakChild(c, s);
        return;
      case "w:fldChar":
        this.fieldChar(c, s);
        return;
      case "w:instrText":
      case "w:delInstrText":
        this.ctx.fields.instruction(text(n, c));
        return;
      default:
        this.otherChild(c, name, s);
    }
  }

  private breakChild(c: number, s: RunState): void {
    const type = attr(this.ctx.n, c, "w", "type") ?? "textWrapping";
    if (type === "page" || type === "column") {
      const label = type === "page" ? "page break" : "column break";
      this.target.push(this.objectPiece(c, s, "break.page", label));
    } else this.target.push({ ...this.leaf(c, s), k: "break" });
  }

  private objectPiece(
    c: number,
    s: RunState,
    construct: ObjectPiece["construct"],
    label: string,
  ): ObjectPiece {
    return { ...this.leaf(c, s), k: "object", construct, label, alt: null, note: null, inner: [] };
  }

  private otherChild(c: number, name: string, s: RunState): void {
    const n = this.ctx.n;
    const note = NOTE_REFS[name];
    if (note !== undefined) {
      const [kind, own] = note;
      const id = own ? (this.noteId ?? "") : (attr(n, c, "w", "id") ?? "");
      this.target.push({
        ...this.objectPiece(c, s, "note.reference", kind),
        note: { kind, id, own },
      });
    } else if (name === "w:commentReference") {
      this.target.push({ k: "mark", mark: "comment_ref", id: attr(n, c, "w", "id") ?? "", at: c });
    } else this.object(c, s);
  }

  /** ", print colours (CMYK)" where a file the picture draws is in them; "" for any other object. */
  private coloursOf(c: number, facts: ObjectFacts): string {
    const { n, colours } = this.ctx;
    if (colours === undefined || !facts.construct.startsWith("drawing.")) return "";
    for (const [name, id] of PICTURE_FILES)
      for (const at of outermost(n, c, name)) {
        const said = colours(attr(n, at, "r", id) ?? "");
        if (said !== null) return `, ${said}`;
      }
    return "";
  }

  private object(c: number, s: RunState): void {
    const facts = objectFacts(this.ctx.n, c);
    if (facts === null) return;
    const inner = facts.contents.flatMap((c) => this.ctx.blocks(c));
    this.target.push({
      ...this.leaf(c, s),
      k: "object",
      construct: facts.construct,
      label: `${facts.label}${this.coloursOf(c, facts)}`,
      alt: facts.alt,
      note: null,
      inner,
      ...(facts.within === undefined ? {} : { within: facts.within }),
    });
  }

  private fieldChar(c: number, s: RunState): void {
    const fields = this.ctx.fields;
    const type = attr(this.ctx.n, c, "w", "fldCharType");
    if (type === "begin") {
      const outermost = !fields.active;
      fields.marker("begin", s.run, [...this.revs], formBox(this.ctx.n, c));
      if (outermost) {
        this.fieldOuter = this.target;
        this.target = [];
      }
    } else if (type === "separate") {
      // A nested field's separator, as a table of contents' page number inside its entry's link, leaves the reader in
      // the link: it put the page before the entry's words ("3731⇥Tax").
      const nested = fields.nested;
      fields.marker("separate", s.run, this.revs);
      const sink = fields.sink();
      if (!nested && sink !== null && sink !== "drop") this.target = sink;
    } else if (type === "end") {
      const done = fields.marker("end", s.run, this.revs);
      if (done !== null) {
        this.target = this.fieldOuter ?? this.pieces;
        this.fieldOuter = null;
        this.target.push(linkOfField(this.ctx.n, done, fields.separate) ?? done);
      }
    }
  }
}
