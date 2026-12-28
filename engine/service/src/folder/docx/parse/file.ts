// parseFolderFile: a file of the folder as FolderLines, with the problems a line alone shows (line_unparsed,
// markup_unclosed, a malformed anchor) and the repairs with one reading (braces left off or {+}, a typed
// tab). Comparing a line with its base is the diff's, so a changed marker, tag, level, link or ↳ line is read as
// what it says, and is no problem here.
import type { InlineToken } from "@agentic-office/contracts";
import type {
  FolderFile,
  FolderLine,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { breaksOf, heightOf, parseInline } from "@agentic-office/contracts/marks";
import { unread } from "./cell.ts";
import {
  lineForm,
  NEW_TABLE_LINE,
  newTableForm,
  readKept,
  readPlaced,
  type Content,
  type Read,
  type Slip,
} from "./line.ts";
import { formed } from "./attach.ts";
import { RunOns } from "./joined.ts";
import { leadWords } from "./lead.ts";
import { alignedRow, ruledTables, type RuledTables } from "./ruled-table.ts";
import { spansJoined } from "./spans.ts";
import { tagsJoined } from "./tag-alone.ts";
import { isTableLook, ROW_LEAD } from "./table-words.ts";
import { styledIn, type Styled } from "./word-look.ts";

export interface FolderParse {
  readonly lines: readonly FolderLine[];
  readonly problems: readonly FolderProblem[];
  readonly notes: readonly FolderNote[];
}

/** The files that describe the folder and hold no block. */
export const DESCRIPTIONS: ReadonlySet<string> = new Set(["README.md", "styles.md"]);
export const NOTES_FILE = "notes.md";
export const HEADER_FOOTER_FILE = "header-footer.md";

/** The anchors a file's lines start with. */
export function anchorsIn(text: string): Set<AnchorId> {
  return new Set([...text.matchAll(/^\{([0-9a-z]{6})\}/gmu)].map((m) => m[1] as AnchorId));
}

/** The anchors of a file's cell paragraphs, each after its row's "|" or "¶". */
const cellAnchorsIn = (text: string): AnchorId[] =>
  [...text.matchAll(/^\s*\{[0-9a-z]{6}\} .*\|.*$/gmu)].flatMap(([row]) =>
    [...row.matchAll(/(?<=[|¶] )\{([0-9a-z]{6})\}(?= )/gu)].map((m) => m[1] as AnchorId),
  );

/** The anchors of a file's row lines. */
const rowAnchorsIn = (text: string): ReadonlySet<AnchorId> =>
  new Set(
    [...text.matchAll(/^\s*\{([0-9a-z]{6})\} (.*)$/gmu)].flatMap(([, a, rest = ""]) =>
      rest.replace(ROW_LEAD, "").startsWith("| ") ? [a as AnchorId] : [],
    ),
  );

/**
 * Another anchor of the file inside a line's words, where one line ran into the next (and the save wrote the second's
 * anchor and tags as words); null for none. A row line's cell paragraph may start with a line's anchor: that line is
 * moved into the cell (diff/cell-made.ts), but no cell takes one of `rows`.
 */
function anchorInside(
  content: string,
  own: AnchorId | "new",
  issued: ReadonlySet<AnchorId>,
  rows: ReadonlySet<AnchorId>,
): AnchorId | null {
  // The row of a table in a cell is set in under its row (render/lines.ts).
  const inside = content.trimStart().replace(ROW_LEAD, "").startsWith("| ")
    ? /(?<!\\|like |\| |¶ )\{([0-9a-z]{6})\}(?= )/gu
    : /(?<!\\|like )\{([0-9a-z]{6})\}(?= )/gu;
  for (const m of content.matchAll(inside))
    if (m[1] !== own && issued.has(m[1] as AnchorId)) return m[1] as AnchorId;
  for (const m of content.matchAll(/\| \{([0-9a-z]{6})\} (?=.*\|)/gu))
    if (m[1] !== own && rows.has(m[1] as AnchorId)) return m[1] as AnchorId;
  return null;
}

const twoLines = (said: string): Slip => ({ code: "line_unparsed", said, instead: null });
/** What a line has before its words: its marker, its label and its [ ]. */
const LEAD = /^\s*(?:(?:-|#{1,6}|⟨[^⟩]*⟩|\[[^\]]*\])\s+)+$/u;
/** An anchor inside a line's words: after the line's own marker or [ ] it is the line's, written in the wrong place. */
function insideSlip(anchor: AnchorId, raw: string): Slip {
  const [lead = "", ...rest] = raw.split(`{${anchor}} `);
  if (LEAD.test(lead))
    return {
      code: "line_unparsed",
      said: `{${anchor}} stands after this line's ${lead.trim()}, and an anchor starts its line.`,
      instead: `{${anchor}} ${lead.trimStart()}${rest.join(`{${anchor}} `)}`,
    };
  return twoLines(
    `{${anchor}} stands inside this line's words, so two lines ran into one: put {${anchor}} and the words after it on a line of their own.`,
  );
}

function problem(slip: Slip, at: LineAt, wrote: string): FolderProblem {
  return {
    code: slip.code,
    at,
    reason: null,
    capability: null,
    said: slip.said,
    wrote,
    instead: slip.instead,
  };
}

interface Pending {
  readonly anchor: AnchorId | "new";
  content: string;
  readonly at: LineAt;
  readonly wrote: string;
  goesOn: number;
}

/** Reads a file of anchored lines; `read` turns one logical line's content into a FolderLine's fields. */
class Reader {
  readonly lines: FolderLine[] = [];
  readonly problems: FolderProblem[] = [];
  readonly notes: FolderNote[] = [];
  private pending: Pending | null = null;
  private owner: AnchorId | null = null;
  private ruled: Omit<RuledTables, "text"> = { columns: new Map(), under: new Set() };
  /** The file's anchors, its cell paragraphs' too. */
  private everyAnchor: ReadonlySet<AnchorId> = new Set();
  private rowAnchors: ReadonlySet<AnchorId> = new Set();
  private styled: Styled = new Set();
  private readonly path: string;
  private readonly read: (content: string, anchored: boolean, styled: Styled) => Read;

  constructor(
    path: string,
    read: (content: string, anchored: boolean, styled: Styled) => Read,
  ) {
    this.path = path;
    this.read = read;
  }

  /** `typed`: the file as it is; `was`: as ao wrote it. */
  *run(typed: string, was: string): Steps<FolderParse> {
    const issued = anchorsIn(was);
    const { text, ...ruled } = ruledTables(typed);
    this.ruled = ruled;
    this.everyAnchor = new Set([...issued, ...cellAnchorsIn(was)]);
    this.rowAnchors = rowAnchorsIn(was);
    this.styled = styledIn(was);
    const runOns = new RunOns(was, text);
    const physical = text.split("\n");
    if (physical.at(-1) === "") physical.pop();
    for (const [i, raw] of physical.entries()) {
      yield;
      this.line(raw, { file: this.path, line: i + 1 }, issued, runOns);
    }
    this.settle();
    return { lines: this.lines, problems: this.problems, notes: this.notes };
  }

  private line(raw: string, at: LineAt, issued: ReadonlySet<AnchorId>, runOns: RunOns): void {
    const { form, slip: read, braces } = lineForm(raw, issued);
    const inside =
      form?.k === "line" ? anchorInside(form.content, form.anchor, this.everyAnchor, this.rowAnchors) : null;
    const ranOn = runOns.find(raw);
    const two = inside !== null ? insideSlip(inside, raw) : ranOn === null ? null : twoLines(ranOn.said);
    const slip = read ?? two;
    if (braces) this.notes.push({ note: "anchor_braces", at });
    if (slip !== null || form === null) {
      this.settle();
      if (slip !== null) this.problems.push(problem(slip, at, raw));
      // Its ↳ lines are still there, so no comment or change of theirs is taken for deleted (diff/attach.ts).
      for (const held of ranOn?.held ?? [])
        this.lines.push({ kind: "attach", at, owner: this.owner, raw: held });
      return;
    }
    if (form.k === "blank") return;
    if (form.k === "more") {
      if (this.pending?.anchor === form.anchor) {
        this.pending.content += ` ${form.rest}`;
        this.pending.goesOn++;
      }
      else {
        this.settle();
        const said = `A {${form.anchor}}+ line continues its block, so it follows that block's line.`;
        const instead = `{${form.anchor}} ${form.rest}`;
        this.problems.push(problem({ code: "line_unparsed", said, instead }, at, raw));
      }
      return;
    }
    this.settle();
    if (form.k === "attach")
      this.lines.push({ kind: "attach", at, owner: this.owner, raw: form.raw });
    else this.pending = { anchor: form.anchor, content: form.content, at, wrote: raw, goesOn: 0 };
  }

  /** Reads the logical line gathered so far: its block line and every + line after it. */
  private settle(): void {
    const p = this.pending;
    if (p === null) return;
    this.pending = null;
    const tabs = p.content.split("\t").length - 1;
    if (tabs > 0)
      this.notes.push({ note: "folded", at: p.at, count: tabs, kinds: ["space"], tabs: true });
    const folded = p.content.replaceAll("\t", "⇥");
    const { content, slip, left = [] } = this.read(folded, p.anchor !== "new", this.styled);
    if (slip !== null) this.problems.push(problem(slip, p.at, p.wrote));
    else for (const said of left) this.notes.push({ note: "part_left", at: p.at, said });
    this.owner = p.anchor === "new" ? null : p.anchor;
    if (content === null) return;
    const row = alignedRow(content, this.ruled.columns.get(p.at.line), p.anchor !== "new");
    const line = lineOf(row, p.anchor, p.at);
    const underRule = line.kind === "row" && this.ruled.under.has(p.at.line);
    this.lines.push(line.kind !== "row" ? line : { ...line, ...(underRule ? { underRule } : {}), ...(p.goesOn > 0 ? { goesOn: p.goesOn } : {}) });
  }
}

function lineOf(content: Content, anchor: AnchorId | "new", at: LineAt): FolderLine {
  if (content.k === "row") {
    const { ids, looks, fills, above, forms } = content;
    const named = ids?.some((c) => c.some((id) => id !== null)) === true;
    const looked = looks?.some((c) => c.some((l) => l.length > 0)) === true;
    return {
      kind: "row",
      at,
      anchor,
      cells: content.cells,
      ...(named && ids !== undefined ? { ids } : {}),
      ...(looked && looks !== undefined ? { looks } : {}),
      ...(fills === undefined ? {} : { fills }),
      ...(above === undefined ? {} : { above }),
      ...(forms === undefined ? {} : { forms }),
      ...(content.nested === true ? { nested: true as const } : {}),
      ...(content.height === undefined ? {} : { height: content.height }),
    };
  }
  if (content.k === "fixed")
    return {
      kind: "fixed",
      at,
      anchor,
      raw: content.raw,
      ...(content.meta === undefined ? {} : { meta: content.meta }),
      ...(content.nested === true ? { nested: true as const } : {}),
    };
  return {
    kind: "block",
    at,
    anchor,
    meta: content.meta,
    marker: content.marker,
    label: content.label,
    text: content.text,
  };
}

const looked = (tokens: readonly InlineToken[]): boolean =>
  tokens.some((t) => (t.t === "link" ? looked(t.children) : "look" in t));

/** Whether the words hold a [words]{look}, or a { } of face words after none, which no line of notes.md takes. */
function typesLook(words: string): boolean {
  const { tokens, badLook, looseLook } = parseInline(words, true);
  return badLook !== undefined || looseLook !== undefined || looked(tokens);
}

const NOTE_LOOK_SLIP: Slip = {
  code: "line_unparsed",
  said: "A note's words take no font, size or colour of their own: write them without the [ ]{…}, or write \\[ and \\{ for the signs themselves.",
  instead: null,
};

const NOTE_LINE = /^(?:\[([^\]^][^\]]*)\] )?\[\^(e?)([0-9]+)\](:| |$)/u;

/** notes.md's line: [^n]: and the note's first paragraph after its own number, or [^n] and a later paragraph. */
export function readNote(content: string): Read {
  const m = NOTE_LINE.exec(content);
  if (m === null) {
    const said = "A line of notes.md starts with its note's [^n].";
    return { content: null, slip: { code: "line_unparsed", said, instead: null } };
  }
  const words = breaksOf(content.slice(m[0].length));
  const text = parseInline(words);
  const own: InlineToken[] =
    m[4] === ":"
      ? [{ t: "atom", atom: "note_ref", token: `⟦${m[2] === "e" ? "en" : "fn"} ${m[3] ?? ""}⟧` }]
      : [];
  const block: Content = {
    k: "block",
    meta: m[1] === undefined ? [] : leadWords(m[1]),
    marker: null,
    label: null,
    text: [...own, ...text.tokens],
  };
  const slip: Slip | null =
    text.unclosed === null
      ? typesLook(words)
        ? NOTE_LOOK_SLIP
        : null
      : {
          code: "markup_unclosed",
          said: `${text.unclosed} is opened and never closed.`,
          instead: null,
        };
  return { content: block, slip };
}

/** header-footer.md under protection: its title, then one "section n · kind: text" line per paragraph. */
function readProtected(file: FolderFile, text: string): FolderParse {
  const lines: FolderLine[] = [];
  const problems: FolderProblem[] = [];
  text
    .split("\n")
    .slice(1)
    .forEach((raw, i) => {
      const at = { file: file.path, line: i + 2 };
      if (raw.trim() === "") return;
      const attach = /^\s*↳ ?(.*)$/u.exec(raw);
      if (attach !== null) {
        lines.push({ kind: "attach", at, owner: null, raw: formed(attach[1] ?? "") });
        return;
      }
      const cut = raw.indexOf(": ");
      if (cut < 0) {
        const said = "A line of header-footer.md names its section and kind, then ': '.";
        problems.push(problem({ code: "line_unparsed", said, instead: null }, at, raw));
        return;
      }
      const read = parseInline(breaksOf(raw.slice(cut + 2)));
      const meta = [raw.slice(0, cut)];
      lines.push({
        kind: "block",
        at,
        anchor: "new",
        meta,
        marker: null,
        label: null,
        text: read.tokens,
      });
    });
  return { lines, problems, notes: [] };
}

/**
 * A new line directly above a row that can only be that new table's line, as [ … ] ⟦table⟧ is (diff/table-line.ts):
 * [ ] words alone, a table's look among them, where it would be an empty paragraph of a style its words do not name;
 * and a table's ⟦table⟧ typed with a list or heading marker before it, as - ⟦table⟧, where it would be text. The row
 * may be new or a line of the document's made a row, as ⟦table⟧ takes either.
 */
function tableHead(line: FolderLine, next: FolderLine | undefined): FolderLine {
  if (line.kind !== "block" || line.anchor !== "new" || line.label !== null) return line;
  if (next?.kind !== "row" || next.nested === true) return line;
  const words = line.text.filter((t) => t.t !== "text" || t.text.trim() !== "");
  const [only] = words;
  const typed = words.length === 1 && only?.t === "atom" ? newTableForm(only.token) : null;
  if (typed !== null && NEW_TABLE_LINE.test(typed))
    return { kind: "fixed", at: line.at, anchor: "new", raw: typed, meta: line.meta };
  if (line.marker !== null || words.length > 0 || !line.meta.some(isTableLook)) return line;
  return { kind: "fixed", at: line.at, anchor: "new", raw: "⟦table⟧", meta: line.meta };
}

export const parseFolderFile = (file: FolderFile, text: string): FolderParse => atOnce(parseSteps(file, text));

/** As parseFolderFile, in steps. README.md and styles.md hold no block. */
export function* parseSteps(file: FolderFile, text: string): Steps<FolderParse> {
  if (DESCRIPTIONS.has(file.path)) return { lines: [], problems: [], notes: [] };
  if (file.path === HEADER_FOOTER_FILE && !file.editable) return readProtected(file, text);
  if (file.path === NOTES_FILE)
    return yield* new Reader(file.path, readNote).run(text, file.text);
  if (file.path === HEADER_FOOTER_FILE)
    return yield* new Reader(file.path, readPlaced).run(tagsJoined(text), file.text);
  const spans = spansJoined(text, anchorsIn(file.text));
  yield;
  const read = yield* new Reader(file.path, readKept).run(spans, file.text);
  const lines = read.lines.map((l, i) => tableHead(l, read.lines[i + 1]));
  // A table's line takes its rows' height, which a paragraph's own refuses (line.ts readContent).
  const takes = (l: FolderLine): boolean =>
    l.kind === "fixed" && !(l.meta ?? []).some((w) => unread(w) && heightOf(w, "rows") === null);
  const heads = new Set(lines.flatMap((l, i) => (l !== read.lines[i] && takes(l) ? [l.at.line] : [])));
  return { ...read, lines, problems: read.problems.filter((p) => p.at === null || !heads.has(p.at.line)) };
}
