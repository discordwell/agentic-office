// What the honesty check compares beyond text: each story's paragraphs with their own and their runs' properties, its
// tables with their rows and cells, and its sections, as canonical strings in document order. Adjacent runs with one
// set of properties are one, since a write splits a run where it edits, as are adjacent pending changes of one author
// and date, whose ids alone differ where a comment's marker split one. The marks of a comment the turn wrote are
// left out: comments are not revisions, and checks/comments.ts judges them as threads. So are a bookmark's the turn
// declared (add_bookmark), which no revision records either, a section's reference to a header or footer the turn
// made as its own copy, and one that names the part the section before shows, which changes nothing it shows.
import type { DocState } from "@agentic-office/contracts";
import type { PartName, StoryScope } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { attributesOf, decodeAttribute, TOKEN } from "../xml/index.ts";
import { linkCodes, type Named, type WBlock } from "../wml/index.ts";
import { VML_SHAPES } from "../wml/objects.ts";
import { attr, children, placesOf, text } from "../wml/names.ts";
import { FIELD_STATE, heldByBox, isBoxControl } from "./form-state.ts";
import { followingReferences } from "../wml/sections.ts";

export type PrintKind = "paragraph" | "run" | "table" | "row" | "cell" | "section";
export interface Print {
  readonly what: PrintKind;
  /** Token index of the element, for the block it belongs to. */
  readonly at: number;
  readonly text: string;
}
interface StoryPrint {
  readonly scope: StoryScope;
  readonly part: PartName;
  readonly prints: readonly Print[];
}

/** An element a story's prints are made of, and the block that was read of it alone. */
interface Piece {
  readonly at: number;
  readonly block: WBlock | null;
}
/** A story as its pieces, in order, and the prints of each. */
export interface StoryPieces {
  readonly scope: StoryScope;
  readonly part: PartName;
  readonly pieces: readonly Piece[];
  readonly printsOf: (piece: Piece) => readonly Print[];
}

const WRAPPERS = new Set([
  "w:hyperlink",
  "w:ins",
  "w:del",
  "w:moveFrom",
  "w:moveTo",
  "w:fldSimple",
  "w:sdt",
  "w:sdtContent",
  "w:smartTag",
  "w:customXml",
  "w:dir",
  "w:bdo",
]);
const SKIPPED = new Set(["w:proofErr"]);
/**
 * Pending changes whose w:id names them and gives no look: a new comment's marker inside one splits it in two halves
 * of one author and date, the second under a new id, as Word writes it (comments/place.ts), and the halves are one. So
 * are the pieces of a run under a pending format change that an edit splits (revisions/write/split-formats.ts).
 */
const NAMED = new Set(["w:ins", "w:del", "w:rPrChange"]);
/**
 * What honesty compares apart (constructs.ts): a paragraph's links and inline controls, and a text box's links alone.
 * Their tags read as nothing, the codes of a link's field too.
 */
export type Apart = "none" | "links" | "links and controls";
const APART: Readonly<Record<Apart, ReadonlySet<string>>> = {
  none: new Set(),
  links: new Set(["w:hyperlink"]),
  "links and controls": new Set(["w:hyperlink", "w:sdt", "w:sdtContent"]),
};
const APART_PROPS = new Set(["w:sdtPr", "w:sdtEndPr"]);
const MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"]);
const BOOKMARKS = new Set(["w:bookmarkStart", "w:bookmarkEnd"]);

/**
 * A range mark or a reference of a comment `fresh` names by its w:id, or a start or end of a bookmark it names as
 * "bookmark <w:id>".
 */
const freshMark = (n: Named, el: number, fresh: ReadonlySet<string>): boolean => {
  const name = n.name[el] ?? "";
  const id = attr(n, el, "w", "id") ?? "";
  return (MARKS.has(name) && fresh.has(id)) || (BOOKMARKS.has(name) && fresh.has(`bookmark ${id}`));
};

/**
 * A page size's orientation where its width and height already give it, which says nothing more: a tracked change
 * records it stated, as Word does, where the file may have left it out (revisions/write/props.ts).
 */
function unsaid(el: string, list: readonly { name: string; value: string }[]): string | null {
  if (el !== "w:pgSz") return null;
  const of = (name: string): number => Number(list.find((a) => a.name === name)?.value ?? NaN);
  return of("w:w") > of("w:h") ? "landscape" : "portrait";
}

/** The attributes that hold a picture's alt text and size, which honesty compares apart (pictures.ts). */
const UNTRACKED: { readonly [element: string]: readonly string[] | undefined } = {
  "wp:docPr": ["descr", "title"],
  "pic:cNvPr": ["descr"],
  "wp:extent": ["cx", "cy"],
  "a:ext": ["cx", "cy"],
  ...Object.fromEntries(VML_SHAPES.map((name) => [name, ["alt", "style"]])),
};
/** What names a picture's file and cuts it to its frame, compared there too. */
const IMAGES = new Set(["a:blip", "a:srcRect", "v:imagedata"]);

function attributes(n: Named, el: number, id = true): string {
  const apart = UNTRACKED[n.name[el] ?? ""] ?? [];
  const list = attributesOf(n.t, el)
    .filter((a) => !a.name.startsWith("xmlns") && (id || !a.name.endsWith(":id")))
    .filter((a) => !apart.includes(a.name))
    .map((a) => ({ name: a.name, value: decodeAttribute(a.raw) }));
  const orient = unsaid(n.name[el] ?? "", list);
  return list
    .filter((a) => !(a.name === "w:orient" && a.value === orient))
    .map((a) => `${a.name}=${a.value}`)
    .sort()
    .join(" ");
}

/**
 * A properties element with no attributes, holding nothing or only such elements, says what its absence says. Rejecting
 * a row's, a cell's or a paragraph mark's revision takes the properties element it emptied (decide.ts), where the base
 * may have had it empty, as a LibreOffice-saved table does.
 */
const CONTAINERS = new Set(["w:pPr", "w:rPr", "w:trPr", "w:tcPr", "w:tblPr", "w:tblPrEx"]);
function bare(n: Named, el: number): boolean {
  return (
    attributes(n, el) === "" &&
    children(n, el).every((c) => CONTAINERS.has(n.name[c] ?? "") && bare(n, c))
  );
}

/** A text box's blocks as a story's print: a tracked edit splits its runs too, and Reject leaves them split. */
function boxed(n: Named, content: number): string {
  const prints: Print[] = [];
  blocks(n, content, prints, new Set(), "links", new Set());
  return prints.map((p) => `<${p.what}>${p.text}</${p.what}>`).join("");
}

/** A picture's own file, crop or share of the page; not a shape's fill, which no operation changes. */
const isImage = (n: Named, el: number): boolean =>
  (IMAGES.has(n.name[el] ?? "") && ["pic:blipFill", ...VML_SHAPES].includes(n.name[n.t.parent[el] ?? -1] ?? "")) ||
  /\}:sizeRel[HV]$/u.test(n.name[el] ?? "");

/** An element with its attributes sorted and its children, canonical; text content kept as it is. Empty properties
 * elements are left out. */
export function canonical(n: Named, el: number, skip: ReadonlySet<string> = new Set()): string {
  const name = n.name[el] ?? "";
  const attrs = attributes(n, el, !NAMED.has(name));
  if (n.t.kind[el] === TOKEN.empty) return `<${name} ${attrs}/>`;
  if (name === "w:txbxContent") return `<${name}>${boxed(n, el)}</${name}>`;
  const kids = children(n, el).filter(
    (c) => !skip.has(n.name[c] ?? "") && !isImage(n, c) && !(CONTAINERS.has(n.name[c] ?? "") && bare(n, c)),
  );
  const body = kids.length === 0 ? text(n, el) : kids.map((c) => canonical(n, c)).join("");
  return `<${name} ${attrs}>${body}</${name}>`;
}

const MATH_TEXT = new Set(["m:t", "w:t", "w:delText"]);
const ownProps = (n: Named, el: number): boolean => (n.name[el] ?? "").endsWith("rPr");

/**
 * An equation, canonical, but adjacent math runs of one set of properties are one, their texts joined: a tracked edit
 * splits a run where it edits inside an equation too (constructs/write-equation.ts), and Reject leaves it split.
 */
function mathCanonical(n: Named, el: number): string {
  const name = n.name[el] ?? "";
  const kids = children(n, el);
  if (n.t.kind[el] === TOKEN.empty || kids.length === 0) return canonical(n, el);
  // Each child: a run's key (its attributes and properties) and joined texts, or another element's canonical form.
  const out: { key: string | null; body: string }[] = [];
  for (const c of kids) {
    if (n.name[c] !== "m:r") {
      out.push({ key: null, body: mathCanonical(n, c) });
      continue;
    }
    const parts = children(n, c);
    const key = `${attributes(n, c)}|${parts
      .filter((k) => ownProps(n, k))
      .map((k) => canonical(n, k))
      .join("")}`;
    const body = parts
      .filter((k) => !ownProps(n, k))
      .map((k) => (MATH_TEXT.has(n.name[k] ?? "") ? text(n, k) : canonical(n, k)))
      .join("");
    const last = out.at(-1);
    if (last !== undefined && last.key === key) last.body += body;
    else out.push({ key, body });
  }
  const shown = out.map((x) => (x.key === null ? x.body : `<m:r ${x.key}>${x.body}</m:r>`));
  return `<${name} ${attributes(n, el)}>${shown.join("")}</${name}>`;
}

/** A field's marker with its form data less the state of the field (form-state.ts). */
function fieldMark(n: Named, mark: number): string {
  const data = children(n, mark).find((c) => n.name[c] === "w:ffData");
  if (data === undefined) return canonical(n, mark);
  const parts = children(n, data).map((c) => canonical(n, c, FIELD_STATE));
  return `<w:fldChar ${attributes(n, mark)}><w:ffData>${parts.join("")}</w:ffData></w:fldChar>`;
}

function runContent(n: Named, run: number, fresh: ReadonlySet<string>, apart: Apart): string {
  return children(n, run)
    .filter((c) => n.name[c] !== "w:rPr" && !freshMark(n, c, fresh))
    .map((c) => {
      const name = n.name[c] ?? "";
      if (name === "w:t" || name === "w:delText") return text(n, c);
      if (name === "w:instrText" || name === "w:delInstrText") return `⟨${text(n, c)}⟩`;
      // A note's ids go in reference order when a note comes or goes (wml/note-parts.ts idsInOrder): the text check
      // compares the note each reference names.
      if (name === "w:footnoteReference" || name === "w:endnoteReference")
        return `<${name} ${attributes(n, c, false)}/>`;
      if (name === "w:fldChar" && apart === "links and controls") return fieldMark(n, c);
      return canonical(n, c);
    })
    .join("");
}

/** A run's own look, "" for one of none, an empty w:rPr as LibreOffice writes one included. */
function runLook(n: Named, run: number): string {
  const rPr = children(n, run).find((k) => n.name[k] === "w:rPr");
  return rPr === undefined || bare(n, rPr) ? "" : canonical(n, rPr);
}

/** A paragraph's inline content: runs merged by their wrappers and properties, other markup in place. */
function inline(n: Named, p: number, fresh: ReadonlySet<string>, apart: Apart): string {
  const items: { key: string; body: string }[] = [];
  const add = (key: string, body: string): void => {
    const last = items.at(-1);
    if (last !== undefined && last.key === key) last.body += body;
    else items.push({ key, body });
  };
  const controls = apart === "links and controls";
  if (controls && heldByBox(n, p)) return "check box";
  const codes = apart === "none" ? null : linkCodes(n, p);
  const walk = (el: number, context: string): void => {
    for (const c of children(n, el)) {
      const name = n.name[c] ?? "";
      if (codes?.has(c) === true) {
        if (name === "w:fldSimple") walk(c, context);
        continue;
      }
      if (name === "w:pPr" || name === "w:rPr" || SKIPPED.has(name) || freshMark(n, c, fresh))
        continue;
      if (controls && APART_PROPS.has(name)) continue;
      if (controls && isBoxControl(n, c)) {
        items.push({ key: `${context}|check box`, body: "" });
        continue;
      }
      if (APART[apart].has(name)) {
        walk(c, context);
        continue;
      }
      if (name === "w:r") {
        const content = children(n, c).filter((k) => n.name[k] !== "w:rPr");
        if (content.length > 0 && content.every((k) => freshMark(n, k, fresh))) continue;
        add(`${context}|${runLook(n, c)}`, runContent(n, c, fresh, apart));
      } else if (name === "w:fldSimple") {
        // As the complex field it stands for, which a tracked deletion writes and Reject leaves.
        const first = children(n, c).find((k) => n.name[k] === "w:r") ?? -1;
        const key = `${context}|${first < 0 ? "" : runLook(n, first)}`;
        const flags = ["dirty", "fldLock"]
          .flatMap((f) =>
            attr(n, c, "w", f) === undefined ? [] : [`w:${f}=${attr(n, c, "w", f)}`],
          )
          .join(" ");
        const begin = ["w:fldCharType=begin", flags]
          .filter((x) => x !== "")
          .sort()
          .join(" ");
        add(
          key,
          `<w:fldChar ${begin}/>⟨${attr(n, c, "w", "instr") ?? ""}⟩<w:fldChar w:fldCharType=separate/>`,
        );
        walk(c, context);
        add(key, "<w:fldChar w:fldCharType=end/>");
      } else if (WRAPPERS.has(name)) {
        walk(c, `${context}<${name} ${attributes(n, c, !NAMED.has(name))}>`);
      } else if (name === "m:oMath" || name === "m:oMathPara")
        items.push({ key: mathCanonical(n, c), body: "" });
      else items.push({ key: canonical(n, c), body: "" });
    }
  };
  walk(p, "");
  return items.map((i) => `${i.key}[${i.body}]`).join("");
}

const REFERENCES = new Set(["w:headerReference", "w:footerReference"]);

/** A section's page numbering less the number its first page shows, "" where it says nothing else. */
function numbering(n: Named, el: number): string {
  const rest = attributesOf(n.t, el)
    .filter((a) => !a.name.startsWith("xmlns") && a.name !== "w:start")
    .map((a) => `${a.name}=${decodeAttribute(a.raw)}`)
    .sort();
  return rest.length === 0 ? "" : `<w:pgNumType ${rest.join(" ")}/>`;
}

/**
 * A section's properties, canonical, but its references to parts `fresh` names as "reference <r:id>": a header or
 * footer the turn made as the section's own copy of the one it showed, which no revision records (ops/section-own.ts),
 * and those `follows` names, which name the part the section before shows (wml/sections.ts); and but the number its
 * page numbers restart at, which Word tracks no change of, so Reject leaves it as written (ops/section.ts).
 */
function sectionText(
  n: Named,
  sect: number,
  fresh: ReadonlySet<string>,
  follows: ReadonlySet<number>,
): string {
  const made = (c: number): boolean =>
    follows.has(c) ||
    (REFERENCES.has(n.name[c] ?? "") && fresh.has(`reference ${attr(n, c, "r", "id") ?? ""}`));
  const name = n.name[sect] ?? "";
  const kids = children(n, sect)
    .filter((c) => !made(c))
    .map((c) => (n.name[c] === "w:pgNumType" ? numbering(n, c) : canonical(n, c)));
  return `<${name} ${attributes(n, sect)}>${kids.join("")}</${name}>`;
}

function paragraph(
  n: Named,
  p: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: Apart,
  follows: ReadonlySet<number>,
): void {
  const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
  const sect =
    pPr === undefined ? undefined : children(n, pPr).find((c) => n.name[c] === "w:sectPr");
  out.push({
    what: "paragraph",
    at: p,
    text: pPr === undefined || bare(n, pPr) ? "" : canonical(n, pPr, new Set(["w:sectPr"])),
  });
  out.push({ what: "run", at: p, text: inline(n, p, fresh, apart) });
  if (sect !== undefined)
    out.push({ what: "section", at: p, text: sectionText(n, sect, fresh, follows) });
}

function table(
  n: Named,
  tbl: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: Apart,
  follows: ReadonlySet<number>,
): void {
  const props = children(n, tbl).filter(
    (c) => n.name[c] === "w:tblPr" || n.name[c] === "w:tblGrid",
  );
  out.push({ what: "table", at: tbl, text: props.map((c) => canonical(n, c)).join("") });
  for (const tr of children(n, tbl).filter((c) => n.name[c] === "w:tr")) {
    const rowProps = children(n, tr).filter(
      (c) => (n.name[c] === "w:trPr" || n.name[c] === "w:tblPrEx") && !bare(n, c),
    );
    const cells = children(n, tr).filter((c) => n.name[c] === "w:tc");
    out.push({
      what: "row",
      at: tr,
      text: `${cells.length}:${rowProps.map((c) => canonical(n, c)).join("")}`,
    });
    for (const tc of cells) {
      const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr" && !bare(n, c));
      out.push({ what: "cell", at: tc, text: tcPr === undefined ? "" : canonical(n, tcPr) });
      blocks(n, tc, out, fresh, apart, follows);
    }
  }
}

function blocks(
  n: Named,
  container: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: Apart,
  follows: ReadonlySet<number>,
): void {
  for (const c of children(n, container)) block(n, c, out, fresh, apart, follows);
}

function block(
  n: Named,
  c: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: Apart,
  follows: ReadonlySet<number>,
): void {
  const name = n.name[c] ?? "";
  if (name === "w:p") paragraph(n, c, out, fresh, apart, follows);
  else if (name === "w:tbl") table(n, c, out, fresh, apart, follows);
  else if (name === "w:sectPr")
    out.push({ what: "section", at: c, text: sectionText(n, c, fresh, follows) });
  else if (name !== "w:tc" && n.t.kind[c] === TOKEN.start)
    blocks(n, c, out, fresh, apart, follows);
}

/** The pieces of a part whose story reads as `read`: the elements its blocks were read of, and what stands beside them. */
function piecesOf(n: Named, read: readonly WBlock[]): Piece[] {
  const out: Piece[] = [];
  const sections = placesOf(n, "w:sectPr");
  let [next, section] = [0, 0];
  const walk = (container: number): void => {
    for (const c of children(n, container)) {
      const start = (b: WBlock | undefined): number => (b === undefined ? n.t.count : b.k === "p" ? (b.held?.at ?? b.at) : b.at);
      while (start(read[next]) < c) next++;
      const b = start(read[next]) === c ? (read[next] ?? null) : null;
      const name = n.name[c] ?? "";
      if (b === null && name !== "w:p" && name !== "w:tbl" && name !== "w:sectPr") {
        if (name !== "w:tc") walk(c);
        continue;
      }
      // What a section shows hangs on the ones before it.
      while ((sections[section] ?? n.t.count) < c) section++;
      out.push({ at: c, block: (sections[section] ?? n.t.count) < (n.t.pair[c] ?? c) ? null : b });
    }
  };
  walk(n.t.root);
  return out;
}

/**
 * Each story's pieces, in the view's story order. `fresh`: the w:ids of comments the turn wrote. `apart`: what of
 * its paragraphs is left out, for honesty, which compares it apart; a text box's links always are.
 */
export function storyPieces(
  state: DocState,
  fresh: ReadonlySet<string> = new Set(),
  apart: Apart = "none",
): StoryPieces[] {
  const view = viewOf(state.doc);
  const seen = new Set<PartName>();
  const out: StoryPieces[] = [];
  view.stories.forEach((s, k) => {
    const story = view.wdoc.stories[k];
    if (story === undefined || seen.has(s.part)) return;
    seen.add(s.part);
    const n = story.named;
    const follows =
      s.scope === "body"
        ? followingReferences(n, relationshipsOf(state.doc, s.part))
        : new Set<number>();
    const printsOf = (piece: Piece): Print[] => {
      const prints: Print[] = [];
      block(n, piece.at, prints, fresh, apart, follows);
      return prints;
    };
    out.push({ scope: s.scope, part: s.part, pieces: piecesOf(n, story.blocks), printsOf });
  });
  return out;
}

/** Each story's prints, in the view's story order. */
export const storyPrints = (state: DocState): StoryPrint[] =>
  storyPieces(state).map((s) => ({ scope: s.scope, part: s.part, prints: s.pieces.flatMap(s.printsOf) }));

/**
 * The prints of two drafts of a story, the first of the one with the first of the other and so on, but those of a block
 * that stands in both as it was, which say the same.
 */
export function* printsBeside(was: StoryPieces, now: StoryPieces | undefined): Generator<readonly [Print | undefined, Print | undefined]> {
  const [before, after] = [was.pieces, now?.pieces ?? []];
  let [i, j] = [0, 0];
  let [a, b]: [readonly Print[], readonly Print[]] = [[], []];
  let [x, y] = [0, 0];
  for (;;) {
    if (x >= a.length && y >= b.length)
      while (i < before.length && before[i]?.block !== null && before[i]?.block === after[j]?.block) [i, j] = [i + 1, j + 1];
    while (x >= a.length && i < before.length) [a, x] = [was.printsOf(before[i++] as Piece), 0];
    while (now !== undefined && y >= b.length && j < after.length) [b, y] = [now.printsOf(after[j++] as Piece), 0];
    if (x >= a.length && y >= b.length) return;
    yield [a[x++], b[y++]];
  }
}
