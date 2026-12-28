// insert_note resolved: a note reference after the words, and a new footnote or endnote that holds the blocks. Word
// holds notes in the body only (inference), so a note on a header, footer, note or comment block is refused. The note
// takes the document's note text and reference styles, each added as Word's built-in where the document lacks it, as
// Word adds them with a document's first note.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { InsertNote, OpId } from "@agentic-office/types";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { ownBy, refuse, found, type Context, type Found } from "../ops/targets.ts";
import { builtinStyle, builtinXml } from "../styles/builtins.ts";
import type { Definition } from "../styles/define.ts";
import { linkStyle } from "../styles/index.ts";
import { NOTE_PARTS, noteStyles, related } from "../wml/index.ts";
import { edgeAt, type Edge } from "./edges.ts";
import { resolveNewLinks, textBlocks, type LinkSpan, type TextBlock } from "./new-links.ts";
import { issue, resolveWords, type Words } from "./words.ts";

/** The style ids a note's paragraphs and its reference runs take; null: none to name (no styles part). */
export interface NoteLook {
  readonly text: string | null;
  readonly reference: string | null;
  /** A link's words' character style; null where the note holds no link. */
  readonly link: string | null;
}

export interface NotePlan {
  readonly k: "note";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly words: Words;
  readonly kind: "fn" | "en";
  /** Where the reference run goes: right after the words. */
  readonly at: Edge;
  readonly blocks: readonly TextBlock[];
  readonly links: readonly (readonly LinkSpan[])[];
  readonly look: NoteLook;
  /** The built-in note styles the document lacks, which the batch adds (styles/define.ts). */
  readonly defines: readonly Definition[];
}

/**
 * The note styles of `kind`, and with `linked` a link's: the document's own, else Word's built-ins added; none where no
 * styles part is.
 */
function noteLook(
  c: Context,
  kind: "fn" | "en",
  linked: boolean,
): { look: NoteLook; defines: Definition[] } {
  const theirs = linked ? linkStyle(c.wdoc.sheet) : null;
  const link = theirs?.built === null ? theirs.id : null;
  const own = { ...noteStyles(c.wdoc.sheet, NOTE_PARTS[kind]), link };
  if (related(relationshipsOf(c.state.doc, mainDocumentPart(c.state.doc)), "styles") === null)
    return { look: own, defines: [] };
  const defines: Definition[] = [];
  const add = (id: string | null, name: string, type: "paragraph" | "character"): string | null => {
    if (id !== null) return id;
    const built = builtinStyle(c.wdoc.sheet, name, type);
    if (built === null) return null;
    defines.push({ k: "style", id: built.id, xml: builtinXml(c.wdoc.sheet, built) });
    return built.id;
  };
  const [text, reference] = [NOTE_PARTS[kind].textStyle[0], NOTE_PARTS[kind].referenceStyle[0]];
  return {
    look: {
      text: add(own.text, text, "paragraph"),
      reference: add(own.reference, reference, "character"),
      link: linked ? add(own.link, "Hyperlink", "character") : null,
    },
    defines,
  };
}

const WHERE: Readonly<Record<string, string>> = {
  hdr: "a header",
  ftr: "a footer",
  fn: "a footnote",
  en: "an endnote",
  cmt: "a comment",
};

export function resolveNote(c: Context, op: InsertNote, index: number, id: OpId): Found<NotePlan> {
  const path = `ops[${index}]`;
  const words = resolveWords(c, op, index, path);
  if (!words.ok) return words;
  const w = words.value;
  const scope = w.target.block.scope;
  if (scope !== "body")
    return refuse(
      issue(
        `${path}.anchor`,
        `{${w.target.anchor}} is in ${WHERE[scope.replace(/\d+$/u, "")] ?? scope}, which holds no notes in Word`,
        "the anchor of a body block",
      ),
    );
  for (const [k, b] of op.blocks.entries())
    if (b.like !== undefined)
      return refuse(
        issue(`${path}.blocks[${k}].like`, "a note's blocks take the note style", "no like"),
      );
  const blocks = textBlocks(op.blocks, index, `${path}.blocks`);
  if (!blocks.ok) return blocks;
  const links = resolveNewLinks(c, op.blocks, `${path}.blocks`);
  if (!links.ok) return refuse(links.reason);
  const at = edgeAt({ words: w, own: ownBy(c.stamp), path, parts: true }, w.span.to, "close");
  if (!("k" in at)) return refuse(at);
  const { look, defines } = noteLook(
    c,
    op.kind,
    links.spans.some((l) => l.length > 0),
  );
  return found({
    k: "note",
    index,
    op: id,
    notes: w.notes,
    words: w,
    kind: op.kind,
    at,
    blocks: blocks.value,
    links: links.spans,
    look,
    defines,
  });
}
