// A deck's folder laid out in memory, as the calls show it: each line of a slide's file with its name, the slide and the
// shape it is on, and the text a caller reads and writes, which has no anchor in it.
import type { Filed } from "@agentic-office/deck/as-filed";
import type { FiledLayout } from "@agentic-office/deck/laid-out";
import { chartFigures, type FolderPiece } from "@agentic-office/service/ao/deck";
import type { Box } from "../types.ts";
import type { DeckCell, DeckChart, DeckLine } from "./types.ts";

export interface Laid extends DeckLine {
  /** The folder's file it stands in, and its place there, from 0. */
  readonly file: string;
  readonly at: number;
  /** What stands before its text there: the spaces that place it under its box, and its anchor. */
  readonly lead: string;
}

const EMU_IN_POINT = 12_700;
const SPACES = 2;
const HEAD = /^# \{([a-z0-9]+)\} slide \d+/u;
const NOTES = /^notes \{([a-z0-9]+)\}:/u;
const OWN = /^( *)(\{([a-z0-9]+)\} )?(.*)$/u;
const FLAG = /^ *⚑/u;
const CELL = /\| \{([a-z0-9]+)\} ((?:[^|\\]|\\.)*) (?=\|)/gu;

const points = (b: NonNullable<FolderPiece["box"]>): Box => [b.x / EMU_IN_POINT, b.y / EMU_IN_POINT, b.w / EMU_IN_POINT, b.h / EMU_IN_POINT];

function chartOf({ doc, pieces }: Filed, p: FolderPiece): DeckChart | null {
  const model = pieces.get(p.anchor);
  const c = p.chart;
  if (c === null || model === undefined) return null;
  const { data } = c;
  const readOnly = c.readOnly ?? (data.from === "unreadable" ? data.why : data.from === "linked" ? `its figures stand in another file, ${data.target}` : null);
  return { type: c.type, title: c.title, ...chartFigures(doc, model), readOnly };
}

/** The word a chart's or an alt text's line begins with, which names it under its box: `title`, `series "Boats"`. */
const keyOf = (text: string): string => /^((?:series|label) "(?:[^"\\]|\\.|"(?!:))*"(?: \d+)?|[^:"]+?)(?::|$)/u.exec(text)?.[1] ?? text;

/** Every line of the slides' files, in their order. */
export function linesOf(layout: FiledLayout): Laid[] {
  const { base, shown, filed } = layout;
  return shown.slides.flatMap((s, i): Laid[] => {
    const slideId = filed.deck.slides[i]?.key ?? 0;
    const file = base.slides[i]?.file ?? "";
    const boxes = new Map<string, FolderPiece>();
    const walk = (ps: readonly FolderPiece[]): void => ps.forEach((p) => (boxes.set(p.anchor, p), walk(p.children)));
    walk(s.pieces);
    const place = { slide: s.number, slideId, file };
    const none = { shape: null, under: null, box: null };
    /** The boxes that the line at hand stands in, outermost first, each with how far in its line stands. */
    const open: { readonly piece: FolderPiece; readonly depth: number }[] = [];
    const names = new Map<string, number>();
    let isNotes = false;
    return (base.files[file] ?? "").split("\n").flatMap((raw, at): Laid[] => {
      if (raw === "" || FLAG.test(raw)) return [];
      const head = HEAD.exec(raw);
      if (head !== null)
        return [{ ...place, ...none, line: head[1] ?? "", part: "slide", kind: "slide", text: `# slide${raw.slice(head[0].length)}`, lead: "", at }];
      const notes = NOTES.exec(raw);
      if (notes !== null) {
        isNotes = true;
        return [{ ...place, ...none, line: notes[1] ?? "", part: "notes", kind: "notes", text: `notes:${raw.slice(notes[0].length)}`, lead: "", at }];
      }
      const [, pad = "", braced = "", anchor, rest = ""] = OWN.exec(raw) ?? [];
      const depth = pad.length / SPACES;
      if (isNotes)
        return [{ ...place, ...none, line: anchor ?? "", part: "notes", kind: "paragraph", under: s.notes.anchor, text: `${pad.slice(SPACES)}${rest}`, lead: `${" ".repeat(SPACES)}${braced}`, at }];
      const own = anchor === undefined ? undefined : boxes.get(anchor);
      // A box stands under the one it is a member of; whatever else stands further in is the last box's.
      while (open.length > 0 && (own === undefined ? depth <= (open.at(-1)?.depth ?? 0) : depth <= (open.at(-1)?.depth ?? 0))) open.pop();
      const holder = open.at(-1);
      const under = holder?.piece.anchor ?? null;
      if (own !== undefined) {
        open.push({ piece: own, depth });
        const chart = chartOf(filed, own);
        const box = own.box === null ? null : points(own.box);
        return [{ ...place, line: own.anchor, part: "slide", kind: "box", shape: own.file.id, under, box, text: rest, lead: `${pad}${braced}`, at, ...(chart === null ? {} : { chart }) }];
      }
      const inner = " ".repeat(((holder?.depth ?? -1) + 1) * SPACES);
      const on = { ...place, part: "slide", shape: holder?.piece.file.id ?? null, under, box: null, at } as const;
      if (rest.startsWith("| {")) {
        const cells = [...raw.matchAll(CELL)].map(([, cell = "", text = ""]): DeckCell => ({ cell, text }));
        return [{ ...on, line: `${cells[0]?.cell ?? ""}:row`, kind: "row", text: `| ${cells.map((c) => c.text).join(" | ")} |`, cells, lead: inner }];
      }
      if (anchor !== undefined)
        return [{ ...on, line: anchor, kind: "paragraph", text: `${pad.slice(inner.length)}${rest}`, lead: `${inner}${braced}` }];
      // Two series of one name are told apart by their place.
      const key = `${under ?? ""}:${keyOf(rest)}`;
      const nth = (names.get(key) ?? 0) + 1;
      names.set(key, nth);
      return [{ ...on, line: nth === 1 ? key : `${key} ${nth}`, kind: /^alt(?: title)?:/u.test(rest) ? "alt" : "chart", text: rest, lead: inner }];
    });
  });
}
