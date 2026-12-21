// A deck's notes pages drawn with every word of its speaker notes. LibreOffice writes notes that outgrow their page
// whole, the lines past its foot where no reader sees them, so its first drawing tells where each line falls; where
// some fall past the foot, the deck is drawn again with those notes a little smaller, or going on on pages of their
// own, and those pages are put after their slide's.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ConvertTarget } from "@agentic-office/contracts/render";
import type { Emu, Rect } from "@agentic-office/types";
import { savePackage } from "../core/opc/index.ts";
import { openObjects } from "../core/pdf/objects/index.ts";
import { reordered } from "../core/pdf/pages/index.ts";
import type { DeckModel } from "../core/pml/index.ts";
import { A, descendants, P } from "../core/pml/xml.ts";
import { textContent } from "../core/xml/access.ts";
import { converted, type DrawRefused } from "./convert.ts";
import { headHeight, notesCopy, type NotesAs, type NotesCopy, type OnBox } from "./notes-copy.ts";
import { notesLines, planOf, type NotesPlan, type NotesRoom } from "./notes-room.ts";
import { notesTexts, type NotesText } from "./notes-text.ts";
import { lettersOf, readPages, type ReadPage } from "./pages-read.ts";
import type { DrawTools } from "./tools.ts";

export interface NotesDrawn {
  readonly pdf: Uint8Array;
  /** The slide each page is of, by number: a slide whose notes go on has more than one. */
  readonly numbers: readonly number[];
  /** Each page as read; null when PDFium does not read the drawing. */
  readonly pages: readonly ReadPage[] | null;
  /** Each slide whose notes are drawn smaller than the notes page sets them, and the size of its smallest words. */
  readonly smaller: readonly { readonly slide: number; readonly pt: number }[];
}

const PT = 12_700;
/** The share of a notes page over the text of a page of its own: under where a header prints. */
const TOP = 0.075;
/** The room kept at a page's foot, half an inch: where its footer prints. */
const FOOT_PT = 36;
/** LibreOffice's inset over a box's first line, in points. */
const INSET = 3.6;

const rectOf = (n: NotesText): Rect | null =>
  n.box === null
    ? null
    : {
        x0: n.box.x / PT,
        top: n.box.y / PT,
        x1: (n.box.x + n.box.w) / PT,
        bottom: (n.box.y + n.box.h) / PT,
      };

/** The words of the notes page's other shapes, as their lines read. */
function otherWords(n: NotesText): Set<string> {
  const out = new Set([String(n.slide + 1)]);
  for (const s of descendants(n.t, n.t.root, "sp", P))
    if (s !== n.shape)
      for (const p of descendants(n.t, s, "p", A)) out.add(lettersOf(textContent(n.t, p)));
  return out;
}

function roomOf(n: NotesText, deck: DeckModel, page: ReadPage): NotesRoom | null {
  const box = rectOf(n);
  const slide = deck.slides[n.slide];
  if (box === null || slide === undefined) return null;
  const foot = Math.min(page.h, Math.max(box.bottom, page.h - FOOT_PT));
  return { box, foot, top: page.h * TOP + INSET + headHeight(n, slide, box.x1 - box.x0) };
}

/** What each slide's notes need, by the slide's place; those that fit are not in it. */
function plansOf(
  notes: readonly NotesText[],
  deck: DeckModel,
  pages: readonly ReadPage[],
  numbers: readonly number[],
): Map<number, NotesPlan> {
  const out = new Map<number, NotesPlan>();
  for (const n of notes) {
    const page = pages[numbers.indexOf(n.slide + 1)];
    const room = page === undefined ? null : roomOf(n, deck, page);
    if (page === undefined || room === null) continue;
    const lines = page.lines.filter((l) => l.rect.top < room.foot);
    const past = page.lines.filter((l) => l.rect.top >= room.foot);
    const others = otherWords(n);
    const own = notesLines([...lines, ...past.filter((l) => !others.has(l.letters))], room.box);
    const plan = planOf(own, n.paras, n.smallest, room);
    if (plan !== null) out.set(n.slide, plan);
  }
  return out;
}

/** The page order that puts each page added at the end after its slide's own, and each page's slide number. */
function ordered(numbers: readonly number[], added: readonly number[]): { at: number; number: number }[] {
  return numbers.flatMap((number, at) => [
    { at, number },
    ...added.flatMap((slide, k) => (slide + 1 === number ? [{ at: numbers.length + k, number }] : [])),
  ]);
}

interface Source {
  readonly name: string;
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** The number of each slide drawn, in order. */
  readonly numbers: readonly number[];
  readonly target: ConvertTarget;
}

type Round = (Omit<NotesDrawn, "smaller"> & { readonly ok: true }) | DrawRefused;

async function round(s: Source, copy: NotesCopy, tools: DrawTools): Promise<Round> {
  const pdf = await converted(tools.converter, { name: s.name, bytes: savePackage(copy.doc) }, s.target, tools.left());
  if (!pdf.ok) return pdf;
  const order = ordered(s.numbers, copy.added);
  const opened = copy.added.length === 0 ? null : await openObjects(pdf.pdf);
  const moved = opened?.ok === true ? reordered(opened.doc, order.map((o) => o.at)) : null;
  if (copy.added.length > 0 && moved === null)
    return { ok: false, why: "unreadable", detail: "the pages the notes go on to could not be put in order" };
  const bytes = moved ?? pdf.pdf;
  return { ok: true, pdf: bytes, numbers: order.map((o) => o.number), pages: await readPages(bytes, tools.engine) };
}

/** How each slide's notes that do not fit are first drawn again: smaller where that is enough, else going on. */
const firstTry = (plans: ReadonlyMap<number, NotesPlan>): Map<number, NotesAs> =>
  new Map(
    [...plans].map(([slide, p]) => [slide, p.smaller === null ? { cuts: p.cuts } : { share: p.smaller }]),
  );

/** The deck's notes pages, every line of the notes on a page. */
export async function drawNotes(s: Source, tools: DrawTools): Promise<(NotesDrawn & { ok: true }) | DrawRefused> {
  const notes = notesTexts(s.doc, s.deck);
  const none: OnBox = { top: 0 as Emu, foot: 0 as Emu };
  let best = await round(s, notesCopy(s.doc, s.deck, notes, new Map(), none), tools);
  if (!best.ok) return best;
  const done = (as: ReadonlyMap<number, NotesAs>, r: Omit<NotesDrawn, "smaller">): NotesDrawn & { ok: true } => ({
    ok: true,
    pdf: r.pdf,
    numbers: r.numbers,
    pages: r.pages,
    smaller: notes.flatMap((n) => {
      const how = as.get(n.slide);
      return how !== undefined && "share" in how ? [{ slide: n.slide + 1, pt: n.smallest * how.share }] : [];
    }),
  });
  const h = best.pages?.[0]?.h ?? 0;
  // A drawing that is not a page a slide tells nothing of which notes a page holds.
  if (best.pages === null || best.pages.length !== s.numbers.length) return done(new Map(), best);
  const plans = plansOf(notes, s.deck, best.pages, s.numbers);
  let as = firstTry(plans);
  let drawnAs: ReadonlyMap<number, NotesAs> = new Map();
  const on: OnBox = { top: Math.round(h * TOP * PT) as Emu, foot: Math.round((h - FOOT_PT) * PT) as Emu };
  while (as.size > 0) {
    const next = await round(s, notesCopy(s.doc, s.deck, notes, as, on), tools);
    // The drawing before it stands: the receipt says what it lacks.
    if (!next.ok) break;
    best = next;
    drawnAs = as;
    const still = next.pages === null ? new Map<number, NotesPlan>() : plansOf(notes, s.deck, next.pages, next.numbers);
    const small = [...still.keys()].filter((slide) => "share" in (as.get(slide) ?? {}));
    if (small.length === 0) break;
    as = new Map([...as, ...small.map((slide) => [slide, { cuts: plans.get(slide)?.cuts ?? [] }] as const)]);
  }
  return done(drawnAs, best);
}
