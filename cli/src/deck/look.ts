// A deck's slides drawn as the typed tools' doc.render draws them: LibreOffice through the session's converter, each
// slide a PNG 1,000 px on its long side, with the render's layout notes (text past its box or over other text, an empty
// lower part, text off the slide). `ao look` draws every slide, and names each slide this session's removals left
// mostly empty (emptied.ts) and each whose body text crowds a footer (footer-gap.ts); a save draws every slide it changed, so a look after it is one read. Each drawing's name is known before the call (slidePng), and a call replaces only the drawings of the
// slides it draws.
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { RENDER_IMAGES } from "@agentic-office/contracts";
import type { LayoutNote, RenderOutput } from "@agentic-office/contracts/render";
import { doing } from "@agentic-office/service/ao";
import { beforeLimit, LATE, limitOf, noneDrawn, spans, undrawn, type Limit } from "../limit.ts";
import { copyBytes } from "../check/copy-of.ts";
import { shownWrong } from "../check/deck-shown.ts";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { drawerOf, type Drawer } from "../drawer.ts";
import { boxedSaid } from "../boxed-letters.ts";
import { guessedSaid } from "../guessed-colours.ts";
import { drawnIn } from "../look.ts";
import { aoPorts } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { noAnswerIn } from "@agentic-office/host/soffice";
import { pathsOf, readHost } from "@agentic-office/host/state";
import type { Drawings, Said } from "../verbs.ts";
import { deckOf, emptiedNote, emptiedSlides } from "./emptied.ts";
import { crowdedFeet, crowdedNote } from "./footer-gap.ts";
import { openDeckTurn } from "./engine.ts";
import type { DeckTurn } from "@agentic-office/deck/turn";
import {
  clearDrawings,
  deckLookAt,
  hiddenSlides,
  leavingNoFolder,
  slideAnchors,
  slidePng,
} from "./look-at.ts";
import { beforeLines, rightStill, showing, showsOf, type Before, type Shows } from "../picture-shows.ts";
import { slidesAsOpened, slidesShow } from "./slide-shows.ts";

interface Drawn {
  readonly paths: string[];
  readonly lines: string[];
  readonly notes: string[];
}

const legendLine = (l: RenderOutput["legend"][number]): string =>
  `slide ${l.slide?.number ?? l.page}${l.slide?.hidden === true ? " (hidden)" : ""}: ${l.first === null ? "(no text)" : `"${l.first}"`}${l.last === null || l.last === l.first ? "" : ` … "${l.last}"`}`;

/** The slides drawn, in order, by anchor, with what each drawing shows, and which notes on a slide are told. */
interface Slides {
  readonly anchors: readonly string[];
  readonly shows: readonly Shows[];
  readonly tells: (note: LayoutNote, slide: string) => boolean;
  /** The words of the note on how many slides the deck has. */
  readonly counted: (text: string) => string;
}

/** A note on an empty lower part of one of the slides something else names for it. */
const lowerOf = (n: LayoutNote, slides: ReadonlySet<string>, slide: string): boolean =>
  n.kind === "empty_lower_part" && slides.has(slide);

/** Where slide n's drawing goes, and what it shows. */
const pictureOf = (dir: string, { anchors, shows }: Slides, n: number): { path: string; shows: Shows } => ({
  path: join(dir, slidePng({ number: n, anchor: anchors[n - 1] ?? "slide" }, anchors.length)),
  shows: shows[n - 1] ?? showsOf(""),
});

/**
 * One doc.render call's slides written to `dir`; null when nothing could be drawn. One that ends after the limit writes
 * nothing: the call answered without it.
 */
async function drawCall(
  t: DeckTurn,
  dir: string,
  input: object,
  d: Drawn,
  at: Slides & { readonly limit: Limit },
): Promise<string | null> {
  const { limit } = at;
  const out = await t.s.docRender(input, t.call(), { images: true });
  if ("outcome" in out) return out.reason.code;
  const o = out.output;
  if (o.failed !== null) return o.failed.code;
  if (limit.left() <= 0) return "deadline";
  mkdirSync(dir, { recursive: true });
  for (const png of out.pngs) {
    const legend = o.legend.find((l) => l.page === png.page);
    // A page is the drawing's, which leaves a hidden slide out: the file is named by its slide.
    const n = legend?.slide?.number ?? png.page;
    const { path, shows } = pictureOf(dir, at, n);
    writeFileSync(path, showing(png.png, shows));
    d.paths.push(path);
    d.lines.push(`${path} · ${legend === undefined ? `slide ${png.page}` : legendLine(legend)}`);
  }
  for (const n of o.notes) {
    const slide = o.legend.find((l) => l.page === n.page)?.slide?.number ?? n.page ?? 0;
    if (n.page !== null && !at.tells(n, at.anchors[slide - 1] ?? "")) continue;
    const line = `- ${n.page === null || n.text.startsWith("slide ") ? "" : `slide ${n.page}: `}${n.kind === "page_count" ? at.counted(n.text) : n.text}${n.turn === "new" ? " (new with this save)" : ""}`;
    if (!d.notes.includes(line)) d.notes.push(line);
  }
  return null;
}

interface Pass {
  /** Each slide not drawn for a reason of its own, with why. */
  readonly failed: string[];
  /** The slides time ran out for, which the look --pages draws. */
  readonly late: number[];
}
/** `before`: the slides not drawn now whose drawing is there from before and shows them as they are. */
type Drew = Pass & { readonly before: readonly Before[] };

/**
 * Slides drawn into `dir` until the call's limit. A drawing of an earlier slide goes first, so none is left where the
 * slide is not drawn; one that shows the slide as it is stays until its new one takes its place.
 */
async function drawPages(
  t: DeckTurn,
  dir: string,
  deck: Slides & { readonly numbers: readonly number[] },
  hidden: ReadonlySet<number>,
  d: Drawn,
  limit: Limit,
): Promise<Drew> {
  clearDrawings(dir, [], deck.anchors);
  const right = deck.numbers.flatMap((n): Before[] => {
    const { path, shows } = pictureOf(dir, deck, n);
    return rightStill(path, shows) ? [{ n, path }] : [];
  });
  const { failed, late } = await drawnInTime(t, dir, deck, hidden, d, limit);
  const before = right.filter(({ n, path }) => !hidden.has(n) && !d.paths.includes(path));
  return { failed, late: late.filter((n) => !before.some((b) => b.n === n)), before };
}

/**
 * drawPages' drawing, a call of RENDER_IMAGES at a time, until the call's limit: a call starts only while more time
 * is left than the last one took, and one the limit cuts is left behind. A call whose conversion passed doc.render's
 * deadline is asked again whole once, unless LibreOffice does not answer, since slide by slide would convert the deck
 * once a slide; one that fails otherwise is drawn again slide by slide, so one slide that cannot be drawn costs only
 * itself. The drawing leaves hidden slides out, so a slide is asked for by its page among the shown ones, and a hidden
 * one is named with the look that draws it.
 */
async function drawnInTime(
  t: DeckTurn,
  dir: string,
  deck: Slides & { readonly numbers: readonly number[] },
  hidden: ReadonlySet<number>,
  d: Drawn,
  limit: Limit,
): Promise<Pass> {
  const { numbers } = deck;
  const failed = numbers
    .filter((n) => hidden.has(n))
    .map((n) => `slide ${n}: hidden in the deck; ao look --pages ${n} draws it`);
  const shown = numbers.filter((n) => !hidden.has(n));
  const page = (n: number): number => n - [...hidden].filter((h) => h < n).length;
  let took = 0;
  const call = async (slides: readonly number[]): Promise<string | null | typeof LATE> => {
    if (limit.left() <= took) return LATE;
    const started = performance.now();
    // A call the limit leaves behind adds nothing to what the answer names.
    const part: Drawn = { paths: [], lines: [], notes: [] };
    const input = { pages: slides.map(page).join(",") };
    const why = await beforeLimit(() => drawCall(t, dir, input, part, { ...deck, limit }), limit);
    took = performance.now() - started;
    if (why === LATE) return LATE;
    d.paths.push(...part.paths);
    d.lines.push(...part.lines);
    d.notes.push(...part.notes.filter((n) => !d.notes.includes(n)));
    return why;
  };
  for (let i = 0; i < shown.length; i += RENDER_IMAGES) {
    const batch = shown.slice(i, i + RENDER_IMAGES);
    doing((s) => `Drawing the slides, ${s} s so far: ${i} of ${shown.length} drawn.`);
    let why = await call(batch);
    if (why === "deadline" && noAnswerIn(limit) === null) why = await call(batch);
    if (why === LATE || why === "deadline") return { failed, late: shown.slice(i) };
    if (why === null) continue;
    for (const [k, n] of batch.entries()) {
      const one = await call([n]);
      if (one === LATE || one === "deadline")
        return { failed, late: [...batch.slice(k), ...shown.slice(i + batch.length)] };
      if (one !== null) failed.push(`slide ${n}: ${one.replaceAll("_", " ")}`);
    }
  }
  return { failed, late: [] };
}

const notDrawn = (failed: readonly string[]): string[] =>
  failed.length === 0 ? [] : ["Not drawn:", ...failed.map((f) => `- ${f}`)];

/** The slides not drawn for time, with the one look that draws them all. */
function undrawnLine(file: string, late: readonly number[], limit: Limit): string[] {
  if (late.length === 0) return [];
  const [slides, look] = [`slides ${late.join(", ")}`, `ao look "${file}" --pages ${spans(late)} draws them`];
  const why = noAnswerIn(limit);
  return why === null
    ? [`Also changed, not drawn in time: ${slides} (${look}).`]
    : [`The file is saved, but what changed on ${slides} could not be drawn: ${why}. ${look} once it does.`];
}

/** The layout notes, or why the drawing that reads them did not run. */
const notesOf = (d: Drawn): string[] =>
  d.paths.length === 0
    ? ["Layout notes: none, since no slide was drawn."]
    : d.notes.length === 0
      ? []
      : ["Layout notes:", ...d.notes];

/** A save's drawings: the lines its receipt ends with, and the files they name. */
export interface SaveDrawings {
  readonly lines: readonly string[];
  readonly drawn: Drawings;
}
/** The words of a save's drawings head that ask for a read, which an MCP answer carrying them leaves out. */
export const READ_ONE = " (read a file to look)";
export const NO_DRAWINGS: SaveDrawings = { lines: [], drawn: { paths: [], read: READ_ONE } };

/**
 * The slides a save changed, by anchor, drawn beside the file until the call's limit, with their notes, less those that
 * stood before the save and the one on an empty lower part the receipt names already (`lower`); with no converter here,
 * the host's words for why.
 */
export async function drawSlides(
  t: DeckTurn,
  file: string,
  slides: ReadonlySet<string>,
  at: {
    readonly env: NodeJS.ProcessEnv;
    readonly limit: Limit;
    readonly lower: ReadonlySet<string>;
  },
): Promise<SaveDrawings> {
  const { env, limit, lower } = at;
  const dir = `${file}.pages`;
  const head = await t.s.read({ slides: "1" }, t.call(), t.render);
  const lines = "outcome" in head || !("projection" in head) ? [] : head.projection.lines;
  const hidden = hiddenSlides(file);
  const numbers = lines.filter((l) => slides.has(l.anchor)).map((l) => l.number);
  if (numbers.length === 0) return NO_DRAWINGS;
  // With no converter, doc.render answers "unreachable", which is not why.
  if (aoHost().converter(env, limit) === null)
    return {
      ...NO_DRAWINGS,
      lines: [`The slides could not be drawn: ${aoHost().noConverter()}.`],
    };
  const d: Drawn = { paths: [], lines: [], notes: [] };
  const bytes = new Uint8Array(readFileSync(file));
  const shows = slidesShow(bytes).map((s) => showsOf(s));
  const tells = (n: LayoutNote, slide: string): boolean => n.turn !== "before" && !lowerOf(n, lower, slide);
  const counted = (text: string): string => text.replace("before this turn", "before this save");
  const deck = { numbers, anchors: lines.map((l) => l.anchor), shows, tells, counted };
  const { failed, late, before } = await drawPages(t, dir, deck, hidden, d, limit);
  d.notes.push(...[...guessedSaid(pathsOf(file), bytes, env, numbers), ...boxedSaid(bytes, env, numbers)].map((l) => `- ${l}`));
  // A slide the limit left undrawn is named, so no look is needed to learn which were left out.
  const more = [...beforeLines("slide", before), ...undrawnLine(file, late, limit)];
  if (d.paths.length + before.length === 0 && late.length === 0)
    return {
      ...NO_DRAWINGS,
      lines: [
        `The slides could not be drawn (${failed[0]?.replace(/^slide \d+: /u, "") ?? "no image"}).`,
        ...more,
      ],
    };
  const shown =
    d.paths.length === 0
      ? []
      : [`The slides this save changed, as a viewer draws them${READ_ONE}:`, ...d.lines];
  return {
    lines: [...shown, ...more, ...notDrawn(failed), ...notesOf(d)],
    drawn: { paths: [...d.paths, ...before.map((b) => b.path)], read: READ_ONE },
  };
}

/**
 * Every slide of the deck drawn until the call's limit, through doc.render, with the layout notes; or by PowerPoint,
 * which draws it whole (look-at.ts), when the look asks for it or no LibreOffice is here.
 */
export async function deckLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit = limitOf(env),
  within?: string,
): Promise<Said> {
  const p = pathsOf(file);
  const every = (stuck?: string): Promise<Said> => {
    const by = drawerOf(p.file, env, limit, within !== undefined, stuck);
    if (existsSync(p.file) && typeof by !== "string" && by.own !== null)
      return deckLookAt(file, out, env, { in: within, again: every }, limit);
    const closed = out === null && !existsSync(p.folder);
    return leavingNoFolder(p, out ?? `${p.file}.pages`, () =>
      everySlide(file, out, env, limit, closed, by),
    );
  };
  return every();
}

/**
 * deckLook's drawing; `closed`: no folder was open, so its last line says a close removes the drawings; `by`: its
 * drawer, LibreOffice, or why there is none.
 */
async function everySlide(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  closed: boolean,
  by: Drawer | string,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  if (typeof by === "string") return { exit: 0, text: `ao look: ${by}` };
  const ports = aoPorts(env, null, limit, undefined, p);
  try {
    const opened = readHost(p);
    const t = openDeckTurn(p, opened ?? newHost(), ports);
    const anchors = await slideAnchors(t);
    const count = anchors.length;
    // The turn writes nothing; closed first, no call waits behind a drawing the limit left behind.
    await t.close();
    const d: Drawn = { paths: [], lines: [], notes: [] };
    const numbers = Array.from({ length: count }, (_, i) => i + 1);
    const dir = out ?? `${p.file}.pages`;
    const hidden = hiddenSlides(p.file);
    // Where no folder was open, the turn's own record holds the deck as it is now, not as it was.
    const host = opened === null ? null : readHost(p);
    const seed = (host === null ? null : new DiskVersionDoor(p, host.file, null).seed()?.bytes) ?? copyBytes(p, env);
    const bytes = new Uint8Array(readFileSync(p.file));
    const emptied = seed === null ? [] : emptiedSlides(seed, bytes);
    const deckNow = deckOf(bytes);
    const crowded = deckNow === null ? [] : crowdedFeet(deckNow);
    // A slide named emptied is not named again for its empty lower part.
    const lower = new Set(emptied.map((e) => anchors[e.index] ?? ""));
    const shows = slidesShow(bytes).map((s) => showsOf(s));
    // A look at the deck as it was given says what it shows; one after a change, only what the change may have made.
    const same = seed === null || Buffer.from(seed).equals(bytes) ? new Set<number>() : slidesAsOpened(seed, bytes);
    const tells = (n: LayoutNote, slide: string): boolean =>
      !same.has(anchors.indexOf(slide)) && !lowerOf(n, lower, slide);
    // This turn only looks: that it left the count as it was says nothing of the turns before.
    const counted = (text: string): string => text.replace(", as before this turn", "");
    const deck = { numbers, anchors, shows, tells, counted };
    const { failed, late, before } = await drawPages(t, dir, deck, hidden, d, limit);
    d.notes.push(...emptied.map((e) => `- ${emptiedNote(e, e.index + 1)}`));
    d.notes.push(...crowded.flatMap((c) => (same.has(c.index) ? [] : [`- ${crowdedNote(c)}`])));
    d.notes.push(...[...guessedSaid(p, bytes, env, numbers), ...boxedSaid(bytes, env, numbers)].map((l) => `- ${l}`));
    d.notes.push(...(await shownWrong(seed, bytes, env, limit)));
    if (d.paths.length + before.length === 0 && late.length === 0) {
      const why = count === 0 ? "the deck could not be read" : (failed[0] ?? "no image");
      return { exit: 2, text: `ao look: no slide of ${p.name} could be drawn: ${why}` };
    }
    const lost = failed.filter((f) => !hidden.has(Number(/^slide (\d+):/u.exec(f)?.[1] ?? 0)));
    return {
      exit: lost.length + late.length === 0 ? 0 : 1,
      text: [
        ...by.said,
        d.paths.length === 0
          ? noneDrawn("slide", p.name, limit)
          : `${d.paths.length} of ${count} slides of ${p.name}, as a viewer draws them:`,
        ...d.lines,
        ...beforeLines("slide", before),
        ...notDrawn(failed),
        ...(late.length === 0 ? [] : [undrawn("slide", late, p.file, limit)]),
        ...notesOf(d),
        ...by.also,
        drawnIn(dir, closed),
      ].join("\n"),
      drawn: { paths: [...d.paths, ...before.map((b) => b.path)], read: "" },
    };
  } finally {
    await ports.close();
  }
}
