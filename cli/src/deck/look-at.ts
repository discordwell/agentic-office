// ao look on a deck with --pages, --zoom or --range, as a workbook's look takes them: the slides asked, a hidden one
// too, drawn larger or one region of each, through LibreOffice and PDFium. A region is a box in inches as a piece's
// line writes it. The drawing is of a copy where every slide shows, since a hidden slide is left out of the PDF, so a
// slide's number is its page, and whose footers state their look, as doc.render's (drawnDeck). Each drawing is named
// as its slide's file is (slidePng). PowerPoint, asked by --in office, gets the copy with every slide shown and no footer
// restated.
import { existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { slidePath } from "@agentic-office/service/ao/deck";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import { drawnDeck } from "@agentic-office/service/render";
import { drawerOf, drawnAfterAll } from "../drawer.ts";
import { limitOf, noneDrawn, notDone, undrawn, type Limit } from "../limit.ts";
import { boxedSaid } from "../boxed-letters.ts";
import { guessedSaid } from "../guessed-colours.ts";
import { drawnIn, readThese } from "../look.ts";
import { aoPorts } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, readHost, type Paths } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { pagesOf } from "../xlsx/look.ts";
import { longSidePx, pixelsOf, sizesSaid, ZOOM_TAKES, zoomOf } from "../zoom.ts";
import { beforeLines, rightStill, showing, showsOf, type Before, type Shows } from "../picture-shows.ts";
import { openDeckTurn } from "./engine.ts";
import type { DeckTurn } from "@agentic-office/deck/turn";
import { slidesShow } from "./slide-shows.ts";

interface Picture extends Before {
  readonly shows: Shows;
}

export interface DeckLookAsk {
  readonly pages?: string | undefined;
  readonly zoom?: string | undefined;
  readonly range?: string | undefined;
  /** "office": the person's own program draws it (drawer.ts). */
  readonly in?: string | undefined;
  /** Why that program, asked once, opens nothing now. */
  readonly stuck?: string;
  /** The look again once that is known; without it, this one's. */
  readonly again?: (stuck: string) => Promise<Said>;
}

const said = (text: string): Said => ({ exit: 2, text: `ao look: ${text}` });

/**
 * The deck with every hidden slide shown, so the PDF holds each slide as its page; `restated`: as LibreOffice is given
 * it (drawnDeck).
 */
function allShown(
  bytes: Uint8Array,
  restated: boolean,
): { bytes: Uint8Array; deck: DeckModel } | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return opened.refusal.reason;
  const read = readDeck(opened.doc);
  if (!read.ok) return read.refusal.reason;
  const doc = restated ? drawnDeck(opened.doc, read.model) : opened.doc;
  const edits = read.model.slides.flatMap((s) => {
    const xml = s.hidden ? partXml(doc, s.part) : undefined;
    if (xml === undefined || !xml.ok) return [];
    return [
      {
        part: s.part,
        text: xml.xml.text.replace(/(<(?:\w+:)?sld\b[^>]*?)\s+show="(?:0|false)"/u, "$1"),
      },
    ];
  });
  if (edits.length === 0 && doc === opened.doc) return { bytes, deck: read.model };
  const r = replaceParts(doc, edits);
  return r.ok ? { bytes: savePackage(r.doc), deck: read.model } : r.refusal.reason;
}

/**
 * A slide's drawing as every look and save names it: as its file, `slides/03-7zszt9.md` as `03-7zszt9.png`, so that they
 * lie in the deck's order. `of`: how many slides the deck has.
 */
export const slidePng = (slide: { readonly number: number; readonly anchor: string }, of: number, region = false): string =>
  slidePath(slide, of).replace(/^slides\/(.*)\.md$/u, `$1${region ? "-region" : ""}.png`);

const DRAWING = /^(?:\d+-)?([0-9a-z]{6})(-region)?\.png$/u;

/**
 * Before a call draws: takes away the drawings of the slides it draws, `drawn`, and of slides the deck no longer holds, and
 * gives each other its slide's number as it is now. `deck`: the anchors of its slides, in order. A call replaces only what
 * it draws, so a look keeps a save's drawings of other slides and a save's second pass its first's.
 */
export function clearDrawings(
  dir: string,
  drawn: readonly string[],
  deck: readonly string[],
): void {
  if (!existsSync(dir)) return;
  for (const f of readdirSync(dir)) {
    const [, anchor, region] = DRAWING.exec(f) ?? [];
    if (anchor === undefined) continue;
    const at = drawn.includes(anchor) ? -1 : deck.indexOf(anchor);
    const now = slidePng({ number: at + 1, anchor }, deck.length, region !== undefined);
    if (at < 0 || (now !== f && existsSync(join(dir, now)))) rmSync(join(dir, f), { force: true });
    else if (now !== f) renameSync(join(dir, f), join(dir, now));
  }
}

/** The deck's slides by anchor, in order, as the session names them: the folder's files and the drawings use them. */
export async function slideAnchors(t: DeckTurn): Promise<string[]> {
  const head = await t.s.read({ slides: "1" }, t.call(), t.render);
  return "outcome" in head || !("projection" in head)
    ? []
    : head.projection.lines.map((l) => l.anchor);
}

/**
 * A look's work on the deck; on a file with no folder, the state its turns lay down is removed after it, unless the
 * drawings (`dir`) go in it, so a look after ao close leaves no folder beside the file but the drawings', as a PDF's.
 */
export async function leavingNoFolder<T>(
  p: Paths,
  dir: string | null,
  work: () => Promise<T>,
): Promise<T> {
  const outside = dir === null || relative(p.folder, dir).startsWith("..");
  const closed = !existsSync(p.folder) && outside;
  try {
    return await work();
  } finally {
    if (closed) rmSync(p.folder, { recursive: true, force: true });
  }
}

/** slideAnchors in a turn of its own, which writes nothing. */
async function anchorsNow(file: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<string[]> {
  const p = pathsOf(file);
  const ports = aoPorts(env, null, limit);
  try {
    const t = openDeckTurn(p, readHost(p) ?? newHost(), ports);
    const anchors = await slideAnchors(t);
    await t.close();
    return anchors;
  } finally {
    await ports.close();
  }
}

/** The numbers of the slides the file on disk hides. */
export function hiddenSlides(file: string): Set<number> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  return new Set(
    read?.ok === true ? read.model.slides.flatMap((s, i) => (s.hidden ? [i + 1] : [])) : [],
  );
}

/** `x 1.00 y 5.00 w 4.00 h 2.00` as a region in points; null when it is not one. */
function regionOf(text: string): { x: number; y: number; w: number; h: number } | null {
  const m = /^\s*x (\d+(?:\.\d+)?) y (\d+(?:\.\d+)?) w (\d+(?:\.\d+)?) h (\d+(?:\.\d+)?)\s*$/u.exec(
    text,
  );
  if (m === null) return null;
  const [x, y, w, h] = [m[1], m[2], m[3], m[4]].map((v) => Number(v) * 72);
  return x === undefined ||
    y === undefined ||
    w === undefined ||
    h === undefined ||
    w <= 0 ||
    h <= 0
    ? null
    : { x, y, w, h };
}

export async function deckLookAt(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  ask: DeckLookAsk,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  const by = drawerOf(p.file, env, limit, ask.in !== undefined, ask.stuck);
  if (typeof by === "string") return { exit: 0, text: `ao look: ${by}` };
  const bytes = new Uint8Array(readFileSync(p.file));
  const shown = allShown(bytes, by.own === null);
  if (typeof shown === "string") return said(`${p.name} cannot be opened: ${shown}`);
  const count = shown.deck.slides.length;
  const pages = pagesOf(ask.pages ?? `1-${count}`)?.filter((n) => n <= count);
  if (pages === undefined || pages.length === 0)
    return said(
      `--pages ${ask.pages ?? ""}: write slides as 3, 3-5 or 1,4, of the deck's ${count}`,
    );
  const zoom = zoomOf(ask.zoom);
  if (zoom === null) return said(ZOOM_TAKES);
  const region = ask.range === undefined ? null : regionOf(ask.range);
  if (ask.range !== undefined && region === null)
    return said(
      `--range ${ask.range} is no region: write it in inches as a piece's box, x 1.00 y 5.00 w 4.00 h 2.00`,
    );
  const dir = out ?? `${p.file}.pages`;
  const closed = out === null && !existsSync(p.folder);
  const how = [by.own ?? "", zoom === 1 ? "" : zoom, ask.range?.trim() ?? ""].join(" ").trim();
  const shows = slidesShow(bytes).map((s) => showsOf(s, how));
  /** Each slide asked for, with where its drawing goes and what it shows. */
  const pictures = async (): Promise<Picture[]> => {
    const anchors = await leavingNoFolder(p, dir, () => anchorsNow(p.file, env, limit));
    clearDrawings(dir, [], anchors);
    return pages.map((n) => ({
      n,
      path: join(dir, slidePng({ number: n, anchor: anchors[n - 1] ?? "slide" }, count, region !== null)),
      shows: shows[n - 1] ?? showsOf("", how),
    }));
  };
  const { cx, cy } = shown.deck.size;
  const perInch = longSidePx(zoom) / (Math.max(cx, cy) / 914_400);
  const pdf = await by.converter.convert(
    { name: p.name, bytes: shown.bytes },
    "pdf",
    limit.left(),
  );
  if (!pdf.ok && by.own !== null && drawnAfterAll(pdf.refusal.code, env, limit)) {
    const stuck = pdf.refusal.detail;
    return ask.again?.(stuck) ?? deckLookAt(file, out, env, { ...ask, stuck }, limit);
  }
  if (!pdf.ok && by.own !== null)
    return {
      exit: pdf.refusal.code === "deadline" ? 1 : 2,
      text: `ao look: ${p.name} was not drawn: ${pdf.refusal.detail}`,
    };
  if (!pdf.ok && pdf.refusal.code === "deadline") {
    const before = (await pictures()).filter((g) => rightStill(g.path, g.shows));
    const left = pages.filter((n) => !before.some((g) => g.n === n));
    return {
      exit: left.length === 0 ? 0 : 1,
      text: [
        `ao look: ${p.name} was not drawn: ${notDone(limit, "convert it")}.`,
        ...beforeLines("slide", before),
        ...(left.length === 0 ? [] : [undrawn("slide", left, p.file, limit, ask.in !== undefined)]),
      ].join("\n"),
      drawn: { paths: before.map((b) => b.path), read: "" },
    };
  }
  if (!pdf.ok) return said(`${p.name} did not convert: ${pdf.refusal.detail}`);
  const engine = pdfiumEngine();
  try {
    const doc = await engine.open(pdf.pdf, Math.max(1, limit.left()));
    if ("refused" in doc && doc.refused === "deadline")
      return { exit: 1, text: `ao look: ${p.name} was not drawn within ao's ${limit.seconds} s.` };
    if ("refused" in doc) return said(`the drawing did not open: ${doc.refused}`);
    const asked = await pictures();
    // One of an earlier slide goes before any is drawn, so none is left where the slide is not drawn.
    const right = asked.filter((g) => rightStill(g.path, g.shows));
    mkdirSync(dir, { recursive: true });
    const paths: string[] = [];
    const sizes: ReturnType<typeof pixelsOf>[] = [];
    const lines: string[] = [];
    const late: Picture[] = [];
    for (const g of asked) {
      const { n, path } = g;
      if (limit.left() === 0) {
        late.push(g);
        continue;
      }
      const clip =
        region === null
          ? null
          : { x0: region.x, top: region.y, x1: region.x + region.w, bottom: region.y + region.h };
      const longIn =
        region === null ? Math.max(cx, cy) / 914_400 : Math.max(region.w, region.h) / 72;
      const png = await doc.render(n - 1, {
        longSidePx: Math.round(longIn * perInch),
        clip,
        withForms: false,
      });
      writeFileSync(path, showing(png, g.shows));
      paths.push(path);
      sizes.push(pixelsOf(png));
      lines.push(
        `slide ${n}${shown.deck.slides[n - 1]?.hidden === true ? " (hidden in the deck)" : ""}: ${path}`,
      );
    }
    doc.close();
    const what = region === null ? "" : `, the region ${ask.range?.trim() ?? ""} in inches`;
    const read = readThese(paths);
    const before = late.filter((g) => right.includes(g));
    const left = late.filter((g) => !right.includes(g)).map((g) => g.n);
    const now = [
      `${paths.length} of ${count} slides of ${p.name}${what}${sizesSaid(sizes)}, ${Math.round(perInch)} px an inch:`,
      read,
      ...lines,
    ];
    return {
      exit: left.length === 0 ? 0 : 1,
      text: [
        ...by.said,
        ...(paths.length === 0 ? [noneDrawn("slide", p.name, limit)] : now),
        ...(by.own === null ? [...guessedSaid(p, shown.bytes, env, pages), ...boxedSaid(shown.bytes, env, pages)] : []),
        ...beforeLines("slide", before),
        ...(left.length === 0 ? [] : [undrawn("slide", left, p.file, limit, ask.in !== undefined)]),
        ...by.also,
        drawnIn(dir, closed),
      ].join("\n"),
      drawn: { paths: [...paths, ...before.map((g) => g.path)], read: `${read}\n` },
    };
  } finally {
    await engine.close();
  }
}
