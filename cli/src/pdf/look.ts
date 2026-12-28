// ao look on a PDF: each page as the PDF session's own render draws it, PDFium with the form's fields as a viewer
// shows them and each field's box outlined with its anchor of fields.md, so a model sees which box a line fills and
// what it holds; --clean leaves the anchors off, for a page to send as a picture. No LibreOffice: the file is its own
// drawing. --in office has the person's own viewer draw the pages, as they are (drawer.ts).
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join, relative } from "node:path";
import type { PdfRenderInput } from "@agentic-office/contracts";
import { aoHost } from "@agentic-office/host/host";
import type { AoProgram } from "@agentic-office/runtime/ao";
import { drawnBy, NOBODY } from "../drawer.ts";
import { beforeLimit, LATE, limitOf, noneDrawn, spans, undrawn, type Limit } from "../limit.ts";
import { aoPorts, type Ports } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, readHost, type Paths } from "@agentic-office/host/state";
import { drawnIn } from "../look.ts";
import { pagesThere, pagesThereLines, showing, showsOf, type PagesThere } from "../picture-shows.ts";
import type { Said } from "../verbs.ts";
import { longSidePx, pixelsOf, sizesSaid } from "../zoom.ts";
import { openPdfTurn, unreadWhy, type PdfTurn } from "./engine.ts";
import { plainCopy } from "./plain-copy.ts";
import { NO_STAND_INS, standIns, type StandIns } from "./stand-ins.ts";
import { blankInAny } from "./unshown.ts";

const WORDS = 12;
const firstWords = (line: string | null): string => {
  const words = (line ?? "").split(/\s+/u).filter((w) => w !== "");
  return words.length === 0
    ? "(no text)"
    : `${words.slice(0, WORDS).join(" ")}${words.length > WORDS ? " …" : ""}`;
};

/** A page's drawing in `dir`, by the file's count of pages. */
const pagePng = (dir: string, page: number, pageCount: number): string =>
  join(dir, `page-${String(page).padStart(Math.max(2, String(pageCount).length), "0")}.png`);

type Viewer = Extract<AoProgram, { pages: unknown }>;

/** The pages asked drawn into `dir` by the person's own viewer until the call's limit; why, when it drew none. */
async function viewed(
  viewer: Viewer,
  file: string,
  dir: string,
  pageCount: number,
  limit: Limit,
  asked: readonly number[],
  longSide: number,
): Promise<PdfDrawn | string> {
  mkdirSync(dir, { recursive: true });
  const pages = asked.map((page) => ({ page, png: pagePng(dir, page, pageCount) }));
  const drawn = await viewer.pages(file, pages, longSide, limit.left());
  if (typeof drawn === "string") return `${viewer.name}, says ${drawn}`;
  const done = new Set(drawn);
  return {
    paths: pages.filter((g) => done.has(g.page)).map((g) => g.png),
    sizes: null,
    late: asked.filter((n) => !done.has(n)),
    before: { right: [], older: false },
  };
}

/** The pages drawn into `dir` by the turn's render, as `page-NN.png`, four a call until the call's limit. */
interface PdfDrawn {
  readonly paths: string[];
  /** Each drawing's size in pixels; null: it stands in the drawings alone. */
  readonly sizes: { readonly w: number; readonly h: number }[] | null;
  /** The pages asked that time ran out for. */
  readonly late: number[];
  /** Those of them whose drawing is there from before. */
  readonly before: PagesThere;
}

/** How a look draws its pages: how large (zoom.ts), and with no field's box or anchor over them. */
export interface PdfLookView {
  readonly pages: readonly number[] | null;
  readonly zoom: number;
  readonly clean: boolean;
  /** Whether the person's own viewer is asked to draw them (drawer.ts). */
  readonly inOffice: boolean;
}
const ALL: PdfLookView = { pages: null, zoom: 1, clean: false, inOffice: false };

/** The pages asked drawn into `dir` by the turn's render until the call's limit; why, when a call was refused. */
export async function drawPages(
  t: PdfTurn,
  dir: string,
  pageCount: number,
  limit: Limit,
  asked: readonly number[] = Array.from({ length: pageCount }, (_, i) => i + 1),
  { zoom, clean }: Pick<PdfLookView, "zoom" | "clean"> = ALL,
  stand: StandIns = NO_STAND_INS,
): Promise<PdfDrawn | string> {
  mkdirSync(dir, { recursive: true });
  const shows = showsOf(t.door.onDisk().version, [zoom === 1 ? "" : zoom, clean ? "clean" : ""].join(" ").trim());
  const paths: string[] = [];
  const sizes: { w: number; h: number }[] = [];
  const how = { marks: clean ? "none" : "fields" } as const;
  const done = new Set<number>();
  // Fields, and on a file with none the places its pages print for answers, outlined with their anchors.
  let next: PdfRenderInput | null = asked.length === 0 ? null : { pages: spans(asked), ...how };
  while (next !== null && limit.left() > 0) {
    const ask = next;
    const drawnOnce = await beforeLimit(() => t.s.render(ask, t.call(), longSidePx(zoom)), limit);
    if (drawnOnce === LATE) break;
    if ("outcome" in drawnOnce) return drawnOnce.reason.code;
    const again = await beforeLimit(async () => {
      const lacking = await stand.toDrawAgain(drawnOnce.pages.map(({ page }) => page));
      return lacking.length === 0 ? null : t.s.render({ pages: spans(lacking), ...how }, t.call(), longSidePx(zoom));
    }, limit);
    const better = again === LATE || again === null || "outcome" in again ? [] : again.pages;
    const drawn = { ...drawnOnce, pages: drawnOnce.pages.map((page) => better.find((b) => b.page === page.page) ?? page) };
    for (const page of drawn.pages) {
      const path = pagePng(dir, page.page, pageCount);
      writeFileSync(path, showing(page.png, shows));
      paths.push(path);
      sizes.push(page.px);
      done.add(page.page);
    }
    next = drawn.next === null ? null : { ...drawn.next, ...how };
  }
  const undone = asked.filter((n) => n <= pageCount && !done.has(n));
  const before = pagesThere(dir, shows, (n) => undone.includes(n), pageCount);
  return { paths, sizes, late: undone.filter((n) => !before.right.some((b) => b.n === n)), before };
}

/** The pages asked for, as a head line names them: "Page 2", "Pages 1 and 3", "Pages 1, 3 and 4". */
function listed(asked: readonly number[]): string {
  const last = asked.at(-1) ?? 0;
  return asked.length === 1
    ? `Page ${last}`
    : `Pages ${asked.slice(0, -1).join(", ")} and ${last}`;
}

type PagesOut = Awaited<ReturnType<PdfTurn["s"]["read"]>>;

/** A turn on the file and what it reads of its pages. It writes nothing: closed first, no call waits behind a drawing
 *  the limit left behind. */
async function pagesRead(p: Paths, ports: Ports): Promise<{ readonly t: PdfTurn; readonly read: PagesOut }> {
  const t = openPdfTurn(p, readHost(p) ?? newHost(), ports);
  const read = await t.s.read({ part: "pages" }, t.call(), t.render);
  await t.close();
  return { t, read };
}
const isLocked = (read: PagesOut): boolean => "outcome" in read && read.reason.code === "unsupported_in_v1" && read.reason.capability === "encrypted_pdf";

export async function pdfLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  view: PdfLookView = ALL,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  // A file that is not open is drawn by a turn whose state goes when the look ends, unless the drawings go in it.
  const dir = out ?? `${p.file}.pages`;
  const passing = !existsSync(p.folder) && relative(p.folder, dir).startsWith("..");
  const ports = aoPorts(env, null, limit);
  let copy: Paths | null = null;
  try {
    const own = await pagesRead(p, ports);
    copy = isLocked(own.read) ? await plainCopy(p, ports.of("pdf").pdfium) : null;
    const { t, read } = copy === null ? own : await pagesRead(copy, ports);
    if ("outcome" in read)
      return { exit: 2, text: `ao look: ${p.name} cannot be drawn: ${unreadWhy(read.reason)}` };
    const x = read.projection;
    const count = x.facts.pageCount;
    const { pages, zoom, clean } = view;
    // The pages are drawn in the file's order, each once, whatever order they are asked in.
    const inFile = pages?.filter((n) => n <= count).sort((a, b) => a - b);
    const asked = inFile === undefined ? undefined : [...new Set(inFile)];
    const every = asked ?? Array.from({ length: count }, (_, i) => i + 1);
    const theirs = view.inOffice ? (aoHost().program?.(p.file, env) ?? NOBODY) : null;
    const viewer = theirs !== null && typeof theirs !== "string" && "pages" in theirs ? theirs : null;
    const by =
      viewer !== null
        ? [drawnBy(viewer.name)]
        : typeof theirs === "string"
          ? [`${theirs}: ao's own engine, PDFium, drew this.`]
          : [];
    // Read while the pages are drawn, in a worker of its own.
    const blank = blankInAny(copy ?? p, every, ports.of("pdf").pdfjs);
    const stand = standIns((copy ?? p).file, ports.of("pdf").pdfium, env, limit);
    const drawn = await (viewer === null
      ? drawPages(t, dir, count, limit, every, view, stand)
      : viewed(viewer, p.file, dir, count, limit, every, longSidePx(zoom)));
    if (typeof drawn === "string")
      return { exit: 2, text: `ao look: ${p.name} cannot be drawn: ${drawn}` };
    const shown = new Set(asked ?? x.pages.map((pg) => pg.page));
    const lines = x.pages
      .filter((pg) => shown.has(pg.page))
      .map((pg) => `page ${pg.page}: ${firstWords(pg.firstLine)}`);
    const unshown = await blank;
    const outlined = clean
      ? ", with no anchors drawn"
      : viewer !== null || (x.facts.form?.fields ?? 0) === 0
        ? ""
        : ", each form field outlined with its anchor of fields.md (--clean draws none)";
    const sized = zoom === 1 && !clean ? "" : sizesSaid(drawn.sizes ?? drawn.paths.map((png) => pixelsOf(readFileSync(png))));
    const all = `${count} ${count === 1 ? "page" : "pages"} of ${p.name}`;
    const head =
      asked === undefined && drawn.paths.length > 0
        ? `${all}${sized}${outlined}:`
        : asked?.length === 0
          ? `No page drawn of the ${all}:`
          : drawn.paths.length === 0
            ? noneDrawn("page", p.name, limit)
            : `${listed(every)} of the ${all}${sized}${outlined}:`;
    const lacking = (pages ?? []).filter((n) => n > count);
    const none =
      lacking.length === 0
        ? []
        : [`No page ${lacking.join(", ")}: ${p.name} has ${count} ${count === 1 ? "page" : "pages"}.`];
    const late = [
      ...pagesThereLines(drawn.before, dir),
      ...(drawn.late.length === 0 ? [] : [undrawn("page", drawn.late, p.file, limit, view.inOffice)]),
    ];
    const where = drawnIn(dir, passing && out === null);
    return {
      exit: drawn.late.length === 0 ? 0 : 1,
      text: [...by, head, ...drawn.paths, ...lines, ...stand.said(), ...unshown, ...none, ...late, where].join("\n"),
      drawn: { paths: [...drawn.paths, ...drawn.before.right.map((b) => b.path)], read: "" },
    };
  } finally {
    await ports.close();
    if (passing) rmSync(p.folder, { recursive: true, force: true });
    if (copy !== null) rmSync(dirname(copy.file), { recursive: true, force: true });
  }
}
