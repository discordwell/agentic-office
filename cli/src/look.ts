// ao look: the file's pages as PNG files, when LibreOffice is on the machine, or a person's own program draws them
// (drawer.ts), which gets the file as it is and whose pages are said as facts alone. The file goes through the product's one
// conversion client to a PDF, over a transport that runs soffice here with a private profile that runs no macro and
// loads no linked picture, and PDFium draws each page in its worker. A PDF needs no conversion, so it is drawn with
// no soffice. A Word file is drawn as it reads with its pending changes accepted (the clean look, word-look.ts): its
// markup would run old and new words together in a page's first words, and move the breaks. A workbook is drawn with
// the values it stores, where LibreOffice would work out its arrays anew or show #NAME? (sheet-look.ts).
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { OfficeConverter, PageImage, RenderRefusal } from "@agentic-office/contracts/render";
import { z } from "zod";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { holdsRevisions, reviewCount } from "@agentic-office/service/ao";
import {
  officeConverter,
  renderPages,
  type ConvertTransport,
  type DrawAsk,
} from "@agentic-office/service/render";
import { emptyCharts } from "@agentic-office/service/ao/found";
import { drawerOf, drawnAfterAll, type Drawer } from "./drawer.ts";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { COPY_NAME } from "@agentic-office/host/programs";
import { pathsOf, readHost, readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { bodyLinesOf, folderLines, pageAnchors } from "./page-lines.ts";
import { laidIn, pagesRead } from "./laid-pages.ts";
import { readAgain } from "./layout.ts";
import { facesSaid, wordLooked } from "./look-word.ts";
import { boxedSaid } from "./boxed-letters.ts";
import { guessedSaid } from "./guessed-colours.ts";
import type { Said } from "./verbs.ts";
import { LATE, limitOf, noneDrawn, notDone, spans, undrawn, type Limit } from "./limit.ts";
import { ownDrew } from "./page-drawer.ts";
import { marksSaid } from "./page-marks.ts";
import { pagesLooked } from "./page-news.ts";
import { pagesThere, pagesThereLines, showing, showsOf } from "./picture-shows.ts";
import { longSidePx, sizesSaid } from "./zoom.ts";
import { sheetLook, wordLook } from "@agentic-office/service/print";

/**
 * The pending changes a drawing with them accepted leaves out, which a reader of the file in Word still sees marked,
 * each author's count, the most first; none where the file holds none.
 */
function pendingLeftOut(bytes: Uint8Array): string[] {
  const c = reviewCount(bytes);
  const total = c === null ? 0 : [...c.authors.values()].reduce((a, b) => a + b, 0);
  if (c === null || total === 0) return [];
  const by = [...c.authors]
    .sort((a, b) => b[1] - a[1])
    .map(([who, n]) => `${n} by ${who === "" ? "no name" : who}`);
  return [
    `Not drawn: the file's ${total === 1 ? "pending change" : `${total} pending changes`}, which a reader of it in Word still sees marked (${by.join(", ")}).`,
  ];
}

// The package's `./look` entry names the soffice ao finds, for a host that runs its own conversions.
export { sofficeOf } from "@agentic-office/host/soffice";

/** A PDF is its own conversion. */
const AS_IS: ConvertTransport = {
  send(request) {
    const field = request.form[0];
    return Promise.resolve(
      field === undefined || !("file" in field)
        ? { status: 400, contentType: null, bytes: new Uint8Array(0) }
        : { status: 200, contentType: "application/pdf", bytes: field.file.bytes },
    );
  },
};

/** A page's first words, from its text lines, so a reader knows which picture to open. */
const WORDS = 12;
const firstWords = (lines: readonly string[]): string => {
  const words = lines
    .join(" ")
    .split(/\s+/u)
    .filter((w) => w !== "");
  return words.length === 0
    ? "(no text)"
    : `${words.slice(0, WORDS).join(" ")}${words.length > WORDS ? " …" : ""}`;
};

const PagesSchema = z.strictObject({ version: z.string(), pages: z.number().int().min(0) });

type Draw = (
  bytes: Uint8Array,
  pages: readonly number[] | null,
  lined?: DrawAsk["lined"],
) => ReturnType<typeof renderPages>;

type Seed = ReturnType<DiskVersionDoor["seed"]>;

/** The file as the session first laid it out; null when no session has or the version is no longer kept. */
export function seedOf(p: Paths): Seed {
  const host = readHost(p);
  return host === null ? null : new DiskVersionDoor(p, host.file, null).seed();
}

/**
 * The page count of the file as the session first laid it out, when a save has changed it since; counted once and
 * kept in the state folder. LATE when its drawing did not finish within the call's limit.
 */
async function pagesBefore(p: Paths, seed: Seed, draw: Draw): Promise<number | null | typeof LATE> {
  if (seed === null || Buffer.from(seed.bytes).equals(readFileSync(p.file))) return null;
  const kept = join(p.state, "pages-before.json");
  const known = readJson(kept, PagesSchema);
  if (known?.version === seed.version) return known.pages;
  const drawn = await draw(seed.bytes, []);
  if (!drawn.ok) return drawn.refusal.code === "deadline" ? LATE : null;
  writeJson(kept, { version: seed.version, pages: drawn.value.pageCount });
  return drawn.value.pageCount;
}

/**
 * The last line of every format's look: the drawings' folder, so a run cut to its tail still names it, and on a file
 * with no folder open, that a close removes it.
 */
export const drawnIn = (dir: string, closed = false): string =>
  `The drawings are in ${dir}/${closed ? `, which ao close removes` : ""}.`;

/** One line of paths, so a client whose file tool reads one image a call reads them all in one turn. */
export const readThese = (paths: readonly string[]): string =>
  `Read these to see them: ${paths.join(" ")}`;

/** What ao look draws of the file: all of it as it prints, unless a workbook's look asks for less or larger. */
export interface LookView {
  /** The bytes drawn in place of the file's: a workbook copy that prints one sheet or range, or no hidden sheet. */
  readonly bytes: Uint8Array | null;
  readonly pages: readonly number[] | null;
  /** Each image's size, as a multiple of the usual (zoom.ts). */
  readonly zoom: number;
  /** Said after the file's name: " (sheet "Items" alone)". */
  readonly of: string;
  /** Lines said after the pages. */
  readonly after: readonly string[];
  /** Whether the person's own program is asked to draw it (drawer.ts). */
  readonly inOffice: boolean;
  /** Why that program, asked once, opens nothing now. */
  readonly stuck?: string;
  /** The look again once that is known; without it, this view's. */
  readonly again?: (stuck: string) => Promise<Said>;
}
export const WHOLE: LookView = {
  bytes: null,
  pages: null,
  zoom: 1,
  of: "",
  after: [],
  inOffice: false,
};

const beforeText = (before: number | null | typeof LATE, limit: Limit): string =>
  before === null
    ? ""
    : before === LATE
      ? ` (its count before this session's first save was not drawn within ao's ${limit.seconds} s)`
      : ` (${before} before this session's first save)`;

/** The same bytes converted once, however many readers ask for them. */
function convertedOnce(converter: OfficeConverter): OfficeConverter {
  const made = new WeakMap<Uint8Array, ReturnType<OfficeConverter["convert"]>>();
  return {
    convert: (input, target, ms) => {
      const had = made.get(input.bytes) ?? converter.convert(input, target, ms);
      made.set(input.bytes, had);
      return had;
    },
  };
}

/** The pages that print the name of the copy a person's own program drew, where they print the file's name. */
function copyNamed(pages: readonly PageImage[]): string[] {
  const at = pages.flatMap((g) => {
    const name = COPY_NAME.exec(g.lines.join("\n"))?.[0];
    return name === undefined ? [] : [{ page: g.page, name }];
  });
  return at[0] === undefined
    ? []
    : [
        `${at[0].name} on page ${spans(at.map((g) => g.page))} is the name of the copy that was drawn: the file prints its own name there.`,
      ];
}

/** Why the file was not drawn, and where a program did not open it, what may name the cause. */
const refusedSaid = ({ code, detail }: RenderRefusal, file: string): string =>
  code === "load_failed" && !/\.pdf$/iu.test(file) ? `${detail.replace(/\.$/u, "")}. ao check "${file}" names what it knows to keep it from opening.` : detail;

/**
 * The file's pages drawn until the call's limit: the conversion has what is left of it, and a page is drawn only
 * while time is left. The pages asked and not drawn are named with the look that draws them.
 */
export async function aoLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  view: LookView = WHOLE,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  const closed = out === null && !existsSync(p.folder);
  const pdf = /\.pdf$/iu.test(p.name);
  const sheets = /\.xls[xm]$/iu.test(p.name);
  const by: Drawer | string = pdf
    ? { converter: officeConverter(AS_IS), own: null, said: [], also: [] }
    : drawerOf(p.file, env, limit, view.inOffice, view.stuck);
  if (typeof by === "string") return { exit: 0, text: `ao look: ${by}` };
  const { own } = by;
  const converter = convertedOnce(by.converter);
  const engine = pdfiumEngine();
  const drawable = (bytes: Uint8Array): Uint8Array => {
    if (pdf || own !== null) return bytes;
    if (sheets) return sheetLook(bytes);
    const clean = wordLook(bytes, "clean");
    return typeof clean === "string" ? bytes : clean;
  };
  const draw: Draw = (bytes, pages, lined) =>
    renderPages(
      { name: p.name, bytes },
      {
        pages,
        longSidePx: longSidePx(view.zoom),
        goOn: () => limit.left() > 0,
        ...(lined === undefined ? {} : { lined }),
      },
      { converter, engine },
      limit.left(),
    );
  try {
    const bytes = view.bytes ?? new Uint8Array(readFileSync(p.file));
    const dir = out ?? `${p.file}.pages`;
    const shows = showsOf(bytes, [own ?? "", view.zoom === 1 ? "" : view.zoom].join(" ").trim());
    const docx = /\.docx$/iu.test(p.name);
    // Only LibreOffice's pages are compared with its last ones and get the notes that name a move.
    const word = docx && own === null;
    const shown = drawable(bytes);
    const reading = word ? pagesRead({ name: p.name, bytes: shown }, converter, limit.left()) : null;
    const drawn = await draw(shown, view.pages, reading?.then((r) => (typeof r === "string" ? null : r.pages)));
    if (!drawn.ok && own !== null && drawnAfterAll(drawn.refusal.code, env, limit)) {
      const stuck = drawn.refusal.detail;
      return await (view.again?.(stuck) ?? aoLook(file, out, env, { ...view, stuck }, limit));
    }
    if (!drawn.ok && own !== null)
      return {
        exit: drawn.refusal.code === "deadline" ? 1 : 2,
        text: `ao look: ${p.name} was not drawn: ${refusedSaid(drawn.refusal, p.file)}`,
      };
    if (!drawn.ok && drawn.refusal.code === "deadline") {
      const there = pagesThere(dir, shows, (n) => view.pages?.includes(n) ?? true);
      return {
        exit: 1,
        text: [
          `ao look: ${p.name} was not drawn: ${notDone(limit, "convert it")}.`,
          ...pagesThereLines(there, dir),
        ].join("\n"),
        drawn: { paths: there.right.map((b) => b.path), read: "" },
      };
    }
    if (!drawn.ok)
      return { exit: 2, text: `ao look: ${drawn.refusal.code}: ${refusedSaid(drawn.refusal, p.file)}` };
    if (own !== null) ownDrew(p, env);
    const { pageCount } = drawn.value;
    mkdirSync(dir, { recursive: true });
    const width = String(pageCount).length;
    const paths = drawn.value.pages.map((page) => {
      const path = join(dir, `page-${String(page.page).padStart(Math.max(2, width), "0")}.png`);
      writeFileSync(path, showing(page.png, shows));
      return path;
    });
    const done = new Set(drawn.value.pages.map((g) => g.page));
    const asked = view.pages ?? Array.from({ length: pageCount }, (_, i) => i + 1);
    const undone = asked.filter((n) => n <= pageCount && !done.has(n));
    const there = pagesThere(dir, shows, (n) => undone.includes(n), pageCount);
    const late = undone.filter((n) => !there.right.some((b) => b.n === n));
    const seed = seedOf(p);
    const before =
      view.bytes === null && own === null
        ? await pagesBefore(p, seed, (was, pages) => draw(drawable(was), pages))
        : null;
    const counted = pageCount === 1 ? "1 page" : `${pageCount} pages`;
    const as =
      !pdf && own === null && holdsRevisions(bytes)
        ? ", as it reads with its tracked changes accepted"
        : "";
    const sized =
      view.zoom === 1 ? "" : sizesSaid(drawn.value.pages.map((g) => ({ w: g.width, h: g.height })));
    const count = `${counted} of ${p.name}${view.of}${as}${beforeText(before, limit)}${sized}:`;
    const marked = as === "" ? [] : pendingLeftOut(bytes);
    const read = reading === null ? null : await reading;
    const all = read === null || typeof read === "string" ? drawn.value.pages : read.pages;
    const whole = view.pages === null && undone.length === 0;
    const looked = word
      ? await wordLooked(p, all, { bytes, first: seed?.bytes ?? null, whole }, env, limit)
      : null;
    const shifted =
      word && view.bytes === null && read !== null && typeof read !== "string"
        ? await pagesLooked(p, laidIn(read), env)
        : [];
    const faces =
      read === null || typeof read === "string" ? [] : facesSaid(p, read.off, env);
    const body = docx ? bodyLinesOf(drawn.value.pages) : drawn.value.pages.map((g) => g.lines);
    const anchors = docx && looked === null ? pageAnchors(body, folderLines(p.folder)) : [];
    const pages = drawn.value.pages.map((page, i) => {
      const facts = looked?.pages.get(page.page);
      const at = facts?.anchors ?? anchors[i] ?? "";
      const since = facts?.changed === true ? " · changed since the last look" : "";
      return `page ${page.page}${at === "" ? "" : ` · ${at}`}${since}${facts?.unshown ?? ""}: ${firstWords(facts?.body ?? body[i] ?? page.lines)}`;
    });
    const these = paths.length === 0 ? noneDrawn("page", p.name, limit) : readThese(paths);
    const sheet = sheets ? ", or one sheet with --sheet" : "";
    const some =
      drawn.value.pages.length < pageCount && undone.length === 0
        ? [
            `${drawn.value.pages.length} of the ${pageCount} pages drawn: ask for others with --pages${sheet}.`,
          ]
        : [];
    const cut = [
      ...pagesThereLines(there, dir),
      ...(late.length === 0 ? [] : [undrawn("page", late, p.file, limit, view.inOffice)]),
    ];
    // The count again at the end, so a run cut to its tail keeps it.
    const again = `${counted} in all${beforeText(before, limit)}.`;
    const lines = [
      ...by.said,
      count,
      ...marked,
      ...faces,
      ...(pdf || own !== null ? [] : [...guessedSaid(p, bytes, env), ...boxedSaid(bytes, env, drawn.value.pages)]),
      these,
      ...pages,
      ...(looked?.notes ?? []),
      ...(sheets ? emptyCharts(bytes) : []),
      ...some,
      ...cut,
      ...view.after,
      ...copyNamed(drawn.value.pages),
      ...by.also,
      ...(shifted.length === 0 ? [] : [...marksSaid(p), ...readAgain(shifted)]),
      again,
    ];
    return {
      exit: late.length === 0 ? 0 : 1,
      text: [...lines, drawnIn(dir, closed)].join("\n"),
      drawn: { paths: [...paths, ...there.right.map((b) => b.path)], read: `${these}\n` },
    };
  } finally {
    await engine.close();
  }
}
