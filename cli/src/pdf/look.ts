// ao look on a PDF: each page as the PDF session's own render draws it, PDFium with the form's fields as a viewer
// shows them and each field's box outlined with its anchor of fields.md, so a model sees which box a line fills and
// what it holds; --clean leaves the anchors off, for a page to send as a picture. No LibreOffice: the file is its own
// drawing.
import { existsSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import type { PdfRenderInput } from "@agentic-office/contracts";
import { beforeLimit, LATE, limitOf, spans, undrawn, type Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { drawnIn } from "../look.ts";
import type { Said } from "../verbs.ts";
import { longSidePx, sizesSaid } from "../zoom.ts";
import { openPdfTurn, unreadWhy, type PdfTurn } from "./engine.ts";

const WORDS = 12;
const firstWords = (line: string | null): string => {
  const words = (line ?? "").split(/\s+/u).filter((w) => w !== "");
  return words.length === 0
    ? "(no text)"
    : `${words.slice(0, WORDS).join(" ")}${words.length > WORDS ? " …" : ""}`;
};

/** The pages drawn into `dir` by the turn's render, as `page-NN.png`, four a call until the call's limit. */
interface PdfDrawn {
  readonly paths: string[];
  /** Each drawing's size in pixels. */
  readonly sizes: { readonly w: number; readonly h: number }[];
  /** The pages asked that time ran out for. */
  readonly late: number[];
}

/** How a look draws its pages: how large (zoom.ts), and with no field's box or anchor over them. */
export interface PdfLookView {
  readonly pages: readonly number[] | null;
  readonly zoom: number;
  readonly clean: boolean;
}
const ALL: PdfLookView = { pages: null, zoom: 1, clean: false };

/** The pages asked drawn into `dir` by the turn's render until the call's limit; why, when a call was refused. */
export async function drawPages(
  t: PdfTurn,
  dir: string,
  pageCount: number,
  limit: Limit,
  asked: readonly number[] = Array.from({ length: pageCount }, (_, i) => i + 1),
  { zoom, clean }: Pick<PdfLookView, "zoom" | "clean"> = ALL,
): Promise<PdfDrawn | string> {
  mkdirSync(dir, { recursive: true });
  const width = Math.max(2, String(pageCount).length);
  const paths: string[] = [];
  const sizes: PdfDrawn["sizes"] = [];
  const how = { marks: clean ? "none" : "fields" } as const;
  const done = new Set<number>();
  // Fields, and on a file with none the places its pages print for answers, outlined with their anchors.
  let next: PdfRenderInput | null = asked.length === 0 ? null : { pages: spans(asked), ...how };
  while (next !== null && limit.left() > 0) {
    const ask = next;
    const drawn = await beforeLimit(() => t.s.render(ask, t.call(), longSidePx(zoom)), limit);
    if (drawn === LATE) break;
    if ("outcome" in drawn) return drawn.reason.code;
    for (const page of drawn.pages) {
      const path = join(dir, `page-${String(page.page).padStart(width, "0")}.png`);
      writeFileSync(path, page.png);
      paths.push(path);
      sizes.push(page.px);
      done.add(page.page);
    }
    next = drawn.next === null ? null : { ...drawn.next, ...how };
  }
  return { paths, sizes, late: asked.filter((n) => n <= pageCount && !done.has(n)) };
}

/** The pages asked for, as a head line names them: "Page 2", "Pages 1 and 3", "Pages 1, 3 and 4". */
function listed(asked: readonly number[]): string {
  const last = asked.at(-1) ?? 0;
  return asked.length === 1
    ? `Page ${last}`
    : `Pages ${asked.slice(0, -1).join(", ")} and ${last}`;
}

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
  try {
    const t = openPdfTurn(p, readHost(p) ?? newHost(), ports);
    const read = await t.s.read({ part: "pages" }, t.call(), t.render);
    // The turn writes nothing; closed first, no call waits behind a drawing the limit left behind.
    await t.close();
    if ("outcome" in read)
      return { exit: 2, text: `ao look: ${p.name} cannot be drawn: ${unreadWhy(read.reason)}` };
    const x = read.projection;
    const count = x.facts.pageCount;
    const { pages, zoom, clean } = view;
    // The pages are drawn in the file's order, each once, whatever order they are asked in.
    const inFile = pages?.filter((n) => n <= count).sort((a, b) => a - b);
    const asked = inFile === undefined ? undefined : [...new Set(inFile)];
    const drawn = await drawPages(t, dir, count, limit, asked, view);
    if (typeof drawn === "string")
      return { exit: 2, text: `ao look: ${p.name} cannot be drawn: ${drawn}` };
    const shown = new Set(asked ?? x.pages.map((pg) => pg.page));
    const lines = x.pages
      .filter((pg) => shown.has(pg.page))
      .map((pg) => `page ${pg.page}: ${firstWords(pg.firstLine)}`);
    const outlined = clean
      ? ", with no anchors drawn"
      : (x.facts.form?.fields ?? 0) === 0
        ? ""
        : ", each form field outlined with its anchor of fields.md (--clean draws none)";
    const sized = zoom === 1 && !clean ? "" : sizesSaid(drawn.sizes);
    const all = `${count} ${count === 1 ? "page" : "pages"} of ${p.name}`;
    const head =
      asked === undefined
        ? `${all}${sized}${outlined}:`
        : asked.length === 0
          ? `No page drawn of the ${all}:`
          : `${listed(asked)} of the ${all}${sized}${outlined}:`;
    const lacking = (pages ?? []).filter((n) => n > count);
    const none =
      lacking.length === 0
        ? []
        : [`No page ${lacking.join(", ")}: ${p.name} has ${count} ${count === 1 ? "page" : "pages"}.`];
    const late = drawn.late.length === 0 ? [] : [undrawn("page", drawn.late, p.file)];
    const where = drawnIn(dir, passing && out === null);
    return {
      exit: drawn.late.length === 0 ? 0 : 1,
      text: [head, ...drawn.paths, ...lines, ...none, ...late, where].join("\n"),
      drawn: { paths: drawn.paths, read: "" },
    };
  } finally {
    await ports.close();
    if (passing) rmSync(p.folder, { recursive: true, force: true });
  }
}
