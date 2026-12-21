// A save's line for a last page that holds only a few lines, as LibreOffice lays the saved file out: a reader turns a
// page for them. Only a new document is laid out, one whose body held no words when the session laid it out, as ao new
// makes it: a layout costs every save it runs on, and a document that came with words keeps its own ending. Its first
// save, whose base is that empty body, marks it in the state folder for the saves after. One layout a save, and only
// of a body that fits one file (body.md). With no converter, or a layout refused or past the call's limit, nothing is
// said. LibreOffice can break a page a line from where Word does.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { officeConverter, openDrawing } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import type { Limit } from "./limit.ts";
import { bodyLinesIn, bodyLinesOf, folderLines, pageAnchors } from "./page-lines.ts";
import { wordLook } from "@agentic-office/service/print";

/** A last page is short when its lines are at most this share of the page before it's. */
const SHORT = 1 / 4;

/** Whether the folder's file is a new document, marking it so when `base`, the folder before a save, has no words. */
function isNew(p: Paths, base: ReadonlyMap<string, string>): boolean {
  const mark = join(p.state, "new-document");
  if (existsSync(mark)) return true;
  const texts = [...base].flatMap(([path, text]) =>
    path === "body.md" || path.startsWith("body/") ? [text] : [],
  );
  if (bodyLinesIn(texts).some((l) => l.words !== "")) return false;
  writeAtomic(mark, "");
  return true;
}

/** The receipt's line for a save of the file on disk now. `base`: the folder's files before the save, by path. */
export async function shortLastPage(
  p: Paths,
  base: ReadonlyMap<string, string>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<string[]> {
  if (!isNew(p, base) || !existsSync(join(p.folder, "body.md"))) return [];
  const transport = aoHost().converter(env, limit);
  if (transport === null) return [];
  const engine = pdfiumEngine();
  let pages: string[][];
  try {
    const bytes = new Uint8Array(readFileSync(p.file));
    const clean = wordLook(bytes, "clean");
    const drawn = await openDrawing(
      { name: p.name, bytes: typeof clean === "string" ? bytes : clean },
      { converter: officeConverter(transport), engine },
      limit.left(),
    );
    if (!drawn.ok) return [];
    // The lines that repeat on most pages, a header's and a footer's, are not counted.
    pages = bodyLinesOf(
      drawn.value.pages.map((g) => ({ page: g.page, lines: g.lines.map((l) => l.text) })),
    );
    drawn.value.close();
  } catch {
    return [];
  } finally {
    await engine.close();
  }
  const n = pages.length;
  const lines = pages.at(-1)?.length ?? 0;
  if (lines === 0 || lines > (pages.at(-2)?.length ?? 0) * SHORT) return [];
  const at = pageAnchors(pages, folderLines(p.folder)).at(-1) ?? "";
  return [
    `As LibreOffice lays the pages out, page ${n}, the last, holds only ${plural(lines, "line")}${at === "" ? "" : ` (${at})`}, which a reader turns a page for: where the words are yours to shorten, fit ${lines === 1 ? "it" : "them"} on page ${n - 1} by condensing what matters least, or by giving back space the pages need not keep; a person's own account, or wording the document must carry, is not cut for a page: then leave the page, and say so.`,
  ];
}
