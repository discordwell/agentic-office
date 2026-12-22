// A Word file's pages as ao look's converter lays them out, read as text: the file as it reads with its pending
// changes accepted (the clean look, word-look.ts).
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { wordLook } from "@agentic-office/service/print";
import { officeConverter, openDrawing } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import type { Limit } from "./limit.ts";
import type { PageText } from "./page-lines.ts";

/** Each page's lines, their feet and tops; null with no converter, or a layout refused or past the call's limit. */
export async function laidPages(
  name: string,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<PageText[] | null> {
  const transport = aoHost().converter(env, limit);
  if (transport === null) return null;
  const engine = pdfiumEngine();
  try {
    const clean = wordLook(bytes, "clean");
    const drawn = await openDrawing(
      { name, bytes: typeof clean === "string" ? bytes : clean },
      { converter: officeConverter(transport), engine },
      limit.left(),
    );
    if (!drawn.ok) return null;
    const pages = drawn.value.pages.map((g) => ({
      page: g.page,
      lines: g.lines.map((l) => l.text),
      feet: g.lines.map((l) => l.rect.bottom / g.h),
      tops: g.lines.map((l) => l.rect.top / g.h),
    }));
    drawn.value.close();
    return pages;
  } catch {
    return null;
  } finally {
    await engine.close();
  }
}
