// ao look on a Word file or a PDF: the pages asked, at the size asked, and a PDF's with no anchors over them where the
// page is to be sent as a picture. A workbook's and a deck's switches are refused, not dropped.
import type { Limit } from "./limit.ts";
import { aoLook, WHOLE } from "./look.ts";
import { pdfLook } from "./pdf/look.ts";
import type { Said } from "./verbs.ts";
import { pagesOf } from "./xlsx/look.ts";
import { ZOOM_TAKES, zoomOf } from "./zoom.ts";

export interface PageLookAsk {
  readonly pages?: string | undefined;
  readonly zoom?: string | undefined;
  readonly clean?: boolean | undefined;
  readonly sheet?: string | undefined;
  readonly range?: string | undefined;
  readonly in?: string | undefined;
}

const said = (text: string): Said => ({ exit: 2, text: `ao look: ${text}` });

export async function pageLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  ask: PageLookAsk,
  limit: Limit,
): Promise<Said> {
  if (ask.sheet !== undefined)
    return said(`--sheet draws one sheet of a workbook, and ${file} is not one`);
  if (ask.range !== undefined)
    return said(
      `--range draws a part of a workbook or a deck, and ${file} is neither: --pages 3 --zoom 2 draws one page larger`,
    );
  const pages = ask.pages === undefined ? null : pagesOf(ask.pages);
  if (ask.pages !== undefined && pages === null)
    return said(`--pages ${ask.pages}: write pages as 3, 3-5 or 1,4`);
  const zoom = zoomOf(ask.zoom);
  if (zoom === null) return said(ZOOM_TAKES);
  const inOffice = ask.in !== undefined;
  // A Word file's pages carry no anchors, so --clean asks for what they are.
  return /\.pdf$/iu.test(file)
    ? pdfLook(file, out, env, { pages, zoom, clean: ask.clean === true, inOffice }, limit)
    : aoLook(file, out, env, { ...WHOLE, pages, zoom, inOffice }, limit);
}
