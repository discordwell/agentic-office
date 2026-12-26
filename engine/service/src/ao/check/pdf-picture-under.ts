// Black boxes drawn over a picture, as over a page that was scanned, that still holds what stands under them. A work that
// takes the words out from under a file's boxes takes the letters its pages type; a picture keeps its own, and whoever
// takes it out of the file sees them. Said where the work took words out from under boxes, of each page of the file, and
// of a box that is new on a scanned page.
import type { PageModel } from "../../core/pdf/read/index.ts";
import type { Lost } from "./pdf-taken-along.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { listed, type Finding } from "./things.ts";

type Area = PageModel["darkBoxes"][number]["rect"];
/** How far, in points, a box may stand from where it stood and be the same one. */
const SAME = 2;
/** The least a box that covers words is high and wide, in points: a smaller one is a mark. */
const LEAST = 6;
const isSame = (a: Area, b: Area): boolean => [a.x0 - b.x0, a.x1 - b.x1, a.top - b.top, a.bottom - b.bottom].every((d) => Math.abs(d) <= SAME);
const isScanned = (p: PageModel): boolean => p.text === "scanned" || p.text === "ocr_layer" || p.text === "mixed";

export function picturesUnder(now: PdfRead, lost: ReadonlyMap<PageModel, Lost>, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const isWithheld = [...lost.values()].some((l) => l.taken.length > 0);
  const boxesOn = (p: PageModel): number => {
    const old = before(p);
    const isNew = (r: Area): boolean => old !== undefined && isScanned(p) && !old.darkBoxes.some((b) => isSame(b.rect, r));
    return p.darkBoxes.filter((b) => b.picture && Math.min(b.rect.x1 - b.rect.x0, b.rect.bottom - b.rect.top) >= LEAST && (isWithheld || isNew(b.rect))).length;
  };
  const pages = now.model.pages.flatMap((p) => {
    const boxes = boxesOn(p);
    return boxes === 0 ? [] : [{ at: pageName(now.model, p), boxes }];
  });
  const [first] = pages;
  if (first === undefined) return [];
  const [onePage, oneBox] = [pages.length === 1, pages.reduce((n, p) => n + p.boxes, 0) === 1];
  return [
    {
      key: `pictures under ${pages.map((p) => p.at).join(" ")}`,
      at: onePage ? first.at : `pages ${listed(pages.map((p) => p.at.replace("page ", "")))}`,
      seen: `the picture${onePage ? "" : "s"} there still hold${onePage ? "s" : ""} what stands under the black box${oneBox ? "" : "es"}, which ${oneBox ? "is" : "are"} only drawn over ${onePage ? "it" : "them"}: anybody can take ${onePage ? "it" : "a picture"} out of the file and see that`,
      fix: "Take it out of the picture itself (PyMuPDF: `page.add_redact_annot(rect, fill=(0, 0, 0))` for each box, then `page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS)`), then take the picture out and look at it",
      rank: 1,
    },
  ];
}
