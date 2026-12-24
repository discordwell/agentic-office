// Layers that a PDF kept switched off and whose content its pages show now. The file's own list of layers alone says that
// one is off, and a program that copies the pages into a new file leaves that list behind: a draft's notes, or the words
// of another language, stand on the page for every reader.
import type { PageKey } from "@agentic-office/types";
import { arrayOf, dictOf, nameOf, type ObjectDoc, type PdfValue } from "../../core/pdf/objects/index.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, layerNames, pageTree, resolve, textString, type PageModel } from "../../core/pdf/read/index.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

/** How a file is changed so that what belongs to it as a whole stays. */
export const WHOLE = "change and save the old file itself (pypdf: `PdfWriter(clone_from=old_name)`; PyMuPDF: `pymupdf.open(old_name)`), not a new one its pages are copied into";

/** How deep forms drawn within forms are followed. */
const DEEP = 6;

/** The names of the layers that what a page draws belongs to. */
function layersOn(doc: ObjectDoc, resources: PdfValue | null, annots: readonly PdfValue[]): Set<string> {
  const names = new Set<string>();
  const seen = new Set<unknown>();
  /** `v`: a layer (/OCG), or several of them that one mark goes by (/OCMD). */
  const take = (v: PdfValue | null): void => {
    const name = at(doc, v, "Name");
    if (name?.t === "str") names.add(textString(name.v));
    const several = at(doc, v, "OCGs");
    for (const one of arrayOf(several) ?? (several === null ? [] : [several])) if (nameOf(at(doc, one, "Type")) === "OCG") take(one);
  };
  const walk = (from: PdfValue | null, deep: number): void => {
    for (const [, v] of dictOf(at(doc, from, "Properties")) ?? []) if (/^OC/u.test(nameOf(at(doc, v, "Type")) ?? "")) take(v);
    for (const [, v] of dictOf(at(doc, from, "XObject")) ?? []) {
      const drawn = resolve(doc, v);
      if (drawn === null || seen.has(drawn) || deep === 0) continue;
      seen.add(drawn);
      take(at(doc, drawn, "OC"));
      walk(at(doc, drawn, "Resources"), deep - 1);
    }
  };
  walk(resources, DEEP);
  for (const a of annots) take(at(doc, a, "OC"));
  return names;
}

const heldBy = ({ doc }: PdfRead): Map<PageKey, Set<string>> => new Map(pageTree(doc).map((node) => [node.key, layersOn(doc, node.resources, annotsOf(doc, node))]));

/** `before`: the page of the old file that one of the new file is; a page that stood there without such a layer has its like from elsewhere. */
export function layersShown(was: PdfRead, now: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const { off } = layerNames(was.doc);
  const { listed: still } = layerNames(now.doc);
  const hid = [...off].filter((n) => !still.has(n));
  if (hid.length === 0) return [];
  const held = heldBy(was);
  const holds = heldBy(now);
  const on = now.model.pages.flatMap((page) => {
    const old = before(page);
    const shown = hid.filter((n) => holds.get(page.key)?.has(n) === true && (old === undefined || held.get(old.key)?.has(n) === true));
    return shown.length === 0 ? [] : [{ at: pageName(now.model, page), shown }];
  });
  const names = [...new Set(on.flatMap(({ shown }) => shown))];
  if (names.length === 0) return [];
  const [layer, they] = names.length === 1 ? ["the layer", "it was"] : ["the layers", "they were"];
  const words = was.model.hidden.flatMap((h) => (h.fact === "layer_off" && names.includes(h.layer) ? h.on.map((o) => `"${cut(o.text, 40)}"`) : []));
  return [
    {
      key: `layers shown ${names.join("|")}`,
      at: on.length === 1 ? (on[0]?.at ?? "the file") : "the file",
      seen: `what stands on ${layer} ${some(names.map((n) => `"${cut(n, 32)}"`))} shows now${words.length === 0 ? "" : ` (${some(words)})`}: ${they} switched off, and the file's list of layers, which said so, is gone${on.length === 1 ? "" : ` (${listed(on.map((o) => o.at))})`}`,
      fix: `Copy the pages with \`ao new <file> --from <old files>\`, which keeps such a layer off, or ${WHOLE}`,
      rank: 1,
    },
  ];
}

/** The mark of a file for an archive (PDF/A), which many courts and offices ask for: gone where every page still stands. */
export function archivalGone(was: PdfRead, now: PdfRead, pages: number): Finding[] {
  const { pdfa } = was.model.meta;
  if (pdfa === null || now.model.meta.pdfa !== null || pages < was.model.pages.length) return [];
  return [{ key: "pdfa gone", at: "the file", seen: `it was marked as PDF/A-${pdfa.toLowerCase()}, the kind that archives, courts and offices ask for, and is no longer`, fix: `${WHOLE[0]?.toUpperCase() ?? ""}${WHOLE.slice(1)}, or say in your reply that it is an ordinary PDF now`, rank: 2 }];
}
