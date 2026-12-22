// A cell's link written (ECMA-376 Part 1, 18.3.1.47 hyperlink): one on an address is a relationship of the sheet's part
// with the address outside the package, one on a place of the workbook names it in `location`. A link that stands keeps
// its cells and takes the new address; a link taken off goes with its relationship where no other link has it.
import { quoteSheet } from "@agentic-office/types";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { areaOfText, attrAt, cellText, childNamed, childrenNamed, removal } from "../refs/sheet-xml.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { relId } from "../sml/xml.ts";
import { elementRange, escapeAttribute, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { PRINTING_ON, slot } from "./page-settings.ts";
import { cellPrefix } from "./rows.ts";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export interface LinkWrite {
  readonly row: number;
  readonly col: number;
  /** An address, or `#Fees!B4` for a place of the workbook; null takes the cell's link off. */
  readonly target: string | null;
}

const ADDRESS = /^(?:https?|ftp|file|mailto|tel|sms):\S/iu;

/** The address or place a link typed as `text` goes to, or why it goes to none and what would. */
export function linkTarget(
  model: WorkbookModel,
  text: string,
): { readonly target: string } | { readonly why: string; readonly expected: string } {
  const t = text.trim();
  if (ADDRESS.test(t)) return { target: t };
  if (/^www\.\S+$/iu.test(t)) return { target: `https://${t}` };
  if (/^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/u.test(t)) return { target: `mailto:${t}` };
  const place = /^#?(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/iu.exec(t);
  const name = (place?.[1]?.replaceAll("''", "'") ?? place?.[2])?.trim();
  const named = (s: string): SheetModel | undefined => model.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
  if (name !== undefined) {
    const sheet = named(name);
    return sheet === undefined
      ? { why: `the workbook has no sheet ${name}`, expected: `one of its sheets, ${model.sheets.map((s) => s.name).join(", ")}` }
      : { target: `#${quoteSheet(sheet.name)}!${(place?.[3] ?? "").toUpperCase()}` };
  }
  const bare = t.replace(/^#/u, "");
  const sheet = named(bare);
  if (t.startsWith("#") && sheet !== undefined) return { target: `#${quoteSheet(sheet.name)}!A1` };
  if (t.startsWith("#") && model.names.some((n) => n.name.toLowerCase() === bare.toLowerCase())) return { target: t };
  return { why: `${t} is no address`, expected: "https://…, mailto:…, tel:…, or a place of the workbook as #Sheet1!A1" };
}

/** Whether the element's part gives the prefix r to relationships. */
const hasPrefix = (t: XmlTokens): boolean => t.source.slice(0, t.start[t.root + 1] ?? 0).includes(`xmlns:r="${R}"`);

/** Each write's link in the sheet's part and its relationships. */
export function writeLinks(plan: PartPlan, sheet: SheetModel, writes: readonly LinkWrite[]): void {
  const { part } = sheet;
  if (part === null) throw new RangeError(`sheet ${sheet.name} has no part`);
  const t = plan.tokens(part);
  const list = childNamed(t, t.root, "hyperlinks");
  const links = list === undefined ? [] : childrenNamed(t, list, "hyperlink");
  const idOf = (el: number): string | undefined => relId(t, el);
  const p = cellPrefix(t);
  const gone = new Set<number>();
  const cuts: XmlSplice[] = [];
  const fresh: string[] = [];
  const attrs = (target: string): string => {
    if (target.startsWith("#")) return ` location="${escapeAttribute(target.slice(1), '"')}"`;
    const id = plan.relate(part, relType("hyperlink"), { url: target });
    return ` ${hasPrefix(t) ? "" : `xmlns:r="${R}" `}r:id="${id}"`;
  };
  for (const w of writes) {
    const el = links.find((x) => {
      const a = areaOfText(attrAt(t, x, "ref")?.value ?? "");
      return a !== null && w.row === a.top && w.col === a.left;
    });
    const ref = el === undefined ? cellText(w.row, w.col) : (attrAt(t, el, "ref")?.value ?? "");
    const xml = w.target === null ? "" : `<${p}hyperlink ref="${ref}"${attrs(w.target)}/>`;
    if (el === undefined) fresh.push(xml);
    else {
      gone.add(el);
      cuts.push(w.target === null ? removal(t, el) : { ...elementRange(t, el), text: xml });
    }
  }
  const kept = new Set(links.filter((x) => !gone.has(x)).map(idOf));
  for (const id of new Set([...gone].map(idOf))) if (id !== undefined && !kept.has(id)) plan.unrelate(part, id);
  const added = fresh.join("");
  const splice = (x: XmlSplice): void => plan.splice(part, x);
  // A list left with no link is one Excel mends: the last goes with its list.
  if (list !== undefined && gone.size === links.length && added === "" && writes.every((w) => w.target === null))
    return splice(removal(t, list));
  cuts.forEach(splice);
  if (added === "") return;
  const at = list === undefined ? slot(t, t.root, PRINTING_ON) : (t.start[t.pair[list] ?? list] ?? 0);
  splice({ from: at, to: at, text: list === undefined ? `<${p}hyperlinks>${added}</${p}hyperlinks>` : added });
}
