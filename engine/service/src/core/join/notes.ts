// How a file's footnotes and endnotes are numbered and where they stand, in the file it is joined to. Word keeps both in
// the settings of the whole file (17.11.12, 17.11.4), which are the first file's: a section says for itself how its
// notes are numbered (17.11.11, 17.11.5), and endnotes stand after the last section of their own file, not after the
// joined one, once the settings put them at the ends of sections and the sections before it pass theirs on (17.6.12,
// w:noEndnote).
import { markupAt } from "../constructs/xml.ts";
import { sectionProps, type Named } from "../wml/index.ts";
import { child, wVal } from "../wml/names.ts";
import { elementText } from "./parts.ts";
import type { Item } from "./source.ts";
import { first } from "./source.ts";
import { spliceXml, elementRange } from "../xml/index.ts";

type Kind = "footnotePr" | "endnotePr";
const PARTS = ["pos", "numFmt", "numRestart"] as const;
const PLAIN: Readonly<Record<Kind, Readonly<Record<(typeof PARTS)[number], string>>>> = {
  footnotePr: { pos: "pageBottom", numFmt: "decimal", numRestart: "continuous" },
  endnotePr: { pos: "docEnd", numFmt: "lowerRoman", numRestart: "continuous" },
};

const said = (settings: Named | null, kind: Kind, part: (typeof PARTS)[number]): string => {
  const pr = settings === null ? -1 : child(settings, settings.t.root, `w:${kind}`);
  const el = settings === null ? -1 : child(settings, pr, `w:${part}`);
  return (settings === null || el < 0 ? undefined : wVal(settings, el)) ?? PLAIN[kind][part];
};

/** What each section of a file says of its notes, where the joined file's settings say otherwise. */
export function noteItems(n: Named, sect: number, own: Named | null, joined: Named | null): Item[] {
  const m = markupAt(n, sect);
  return (["footnotePr", "endnotePr"] as const).flatMap((kind) => {
    const parts = PARTS.filter((p) => !(kind === "endnotePr" && p === "pos") && said(own, kind, p) !== said(joined, kind, p));
    if (parts.length === 0 || child(n, sect, `w:${kind}`) >= 0) return [];
    const el = m.w.el(kind);
    return [{ name: `w:${kind}`, xml: `<${el}>${parts.map((p) => m.tag(p, [["w:val", said(own, kind, p)]], true)).join("")}</${el}>` }];
  });
}

/** Whether a file has endnotes, which stand at its end. */
export const hasEndnotes = (n: Named): boolean => n.name.includes("w:endnoteReference");

/** The mark that a section's endnotes stand after a later one, for each but the last of a file whose endnotes end it. */
export function passesEndnotes(n: Named, settings: Named | null): ReadonlyMap<number, Item> {
  if (said(settings, "endnotePr", "pos") === "sectEnd") return new Map();
  return new Map(sectionProps(n).slice(0, -1).map((s) => [s, { name: "w:noEndnote", xml: markupAt(n, s).tag("noEndnote", [], true) }]));
}

/** The settings' w:endnotePr with endnotes at the ends of sections. */
export function endnotesPerSection(n: Named, el: (local: string) => string): string {
  const pr = child(n, n.t.root, "w:endnotePr");
  const pos = `<${el("pos")} ${el("val")}="sectEnd"/>`;
  if (pr < 0) return `<${el("endnotePr")}>${pos}</${el("endnotePr")}>`;
  const { from } = elementRange(n.t, pr);
  const old = child(n, pr, "w:pos");
  const splice = old < 0 ? first(n, pr, pos) : { ...elementRange(n.t, old), text: pos };
  return spliceXml(elementText(n, pr), [{ from: splice.from - from, to: splice.to - from, text: splice.text }]);
}
