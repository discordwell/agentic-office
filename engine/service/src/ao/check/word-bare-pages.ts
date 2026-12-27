// Pages of a Word file that lost the header, the footer or the page number they bore, while others keep them. A section
// that names no header shows the one of the section before it, and the first has none before it: a script that sets a
// section break into the text as bare markup leaves the header with the last section, and the pages before it bare. So
// does one that switches on headers of their own for even pages and writes none.
import type { OpenDocument, PageKind } from "@agentic-office/contracts";
import { attr, child, outermost, sectionProps } from "../../core/index.ts";
import { fieldsIn } from "./word-fields.ts";
import { wordsIn } from "./word-contents.ts";
import { cut, listed, type Finding } from "./things.ts";
import { pairedParas, storyLines, wordRead, type TextPara, type WordRead } from "./word-read.ts";

const BORNE = ["header", "footer", "page number"] as const;
type Borne = (typeof BORNE)[number];
type End = "header" | "footer";

/** A first section of fewer words is a cover, whose bare page is meant. */
const COVER = 120;

/** What the pages of a section but its first page bear, by the kind of page: each thing, and at which end. */
type Worn = ReadonlyMap<PageKind, ReadonlyMap<Borne, End>>;

function wornIn(read: WordRead): Worn[] {
  const { stories } = read.view.wdoc;
  const body = stories.find((s) => s.scope === "body")?.named;
  const count = body === undefined ? 0 : sectionProps(body).length;
  const out = Array.from({ length: count }, () => new Map<PageKind, Map<Borne, End>>());
  const shown = stories.flatMap((s) => {
    const at: End | null = s.scope.startsWith("hdr") ? "header" : s.scope.startsWith("ftr") ? "footer" : null;
    if (at === null) return [];
    const n = s.named;
    const holds = storyLines(read, s.scope).length > 0 || ["w:drawing", "w:pict", "w:object"].some((x) => outermost(n, n.t.root, x).length > 0);
    const marks: Borne[] = [...(holds ? [at] : []), ...(fieldsIn(n).some((f) => f.name === "PAGE") ? ["page number" as const] : [])];
    return (s.shows ?? []).map((p) => ({ ...p, at, marks }));
  });
  const evenOdd = shown.some((s) => s.pages === "odd" || s.pages === "even");
  for (const [k, worn] of out.entries()) for (const kind of evenOdd ? (["odd", "even"] as const) : (["every"] as const)) worn.set(kind, new Map());
  for (const { section, pages, at, marks } of shown) {
    if (pages === "first") continue;
    const worn = out[section - 1]?.get(pages === "other" ? "every" : pages);
    for (const m of marks) worn?.set(m, at);
  }
  return out;
}

/** The ends that a section shows and that hold nothing, as "2 footer": somebody emptied them. */
const emptiedIn = (read: WordRead): ReadonlySet<string> =>
  new Set(
    read.view.wdoc.stories.flatMap((s) => {
      const at: End | null = s.scope.startsWith("hdr") ? "header" : s.scope.startsWith("ftr") ? "footer" : null;
      const isEmpty = at !== null && storyLines(read, s.scope).length === 0 && !["w:drawing", "w:pict", "w:object", "w:fldChar", "w:fldSimple"].some((x) => outermost(s.named, s.named.t.root, x).length > 0);
      return isEmpty ? (s.shows ?? []).filter((p) => p.pages !== "first").map((p) => `${p.section} ${at}`) : [];
    }),
  );
/** Whether the pages of a section count from a number of its own, as a text does after its title and its abstract. */
function countsAnew(read: WordRead, section: number): boolean {
  const n = read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const sect = n === undefined ? undefined : sectionProps(n)[section];
  return n !== undefined && sect !== undefined && attr(n, child(n, sect, "w:pgNumType"), "w", "start") !== undefined;
}

/** Each paragraph's section, from 0. */
export function sectionsOf({ paras }: WordRead): Map<TextPara, number> {
  let at = 0;
  return new Map(paras.map((p) => [p, p.para.sect >= 0 ? at++ : at] as const));
}

/** "the header, the footer or the page number". */
const spoken = (lost: readonly Borne[]): string => listed(lost.map((m) => `the ${m}`)).replace(/ and (?=[^,]*$)/u, " or ");
/** The line on the sections whose pages lost what others still bear. */
export function barePages(before: OpenDocument, after: OpenDocument): Finding[] {
  const [was, now] = [wordRead(before), wordRead(after)];
  const [wore, wears] = [wornIn(was), wornIn(now)];
  const wholly = (worn: Worn | undefined, m: Borne): boolean => worn !== undefined && [...worn.values()].every((s) => s.has(m));
  const any = (all: readonly Worn[], m: Borne, is: boolean): boolean => all.some((w) => wholly(w, m) === is);
  const borne = BORNE.filter((m) => any(wore, m, true) && any(wears, m, false));
  if (borne.length === 0) return [];
  const [from, to] = [sectionsOf(was), sectionsOf(now)];
  const emptied = emptiedIn(now);
  const endOf = (m: Borne): End | undefined => wears.flatMap((w) => [...w.values()]).find((w) => w.has(m))?.get(m);
  const older = new Map([...pairedParas(was, now).to].map(([o, n]) => [n, o] as const));
  const bare = wears.flatMap((worn, k) => {
    const paras = now.paras.filter((p) => to.get(p) === k && p.words !== "");
    const words = paras.reduce((n, p) => n + wordsIn(p), 0);
    if (paras.length === 0 || (k === 0 && wears.length > 1 && (words < COVER || countsAnew(now, 1)))) return [];
    // Most of its text stood on pages that bore the thing.
    const bore = (m: Borne): boolean =>
      paras.reduce((n, p) => {
        const old = older.get(p);
        return old !== undefined && wholly(wore[from.get(old) ?? -1], m) ? n + wordsIn(p) : n;
      }, 0) * 2 > words;
    const lost = borne.filter((m) => !wholly(worn, m) && !emptied.has(`${k + 1} ${endOf(m) ?? ""}`) && bore(m));
    return lost.length === 0 ? [] : [{ k, lost, isEven: lost.every((m) => worn.get("odd")?.has(m) === true), first: paras[0]?.said ?? "" }];
  });
  return [...Map.groupBy(bare, (b) => `${b.isEven} ${b.lost.join()}`).values()].flatMap((g): Finding[] => {
    const [one] = g;
    if (one === undefined) return [];
    const { lost, isEven, k } = one;
    const place = wears.length === 1 ? "" : ` of section${g.length === 1 ? "" : "s"} ${listed(g.map((b) => String(b.k + 1)))}, from "${cut(one.first)}"`;
    const key = `bare pages ${lost.join()}`;
    if (isEven)
      return [
        {
          ...{ key, at: `every second page${place}`, rank: 1 },
          seen: `it no longer bears ${spoken(lost)} that the others show: the file has even pages of their own switched on, and nothing is written for them`,
          fix: "Switch them off (python-docx: doc.settings.odd_and_even_pages_header_footer = False), or write theirs too",
        },
      ];
    const holds = (w: Worn): boolean => lost.every((m) => wholly(w, m));
    const giver = wears.findIndex(holds);
    if (giver < 0) return [];
    const ends = new Set(lost.flatMap((m) => [...(wears[giver] ?? new Map<PageKind, Map<Borne, End>>()).values()].flatMap((w) => w.get(m) ?? [])));
    const [name, link] = [`section ${k + 1}`, (x: End): string => `doc.sections[${k}].${x}.is_linked_to_previous = True`];
    // Its own words stand where the number stood.
    const isWritten = [...ends].some((x) => !lost.includes(x) && wears[k]?.get("every")?.has(x) === true);
    const isAfter = k > 0 && holds(wears[k - 1] ?? new Map());
    const mend = isWritten
      ? `Put a PAGE field into the ${listed([...ends])} of ${name} too`
      : isAfter
        ? `Let ${name} show what the one before it does (python-docx: ${listed([...ends].map(link))}), or write it there`
        : `Copy the ${listed([...ends].map((x) => `w:${x}Reference`))} of section ${giver + 1}'s w:sectPr into ${name}'s: a section that has none shows those of the one before it, and there is none here`;
    return [{ key, at: `the pages${place}`, rank: 1, seen: `they no longer bear ${spoken(lost)}, which the pages of section ${giver + 1} still show`, fix: mend }];
  });
}
