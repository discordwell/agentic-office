// Words in a content control that is bound to a value the file keeps elsewhere: a cover page's title, which Word takes
// from the file's own title. By the format (ECMA-376 Part 1, 17.5.2.6) that value replaces the control's words as the
// file is opened, in LibreOffice too, so a script that writes the words alone sees them in the file, and a reader the
// old ones. A value that is empty is not spoken of: LibreOffice leaves the words then.
import type { OpenDocument } from "@agentic-office/contracts";
import { child, controlProps, tieOf, viewOf, type Named } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { allWords, tokensOf } from "./word-tokens.ts";

interface Kept {
  readonly value: string;
  /** What a person calls it, and how a script writes it. */
  readonly name: string;
  readonly how: string;
}
interface Bound extends Kept {
  readonly shows: string;
  readonly isDay: boolean;
  /** The value it is bound to, the same in both files. */
  readonly to: string;
}

/** The core properties as python-docx names them, by what Word calls each. */
const PYTHON: Readonly<Record<string, string>> = { title: "title", author: "author", subject: "subject", tags: "keywords", comments: "comments", category: "category", status: "content_status" };

function boundAt(doc: OpenDocument, n: Named, at: number): Bound | null {
  const { kind, items, placeholder, pr, content } = controlProps(n, at);
  if (content < 0 || placeholder || !["plain_text", "combo_box", "drop_down", "date"].includes(kind)) return null;
  const tie = tieOf(doc, n, pr);
  if (tie === null) return null;
  const held = tie.held.trim();
  const python = tie.property === null ? undefined : PYTHON[tie.property];
  return {
    ...{ to: tie.key, shows: allWords(n, content), isDay: kind === "date" },
    value: items.find((i) => i.value === held)?.display ?? held,
    name: tie.name,
    how: python === undefined ? (tie.property === null ? tie.name : `${tie.name}, in ${tie.part.slice(1)}`) : `python-docx: doc.core_properties.${python}`,
  };
}

/** The controls that a page shows, with what each is bound to. */
function boundIn(doc: OpenDocument): Bound[] {
  const stories = viewOf(doc).wdoc.stories.filter((s) => s.scope !== "cmt" && s.shows?.length !== 0);
  const found = stories.map((s) => [s.named, tokensOf(s.named, "w:sdt").filter((at) => child(s.named, at, "w:sdtPr") >= 0)] as const);
  return found.flatMap(([n, all]) => all.flatMap((at) => boundAt(doc, n, at) ?? []));
}

const bare = (t: string): string => t.replace(/_x000d_|\s/giu, "").toLowerCase();
/** Whether words name a day that is kept as "2026-03-05T00:00:00": by its year and its number, or its year alone. */
const isDayOf = (shows: string, value: string): boolean => {
  const [, y = "", , d = ""] = /^(\d{4})-(\d\d)-(\d\d)/u.exec(value) ?? [];
  const numbers = (shows.match(/\d+/gu) ?? []).map(Number);
  return y === "" || ((numbers.includes(Number(y)) || numbers.includes(Number(y) % 100)) && (numbers.length === 1 || numbers.includes(Number(d))));
};
const agrees = ({ shows, value, isDay }: Bound): boolean => value === "" || shows === "" || bare(shows) === bare(value) || (isDay && isDayOf(shows, value));

const NAMED = 4;
/** The words that a reader does not see, as the value their control is bound to is another. */
export function boundBehind(was: OpenDocument | null, now: OpenDocument): Finding[] {
  const apart = boundIn(now).filter((b) => !agrees(b));
  if (apart.length === 0) return [];
  const olds = was === null ? [] : boundIn(was);
  const had = new Set(olds.map((o) => `${o.to} ${bare(o.shows)} ${o.value}`));
  const shown = new Set(olds.map((o) => `${o.to} ${bare(o.shows)}`));
  // Where the value alone was written anew, a reader sees the new one: nothing is lost.
  const lost = apart.filter((b) => !had.has(`${b.to} ${bare(b.shows)} ${b.value}`) && !shown.has(`${b.to} ${bare(b.shows)}`));
  const each = [...new Map(lost.map((b) => [`${b.to} ${bare(b.shows)}`, b] as const)).values()];
  if (each.length === 0) return [];
  const one = each.length === 1;
  const isBack = each.every((b) => olds.some((o) => o.to === b.to && o.value === b.value));
  const [first] = each;
  const becomes = each.slice(0, NAMED).map((b) => `"${cut(b.shows)}" is "${cut(b.value)}" there, ${b.name}`);
  return [{
    key: `bound behind ${each.map((b) => b.to).join("|")}`,
    at: "the text",
    seen: one
      ? `"${cut(first?.shows ?? "")}" stands in a content control that Word fills from ${first?.name} as it opens the file, and a reader sees "${cut(first?.value ?? "")}"${isBack ? " again" : ""}`
      : `${each.length} pieces of text stand in content controls that Word fills from elsewhere in the file as it opens it, and a reader sees ${isBack ? "the old ones" : "other words"}: ${becomes.join("; ")}${each.length > NAMED ? `; and ${each.length - NAMED} more` : ""}`,
    fix: `${isBack ? `Write ${one ? "it" : "each"} there too` : "Make the two agree"} (${[...new Set(each.map((b) => b.how))].join("; ")})`,
    rank: 1,
  }];
}
