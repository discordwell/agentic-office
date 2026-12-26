// Words in a content control that is bound to a value the file keeps elsewhere: a cover page's title, which Word takes
// from the file's own title. By the format (ECMA-376 Part 1, 17.5.2.6) that value replaces the control's words as the
// file is opened, in LibreOffice too, so a script that writes the words alone sees them in the file, and a reader the
// old ones. A value that is empty is not spoken of: LibreOffice leaves the words then.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, controlProps, customXmlParts, packagePart, propertiesPart, relationshipsOf, viewOf, type Named } from "../../core/index.ts";
import { attributesOf, childElements, localName, tagName, textContent, type XmlTokens } from "../../core/xml/index.ts";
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

const CORE = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
const EXTENDED = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";
/** The core properties by their elements: as Word names them, and as python-docx does. */
const PROPERTIES: Readonly<Record<string, readonly [word: string, python: string]>> = {
  title: ["title", "title"],
  creator: ["author", "author"],
  subject: ["subject", "subject"],
  keywords: ["tags", "keywords"],
  description: ["comments", "comments"],
  category: ["category", "category"],
  contentStatus: ["status", "content_status"],
};

/** The element that a plain path leads to, "/ns0:coreProperties[1]/ns1:title[1]"; null for any other path. */
function elementAt(t: XmlTokens, path: string): number | null {
  const steps = path.split("/").slice(1).map((s) => /^(?:[\w.-]+:)?([\w.-]+)(?:\[(\d+)\])?$/u.exec(s));
  let among = [t.root];
  let at: number | null = null;
  for (const step of steps) {
    const found = among.filter((i) => localName(tagName(t, i)) === step?.[1])[Number(step?.[2] ?? 1) - 1];
    if (found === undefined) return null;
    [at, among] = [found, childElements(t, found)];
  }
  return at;
}

const tokensIn = (doc: OpenDocument, part: Parameters<typeof packagePart>[1]): XmlTokens | undefined => packagePart(doc, part)?.xml?.tokens;
/** The parts a control may be bound to, by the ids that name them. */
function storesOf(doc: OpenDocument): ReadonlyMap<string, { readonly part: string; readonly tokens: XmlTokens }> {
  const own = ([[CORE, "core"], [EXTENDED, "extended"]] as const).flatMap(([id, kind]) => {
    const part = propertiesPart(doc, kind);
    const tokens = tokensIn(doc, part);
    return tokens === undefined ? [] : [[id, { part, tokens }] as const];
  });
  const data = customXmlParts(doc).flatMap(({ part, tokens }) =>
    relationshipsOf(doc, part).flatMap((r) => {
      const props = r.part === null ? undefined : tokensIn(doc, r.part);
      const id = props === undefined ? undefined : attributesOf(props, props.root).find((a) => localName(a.name) === "itemID")?.raw;
      return id === undefined ? [] : [[id.toUpperCase(), { part, tokens }] as const];
    }),
  );
  return new Map([...data, ...own]);
}

function boundAt(n: Named, at: number, stores: ReturnType<typeof storesOf>): Bound | null {
  const { kind, items, placeholder, pr, content } = controlProps(n, at);
  const binding = pr < 0 ? -1 : child(n, pr, "w:dataBinding");
  if (binding < 0 || content < 0 || placeholder || !["plain_text", "combo_box", "drop_down", "date"].includes(kind)) return null;
  const [id, path] = [(attr(n, binding, "w", "storeItemID") ?? "").toUpperCase(), attr(n, binding, "w", "xpath") ?? ""];
  const store = stores.get(id);
  const el = store === undefined ? null : elementAt(store.tokens, path);
  if (store === undefined || el === null || childElements(store.tokens, el).length > 0) return null;
  const [held, local] = [textContent(store.tokens, el).trim(), localName(tagName(store.tokens, el))];
  const property = id === CORE ? PROPERTIES[local] : undefined;
  return {
    ...{ to: `${id} ${path}`, shows: allWords(n, content), isDay: kind === "date" },
    value: items.find((i) => i.value === held)?.display ?? held,
    name: property === undefined ? `<${local}> in ${store.part.slice(1)}` : `the file's ${property[0]}`,
    how: property === undefined ? `<${local}> in ${store.part.slice(1)}` : `python-docx: doc.core_properties.${property[1]}`,
  };
}

/** The controls that a page shows, with what each is bound to. */
function boundIn(doc: OpenDocument): Bound[] {
  const stories = viewOf(doc).wdoc.stories.filter((s) => s.scope !== "cmt" && s.shows?.length !== 0);
  const found = stories.map((s) => [s.named, tokensOf(s.named, "w:sdt").filter((at) => child(s.named, at, "w:sdtPr") >= 0)] as const);
  if (found.every(([, all]) => all.length === 0)) return [];
  const stores = storesOf(doc);
  return found.flatMap(([n, all]) => all.flatMap((at) => boundAt(n, at, stores) ?? []));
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
