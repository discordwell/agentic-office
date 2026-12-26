// Words that a change put over what a field of a Word file fills in by itself: "Plan 2032" typed where TITLE shows the
// file's title, a day where DATE shows the one on which the file is opened. Word puts its own back once it updates its
// fields, a DATE's as soon as somebody opens the file.
import { attr, fileProperties, packagePart, propertiesPart, type FileProperty } from "../../core/index.ts";
import { childElements, textContent } from "../../core/xml/index.ts";
import { fieldsIn, type Field } from "./word-fields.ts";
import type { WordRead } from "./word-read.ts";
import { cut, type Finding } from "./things.ts";

/** The property of the file that a field shows, and python-docx's name for it. */
const PROPERTIES: Readonly<Record<string, readonly [FileProperty, string]>> = {
  TITLE: ["title", "title"],
  SUBJECT: ["subject", "subject"],
  KEYWORDS: ["keywords", "keywords"],
  COMMENTS: ["description", "comments"],
  AUTHOR: ["author", "author"],
};
/** The day or time that a field shows. */
const CLOCK: Readonly<Record<string, string>> = {
  DATE: "the day on which the file is opened",
  TIME: "the time at which the file is opened",
  SAVEDATE: "the day on which the file was last saved",
  CREATEDATE: "the day on which the file was made",
  PRINTDATE: "the day on which the file was last printed",
};

interface Typed {
  readonly field: Field;
  readonly at: string;
  readonly was: string;
}
/** The fields of a file that Word updates, by the part of it they stand in and their code. */
function fieldsBy(r: WordRead): Map<string, Field[]> {
  const out = new Map<string, Field[]>();
  for (const { scope, named } of r.view.wdoc.stories) {
    if (named === null) continue;
    for (const f of fieldsIn(named)) {
      if (/^(?:1|true|on)$/u.test(attr(named, f.at, "w", "fldLock") ?? "")) continue;
      const key = `${scope} ${f.instr}`;
      out.set(key, [...(out.get(key) ?? []), f]);
    }
  }
  return out;
}

/** The fields that show other words than they did, where as many of one code stand as did. */
function typedOver(was: WordRead, now: WordRead): Typed[] {
  const before = fieldsBy(was);
  return [...fieldsBy(now)].flatMap(([key, fields]) => {
    const olds = before.get(key) ?? [];
    if (olds.length !== fields.length) return [];
    return fields.flatMap((field, i) => {
      const old = olds[i]?.shows ?? "";
      return old === "" || field.shows === "" || old === field.shows ? [] : [{ field, at: placeOf(key), was: old }];
    });
  });
}

const HOUR = 3_600_000;
/** The days of the month that a program fills in for itself, by any clock: today's, and those the file's properties name. */
function daysFilled(files: readonly WordRead[]): ReadonlySet<number> {
  const named = files.flatMap(({ doc }) => {
    const t = packagePart(doc, propertiesPart(doc, "core"))?.xml?.tokens;
    return t === undefined ? [] : childElements(t, t.root).map((i) => Date.parse(textContent(t, i)));
  });
  return new Set([Date.now(), ...named.filter(Number.isFinite)].flatMap((at) => [-14, 0, 14].map((h) => new Date(at + h * HOUR).getUTCDate())));
}
/** Whether a date or time was typed, and not filled in by a program that updated the field: it names a day, and none of those. */
const isTyped = (shows: string, days: ReadonlySet<number>): boolean => {
  const named = [...shows.matchAll(/(?<!\d)\d{1,2}(?!\d)/gu)].map(([d]) => Number(d));
  return named.length > 0 && !named.some((d) => days.has(d));
};

const placeOf = (scope: string): string => (scope.startsWith("hdr") ? "a header" : scope.startsWith("ftr") ? "a footer" : "the text");

export function typedFields(was: WordRead, now: WordRead): Finding[] {
  const typed = typedOver(was, now);
  if (typed.length === 0) return [];
  const [held, had, days] = [fileProperties(now.doc), fileProperties(was.doc), daysFilled([was, now])];
  const found = typed.flatMap(({ field, at, was: old }): Finding[] => {
    const words = `"${cut(field.shows, 40)}"`;
    const clock = CLOCK[field.name];
    const line = (fills: string, fix: string): Finding[] => [{ key: `typed field ${field.name} ${field.shows}`, at, seen: `${words} is typed over what a field fills in (${field.name}): ${fills}`, fix, rank: 1 }];
    if (clock !== undefined && !isTyped(field.shows, days)) return [];
    if (clock !== undefined) return line(`Word shows ${clock} there once it updates its fields${field.name === "DATE" || field.name === "TIME" ? ", which it does as it opens the file" : ""}`, "Take the field out and leave the words, if they are to stay");
    const property = PROPERTIES[field.name];
    if (property === undefined) return [];
    const [name, library] = property;
    // One that did not show the property before is not kept in step with it.
    const gives = held[name]?.trim() ?? "";
    if (gives === "" || gives === field.shows || had[name]?.trim() !== old) return [];
    return line(`Word puts the file's ${library} back there, "${cut(gives, 40)}", once it updates its fields`, `Give the file that ${library} too (python-docx: \`doc.core_properties.${library} = ${JSON.stringify(field.shows)}\`), or take the field out and leave the words`);
  });
  return [...new Map(found.map((f) => [f.key, f])).values()];
}
