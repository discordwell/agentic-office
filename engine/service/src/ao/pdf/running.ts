// What a save that put pages into a file did to the lines that run in its pages' margins, in a reader's words.
import type { RunAnswer, RunPlan } from "../../core/pdf/running/index.ts";
import { pageList } from "./stamps.ts";

const pages = (ps: readonly number[]): string => `${ps.length === 1 ? "page" : "pages"} ${pageList(ps)}`;
const starts = (s: string): string => `${s.slice(0, 1).toUpperCase()}${s.slice(1)}`;
const quoted = (texts: readonly string[]): string => {
  const all = [...new Set(texts)].map((t) => `"${t}"`);
  return all.length <= 1 ? (all[0] ?? "") : `${all.slice(0, -1).join(", ")} and ${all.at(-1) ?? ""}`;
};
/** The first of some texts, and the last where it is another. */
const reach = (texts: readonly string[]): string => {
  const [first, last] = [texts[0] ?? "", texts.at(-1) ?? ""];
  return first === last ? `"${first}"` : `"${first}" to "${last}"`;
};

const WHY = {
  letters: "no font at hand has all its letters",
  taken: "something else stands in its place there",
  unread: "ao cannot change the way the page draws it",
} as const;

/** Entries of a contents list named in a receipt; past these, by how many. */
const NAMED = 4;

/** What became of a file's running lines; `fileOf`: the file of the folder that holds a page's words. */
export function runningSaid(run: readonly RunAnswer[], { keeps, stale, missing }: Pick<RunPlan, "keeps" | "stale" | "missing">, fileOf: (page: number) => string): string[] {
  const [given, recounted] = [true, false].map((k) => run.filter((r) => r.given === k && r.refused === null));
  const put = [...new Set((given ?? []).map((r) => r.page))];
  const first = (given ?? []).filter((r) => r.page === put[0]).map((r) => r.now);
  const others = `${put.length === 0 ? "The page numbers the pages print are" : "the numbers on the other pages are"} counted on, ${reach((recounted ?? []).map((r) => r.now))}`;
  const did = [
    ...(put.length === 0 ? [] : [`${starts(pages(put))} ${put.length === 1 ? "has" : "have"} the header and footer lines of the pages beside, ${quoted(first)}${put.length === 1 ? "" : " and so on"}`]),
    ...((recounted ?? []).length === 0 ? [] : [others]),
  ];
  return [
    ...(did.length === 0 ? [] : [`${did.join(", and ")}.`]),
    ...(keeps.length === 0 ? [] : [`${starts(pages(keeps.map((k) => k.page)))} ${keeps.length === 1 ? "keeps the page number it" : "keep the page numbers they"} came with, ${reach(keeps.map((k) => k.text))}.`]),
    ...[...Map.groupBy(stale, (e) => e.page)].map(([page, es]) => {
      const told = es.slice(0, NAMED).map((e) => `"${e.title}" says ${e.says} and is on page ${e.is}`);
      const more = es.length > NAMED ? `, and ${es.length - NAMED} more` : "";
      return `The contents on page ${page} still have the old page numbers: ${told.join(", ")}${more}. Write the new ones in ${fileOf(page)}.`;
    }),
    ...missing.slice(0, NAMED).map(({ page, of, title, number, under }) => {
      const where = under === null ? "over its first entry" : `under "${under}"`;
      return `The contents on page ${page} have no entry for page ${of}. To list it, write a line in ${fileOf(page)} ${where}: \`${title ?? "Its title"} | ${number}\`.`;
    }),
    ...[...Map.groupBy(run.filter((r) => r.refused !== null), (r) => `${r.page} ${r.given} ${r.refused ?? ""}`).values()].map((rs) => {
      const [r] = rs;
      const [was, now] = [quoted(rs.map((x) => x.was)), quoted(rs.map((x) => x.now))];
      return `Page ${r?.page ?? 0} ${r?.given === true ? `has no ${now}` : `still prints ${was}, where ${now} is due`}: ${WHY[r?.refused ?? "unread"]}.`;
    }),
  ];
}
