// A Word file's text in files the folder was not laid out in: a new file in body/, which stands where its name sorts
// among the others, and the whole text written again in files of the agent's own, body.md for those in body/ or the
// other way round, once those the folder had are gone. A save reads its text from the files it laid out, so the lines
// of the new ones go in there first, each block it knows back in its own file as far as their order lets it. A body.md
// beside the files it was laid out in is an old copy of the text, and stays out (astray.ts). A header.md or footer.md
// is read as the first section's own.
import { existsSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { increasing } from "@agentic-office/service/core/compare";
import { inFolderOrder } from "@agentic-office/service/folder";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { isBody, listed } from "./layout.ts";

const ANCHOR = /^\{([0-9a-z]{6})\}/u;
const BARE = /^\{[0-9a-z]{6}\}\s*$/u;
const END = "⟦end of the document⟧";
const ROW = /^\s*(?:\{[0-9a-z]{6}\})?\s*\|/u;

/** A run of lines that starts at an {anchor}, or at the head of its file, and the laid-out file it is of. */
interface Run {
  readonly lines: string[];
  /** The laid-out file, by its place, that holds the run's anchor; null for one no anchor starts. */
  readonly of: number | null;
  /** The file it stands in, where that is one the folder laid out. */
  readonly in: number | null;
}

function runsOf(text: string, of: ReadonlyMap<string, number>, at: number | null): Run[] {
  const runs: Run[] = [];
  for (const line of text.replace(/\n+$/u, "").split("\n")) {
    const anchor = ANCHOR.exec(line)?.[1];
    const last = runs.at(-1);
    // The end of the document is of the last paragraph only where that one has no words.
    const apart = line.includes(END) && !BARE.test(last?.lines.at(-1) ?? "");
    if (anchor === undefined && last !== undefined && !apart) last.lines.push(line);
    else if (apart) runs.push({ lines: [line], of: last?.of ?? null, in: at });
    else runs.push({ lines: [line], of: of.get(anchor ?? "") ?? null, in: at });
  }
  return runs;
}

/** The runs with that of the end of the document, whose line the last file holds, after every other. */
function endLast(runs: readonly Run[], base: string): Run[] {
  const ends = (r: Run): boolean => r.lines.some((l) => l.includes(END));
  const end = runs.filter(ends);
  if (end.length > 0) return [...runs.filter((r) => !ends(r)), ...end];
  const laid = runsOf(base, new Map(), null).filter(ends);
  return [...runs, ...laid];
}

/** Each laid-out file's text, by its place, holding the runs in their order. */
function placed(runs: readonly Run[], files: number): string[] {
  const known = runs.flatMap((r, k): [number, number][] => {
    const file = r.in ?? r.of;
    return file === null ? [] : [[k, file * runs.length + k]];
  });
  const fixed = new Map(increasing(known).map(([k, at]) => [k, Math.floor(at / runs.length)] as const));
  const out: string[][] = Array.from({ length: files }, () => []);
  let at = 0;
  runs.forEach((r, k) => {
    at = fixed.get(k) ?? at;
    const lines = out[at];
    // Two tables' rows, one file's last and the next one's first, stay two tables.
    if (r.of === null && ROW.test(lines?.at(-1) ?? "") && ROW.test(r.lines[0] ?? "")) lines?.push("");
    lines?.push(...r.lines);
  });
  return out.map((lines) => (lines.length === 0 ? "" : `${lines.join("\n")}\n`));
}

/** The files the agent added that the text is read from, and those the folder laid out. */
function ownOf(p: Paths, laid: readonly string[]): string[] {
  const now = filesUnder(p.folder).filter((f) => isBody(f) && f.endsWith(".md"));
  const own = now.filter((f) => !laid.includes(f)).sort(inFolderOrder);
  return now.length === own.length ? own : own.filter((f) => f !== "body.md");
}

/** What a header or footer written in a file of its own is in the folder. */
const RUNNING = [
  ["header.md", "header"],
  ["footer.md", "footer"],
] as const;
const HEAD_FOOT = "header-footer.md";

/** header.md and footer.md as lines of header-footer.md, where the first section shows none of its kind yet. */
function runningRead(p: Paths): string[] {
  const at = (path: string): string => join(p.folder, path);
  return RUNNING.flatMap(([path, kind]) => {
    if (!existsSync(at(path)) || !existsSync(at(HEAD_FOOT))) return [];
    const has = readFileSync(at(HEAD_FOOT), "utf8");
    if (new RegExp(`\\[[^\\]]*\\b${kind}\\b`, "u").test(has)) return [];
    const words = readFileSync(at(path), "utf8").split("\n").filter((l) => l.trim() !== "");
    if (words.length === 0) return [];
    const lines = words.map((l) => `[section 1 · ${kind}] ${l.trim()}`);
    writeAtomic(at(HEAD_FOOT), `${has.replace(/\n*$/u, has.trim() === "" ? "" : "\n")}${lines.join("\n")}\n`);
    rmSync(at(path));
    return [`Read as the ${kind} of section 1: ${path}, whose words are in ${HEAD_FOOT}.`];
  });
}

/** The text of the agent's own files put in those of the layout `base`, and what a save says of it. */
export const ownFilesRead = (p: Paths, base: ReadonlyMap<string, string>): readonly string[] => [
  ...bodyRead(p, base),
  ...runningRead(p),
];

/** What a save says of the laid-out files gone from the folder, their text read as taken out where others stand. */
function goneSaid(gone: readonly string[], others: boolean): string[] {
  if (gone.length === 0) return [];
  if (others)
    return [
      `Gone from the folder, so the text of ${gone.length === 1 ? "it" : "each"} is taken out, but for what stands in another file: ${listed(gone)}.`,
    ];
  return [
    `Gone from the folder with no other file of the text in its place, so put back as the document has it: ${listed(gone)}. To delete text, delete its lines.`,
  ];
}

function bodyRead(p: Paths, base: ReadonlyMap<string, string>): readonly string[] {
  const laid = [...base.keys()].filter(isBody).sort(inFolderOrder);
  const own = ownOf(p, laid);
  const read = (path: string): string | null =>
    existsSync(join(p.folder, path)) ? folderText(join(p.folder, path)) : null;
  const texts = new Map([...laid, ...own].map((path) => [path, read(path)] as const));
  const gone = laid.filter((path) => texts.get(path) === null);
  const whole = gone.length === laid.length;
  if (own.length === 0 && (gone.length === 0 || whole)) return goneSaid(gone, false);
  if (laid.length === 0) return [];
  const of = new Map<string, number>();
  laid.forEach((path, k) => {
    for (const m of (base.get(path) ?? "").matchAll(/^\{([0-9a-z]{6})\}/gmu)) of.set(m[1] ?? "", k);
  });
  const typed = own.map((path) => texts.get(path) ?? "").join("\n");
  const runs = [...laid, ...own].sort(inFolderOrder).flatMap((path) => {
    const text = texts.get(path) ?? "";
    return text.trim() === "" ? [] : runsOf(text, of, own.includes(path) ? null : laid.indexOf(path));
  });
  placed(endLast(runs, base.get(laid.at(-1) ?? "") ?? ""), laid.length).forEach((text, k) => {
    const path = laid[k] ?? "";
    if (texts.get(path) !== text) writeAtomic(join(p.folder, path), text);
  });
  for (const path of own) rmSync(join(p.folder, path));
  if (whole) return [`Read as the whole text: ${listed(own)}, in place of ${listed(laid)}.`];
  // One whose blocks a new file holds is that file under another name.
  const taken = gone.filter((path) => {
    const k = laid.indexOf(path);
    return ![...of].some(([a, f]) => f === k && typed.includes(`{${a}}`));
  });
  return [...ownSaid(own), ...goneSaid(taken, true)];
}

const ownSaid = (own: readonly string[]): string[] =>
  own.length === 0
    ? []
    : [
        `Read where ${own.length === 1 ? "its name stands" : "their names stand"} among the files of the text: ${listed(own)}.`,
      ];
