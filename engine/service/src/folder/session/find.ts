// doc_find: every line of the agent's folder files, as the store holds them now, so an edit not yet saved is found as
// Read shows it, the body's files first and README.md and styles.md after them. Plain text folds look-alikes and letter
// case as the typed search does; a regex runs on the worker host first, so a pattern that backtracks without end is
// refused, not run here. It writes nothing.
import type { DocSessionDeps } from "@agentic-office/contracts";
import {
  FIND_LIMIT,
  FindInputSchema,
  type FindHit,
  type FindInput,
  type FindResult,
} from "@agentic-office/contracts/folder";
import { foldText, sourceSpan } from "../../core/projection/search.ts";
import { parseInput } from "../../session/kernel/input.ts";
import { DESCRIPTIONS } from "../docx/parse/file.ts";
import type { SessionState } from "./types.ts";

/** A line longer than this shows its anchor and the words around its first match. */
const SHOWN = 300;
const AROUND = 100;

const refused = (said: string): FindResult => ({ outcome: "refused", said });

/** Lower case that keeps every UTF-16 offset where it was, as the typed search's. */
function lowerKeep(text: string): string {
  let out = "";
  for (const c of text) {
    const l = c.toLowerCase();
    out += l.length === c.length ? l : c;
  }
  return out;
}

/** Where a line first matches, as an offset and a length in the line, or null. */
type Match = (line: string) => { readonly at: number; readonly length: number } | null;

function matcherOf(q: FindInput): Match {
  if (q.regex !== undefined) {
    const re = new RegExp(q.regex, q.ignoreCase === true ? "giu" : "gu");
    // An empty match is no hit, as in the typed search: the line's first match with a character is.
    return (line) => {
      re.lastIndex = 0;
      for (let m = re.exec(line); m !== null; m = re.exec(line)) {
        if (m[0] !== "") return { at: m.index, length: m[0].length };
        re.lastIndex += 1;
      }
      return null;
    };
  }
  const needle = lowerKeep(foldText(q.query ?? "").text);
  return (line) => {
    const f = foldText(line);
    const at = lowerKeep(f.text).indexOf(needle);
    if (at < 0) return null;
    const span = sourceSpan(f, at, at + needle.length);
    return { at: span.from, length: span.to - span.from };
  };
}

function shown(line: string, at: number, length: number): string {
  if (line.length <= SHOWN) return line;
  const anchor = /^\{[0-9a-z]{6}\} /u.exec(line)?.[0] ?? "";
  const from = Math.max(anchor.length, at - AROUND);
  const to = Math.min(line.length, at + length + AROUND);
  return `${anchor}${from > anchor.length ? "…" : ""}${line.slice(from, to)}${to < line.length ? "…" : ""}`;
}

/** Whether `file` names this file of the folder: its path in the folder, the folder's name first, or a full path. */
const names = (file: string, folder: string, path: string): boolean =>
  file === path || file === `${folder}/${path}` || file.endsWith(`/${folder}/${path}`);

/** The regex runner the typed search runs a pattern on first. */
export type FindRegex = DocSessionDeps["regex"];

export async function find(st: SessionState, raw: unknown, regex: FindRegex): Promise<FindResult> {
  const parsed = parseInput("doc.find", FindInputSchema, raw);
  if (!parsed.ok) return refused(parsed.issues.map((i) => `${i.path}: ${i.problem}`).join("; "));
  const q = parsed.value;
  if ((q.query === undefined) === (q.regex === undefined))
    return refused("Send query or regex: exactly one of them.");
  const files: { readonly name: string; readonly text: string }[] = [];
  for (const d of st.docs) {
    const now = new Map((await st.store.read(d.file)).map((f) => [f.path, f.text]));
    const last = (path: string): number => (DESCRIPTIONS.has(path) ? 1 : 0);
    for (const f of [...d.base.files].sort((a, b) => last(a.path) - last(b.path))) {
      if (q.file !== undefined && !names(q.file, d.folder, f.path)) continue;
      const name = st.docs.length > 1 ? `${d.folder}/${f.path}` : f.path;
      files.push({ name, text: now.get(f.path) ?? f.text });
    }
  }
  if (files.length === 0)
    return refused(
      `${q.file ?? ""} is not a file of the document's folder; name one as body.md is.`,
    );
  let match: Match;
  try {
    match = matcherOf(q);
  } catch (error) {
    if (!(error instanceof SyntaxError)) throw error;
    return refused(`The regex is not a JavaScript regular expression: ${error.message}.`);
  }
  if (q.regex !== undefined) {
    const over = await regex.overrun(
      q.regex,
      files.map((f) => f.text),
    );
    if (over !== null)
      return refused(`The regex ran past ${regex.limitMs} ms and was stopped; send a simpler one.`);
  }
  const hits: FindHit[] = [];
  for (const f of files)
    f.text.split("\n").forEach((line, i) => {
      const m = match(line);
      if (m !== null) hits.push({ file: f.name, line: i + 1, text: shown(line, m.at, m.length) });
    });
  const limit = q.limit ?? FIND_LIMIT;
  return {
    outcome: "found",
    input: q,
    hits: hits.slice(0, limit),
    total: hits.length,
    files: files.length,
  };
}
