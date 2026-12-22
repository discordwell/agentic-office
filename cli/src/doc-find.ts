// ao find on a Word file: every place the file holds some words. The folder's lines first, each with its file and
// line; then what no line shows: a header or footer no page prints, alt text, WordArt, a field's code, the file's
// other properties and its other parts (service/ao unseen.ts). A line's marks do not part its words.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { filesUnder } from "@agentic-office/host/store";
import { pathsOf } from "@agentic-office/host/state";
import { wordsOutside, wordsShown, type Held } from "@agentic-office/service/ao";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { inFolderOrder } from "@agentic-office/service/folder";
import { ANCHOR, around, formsOf, hits } from "./find-words.ts";
import type { Said } from "./verbs.ts";

/** The folder's files that hold none of the document's words: its guide, and what the drawn pages say again. */
const NO_LINES = new Set(["README.md", "pages.md"]);
/** The signs a line writes for bold, italics and the like, and the backslash before a sign that is text. */
const MARKS = /\*+|~~|<\/?(?:u|sup|sub)>|\\(?=[^\s\p{L}\p{N}])/gu;

function lineHits(folder: string, forms: readonly string[]): string[] {
  const files = filesUnder(folder).filter(
    (f) => f.endsWith(".md") && !f.startsWith(".") && !NO_LINES.has(f),
  );
  return files.sort(inFolderOrder).flatMap((path) =>
    folderText(join(folder, path))
      .split("\n")
      .flatMap((l, i) => {
        const said = l.replace(ANCHOR, "");
        return hits(said, forms) || hits(said.replace(MARKS, ""), forms)
          ? [`- ${path} line ${i + 1}: ${around(l, forms)}`]
          : [];
      }),
  );
}

/** A line for each place, its words once each. */
function heldHits(held: readonly Held[], forms: readonly string[]): string[] {
  const places = new Map<string, Set<string>>();
  for (const h of held) {
    if (!hits(h.text, forms)) continue;
    const at = places.get(h.where) ?? new Set<string>();
    places.set(h.where, at.add(JSON.stringify(around(h.text, forms))));
  }
  return [...places].map(([where, words]) => `- ${where}: ${[...words].join("; ")}`);
}

export function docFind(file: string, words: string): Said {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  if (words.trim() === "") return { exit: 2, text: "ao find: give the words to find" };
  const opened = openPackage(new Uint8Array(readFileSync(p.file)), DEFAULT_LIMITS);
  if (!opened.ok) return { exit: 2, text: `ao find: ${p.name} does not open as a Word file` };
  const forms = formsOf(words);
  const laid = existsSync(p.folder);
  const styles = laid ? readFileSync(join(p.folder, "styles.md"), "utf8") : "";
  // styles.md's last line shows some of the file's properties, which that line then finds.
  const outside = wordsOutside(opened.doc).filter(
    (h) => !(h.where.startsWith("docProps/") && styles.includes(`"${h.text}"`)),
  );
  const all = [
    ...(laid ? lineHits(p.folder, forms) : heldHits(wordsShown(opened.doc), forms)),
    ...heldHits(outside, forms),
  ];
  const asked = forms.length > 1 ? `"${words.trim()}" (or ${forms[1] ?? ""})` : `"${words.trim()}"`;
  const unread = laid
    ? []
    : [
        `${p.name} has no folder, so the file itself was searched: ao open lays out its lines, which find then names by file and line.`,
      ];
  const found =
    all.length === 0
      ? [
          `${asked} is nowhere in ${p.name}: its text, tables, text boxes, headers and footers, notes, comments, tracked changes, alt text, field codes, properties and other parts were searched.`,
        ]
      : [`${asked} in ${p.name}: ${all.length} place${all.length === 1 ? "" : "s"}`, ...all];
  return { exit: 0, text: [...found, ...unread].join("\n") };
}
