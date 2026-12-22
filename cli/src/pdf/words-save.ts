// A save's printed words: each line of pages/NN.md the agent changed, written into its page's own content
// (session/pdf/words.ts) as a version of the file, before the values, notes and pages of the same save, so a note can
// quote the new words. A line not written is named with what to write, and the page's file then holds what the page
// prints again.
import { randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import type { RefusalReason } from "@agentic-office/contracts";
import { changePdfWords, type PdfWords } from "@agentic-office/service/session/pdf";
import {
  pageWordsDiff,
  reasonWords,
  wordsNow,
  wordsWhy,
  type WordsLine,
  type WordsProblem,
} from "@agentic-office/service/ao/pdf";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { readUndos, writeUndos, type HostRecord, type Paths } from "@agentic-office/host/state";
import { textIn } from "../laid.ts";
import type { Ports } from "../ports.ts";
import { editedPages, type PdfBase } from "./folder.ts";
import { listed } from "./pages-receipt.ts";

export interface WordsAsked {
  readonly lines: readonly WordsLine[];
  readonly problems: readonly WordsProblem[];
  /** The page files the agent took away: the layout puts each back. */
  readonly gone: readonly string[];
}

/** What the agent changed of the pages' files, or null when nothing. */
export function wordsAsked(p: Paths, base: PdfBase): WordsAsked | null {
  const paths = editedPages(p, base);
  if (paths.length === 0) return null;
  const read = paths.flatMap((path) => {
    const now = textIn(p.folder, path);
    const page = Number(/(\d+)\.md$/u.exec(path)?.[1] ?? "0");
    return now === null ? [] : [pageWordsDiff(path, page, base.files[path] ?? "", now)];
  });
  return {
    lines: read.flatMap((d) => d.lines),
    problems: read.flatMap((d) => d.problems),
    gone: paths.filter((path) => textIn(p.folder, path) === null),
  };
}

export interface WordsSaved {
  readonly written: boolean;
  /** Every change was written. */
  readonly all: boolean;
  /** The save's lines about them, first in its receipt. */
  readonly lines: readonly string[];
}

/** The words as a version of the file, with an undo record from the version before it. */
async function committed(p: Paths, host: HostRecord, w: Extract<PdfWords, { k: "written" }>): Promise<boolean> {
  const door = new DiskVersionDoor(p, host.file, null);
  const before = door.onDisk().version;
  const c = await door.commitWrite({
    file: host.file,
    baseVersion: before,
    bytes: w.bytes,
    via: "tool",
    actor: aoHost().actor(host.author),
    provenance: null,
  });
  if ("staleBase" in c) return false;
  writeUndos(p, [...readUndos(p), { before, after: c.committed }]);
  await aoHost().sidecar(p.file).putAnchorMap(c.committed, w.anchors);
  return true;
}

export async function saveWords(p: Paths, host: HostRecord, asked: WordsAsked, ports: Ports): Promise<WordsSaved> {
  const version = new DiskVersionDoor(p, host.file, null).onDisk().version;
  const r: PdfWords =
    asked.lines.length === 0
      ? { k: "nothing", answers: [] }
      : await changePdfWords(
          { bytes: new Uint8Array(readFileSync(p.file)), version },
          asked.lines.map((l) => l.asked),
          {
            engine: ports.of("pdf").pdfium,
            sidecar: aoHost().sidecar(p.file),
            entropy: { bytes: (n) => new Uint8Array(randomBytes(n)) },
          },
        );
  const kept = r.k !== "written" || (await committed(p, host, r));
  const answers = !kept || r.k === "refused" || r.k === "failed" ? [] : r.answers;
  const at = (l: { readonly path: string; readonly line: number }): string => `${l.path} line ${l.line}`;
  const done = asked.lines.flatMap((l) => {
    const a = answers.find((x) => x.asked === l.asked);
    return a !== undefined && "done" in a && a.done.length > 0 ? [{ l, a }] : [];
  });
  const not = [
    ...asked.lines.flatMap((l) => {
      const a = answers.find((x) => x.asked === l.asked);
      return a !== undefined && "refused" in a ? [`  ${at(l)}: ${wordsWhy(a.refused, p.name)}.`] : [];
    }),
    ...asked.problems.map((x) => `  ${at(x)}: ${x.why}.`),
  ];
  const whole = !kept
    ? `${p.name} changed on disk while ao read it`
    : r.k === "refused"
      ? forbidden(p.name, r.reason)
      : r.k === "failed"
        ? `ao's own check found that ${r.why}`
        : null;
  const paths = [...new Set([...asked.lines, ...asked.problems].map((l) => l.path))];
  const pages = [...new Set(done.map((d) => d.l.asked.page))];
  return {
    written: r.k === "written" && kept,
    all: whole === null && not.length === 0 && asked.gone.length === 0,
    lines: [
      ...(done.length === 0
        ? []
        : [
            `Saved ${p.name}: words changed in print on ${listed(pages.map((n) => `page ${n}`))}, in the page's own letters. The file is written whole, so no earlier look of ${pages.length === 1 ? "the page" : "the pages"} stays in it, and drawn before and after, nothing else of ${pages.length === 1 ? "it" : "them"} differs:`,
            ...done.map(({ l, a }) => `  ${at(l)}: ${wordsNow(a)}.`),
          ]),
      ...(whole === null
        ? []
        : [`Not saved: ${whole}, so no printed word was changed, and ${listed(paths)} ${paths.length === 1 ? "is" : "are"} as laid out again.`]),
      ...(not.length === 0
        ? []
        : [`Not written, and ${listed(paths)} ${paths.length === 1 ? "holds" : "hold"} what the page prints again:`, ...not]),
      ...asked.gone.map((path) => `${path} was gone, and is put back: to take words off a page, take them out of its lines.`),
    ],
  };
}

/** Why a file takes no change of its pages' words, as a change of its page list says it. */
function forbidden(name: string, r: RefusalReason): string {
  if (r.code !== "signature_forbids") return reasonWords(r, (a) => a, "it is read only, so nothing can be written into it");
  if (r.kind === "permissions")
    return `${name} is encrypted, and the permissions its owner set forbid a change to its pages. Tell the user: whoever holds the owner password can save a copy that allows it, and ao changes that copy`;
  const stem = name.replace(/\.pdf$/iu, "");
  return `${name} is signed${r.signer === null ? "" : ` by ${r.signer}`}, and a change to its pages would break the signature. Make a copy to change: ao new "${stem} copy.pdf" --from "${name}", then change the copy's pages/NN.md`;
}
