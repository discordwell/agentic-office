// What somebody changed in a document between two versions of it, and what of that a third has not, for the hooks that
// keep a document as a turn left it and as the next request found it.
import { bookLines, changedByHand, changedElsewhere, deckLines, lostByHand, otherwise, pdfLines, pdfOtherwise, pdfRead, pdfSetBack, putInSince, rewordedIn, setBackIn, UNNAMED_LOST, wholeText, wordLines, wordRead, type Finding, type Lines, type Reworded, type PdfRead } from "@agentic-office/service/ao/check";
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { readOf } from "./deck-shown.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import type { FileKind } from "@agentic-office/service/ao/found";

/** The versions of a document read alike, and what is asked of them; null where one of them cannot be read. */
async function readAll<T>(files: readonly string[], env: NodeJS.ProcessEnv, limit: Limit, ask: <R>(kind: Lines<R>, reads: readonly R[]) => T): Promise<T | null> {
  const [first = ""] = files;
  const all = files.map(bytesOf);
  /** Nothing where one of them is only the words why it cannot be read. */
  const asked = <R extends object>(kind: Lines<R>, reads: readonly (R | string)[]): T | null => {
    const read = reads.filter((r): r is R => typeof r !== "string");
    return read.length < files.length ? null : ask(kind, read);
  };
  switch (kindOf(first)) {
    case "workbook":
      return asked(bookLines, all.map(modelOf));
    case "pptx":
      return asked(deckLines, all.map(readOf));
    case "docx":
      return asked(wordLines, all.map((bytes) => {
        const opened = openPackage(bytes, DEFAULT_LIMITS);
        return opened.ok ? wordRead(opened.doc) : opened.refusal.detail;
      }));
    case "pdf": {
      const ports = aoPorts(env, null, limit);
      try {
        const reads: Awaited<ReturnType<typeof pdfRead>>[] = [];
        for (const bytes of all) reads.push(await pdfRead(bytes, ports.of("pdf").pdfium));
        return asked(pdfLines, reads);
      } finally {
        await ports.close();
      }
    }
    default:
      return null;
  }
}

/** What `b` says and holds otherwise than `a`, the same document before, a line each; none where a reader sees no difference, null where one cannot be read. */
export const handChanges = (a: string, b: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<string[] | null> =>
  readAll([a, b], env, limit, (kind, [was, now]) => (was === undefined || now === undefined ? [] : changedByHand(kind, was, now)));

/** A document before and after a change: all that it says in both, the lines and rows that read otherwise, and what handChanges says. */
export interface Since {
  readonly kind: FileKind | null;
  readonly was: string;
  readonly now: string;
  readonly reworded: readonly Reworded[];
  readonly lines: readonly string[];
}
/** That of `b` against `a`, the same document before; null where one cannot be read. */
export const sinceThen = (a: string, b: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<Since | null> =>
  readAll([a, b], env, limit, (kind, [was, now]) =>
    was === undefined || now === undefined ? null : { kind: kindOf(a), was: wholeText(kind, was), now: wholeText(kind, now), reworded: rewordedIn(kind, was, now), lines: changedByHand(kind, was, now) });

/** All that a document says, a line or a row each; nothing where it cannot be read. */
export const readingOf = async (file: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<string> =>
  (await readAll([file], env, limit, (kind, [read]) => (read === undefined ? "" : wholeText(kind, read)))) ?? "";

/** What was changed from `a` to `b` that `c`, a document made from `a`, has not, a line each; null where one cannot be read. */
export const notTaken = (a: string, b: string, c: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<string[] | null> =>
  readAll([a, b, c], env, limit, (kind, [was, now, other]) => (was === undefined || now === undefined || other === undefined ? [] : changedElsewhere(kind, was, now, other)));

/** What `pdf` or `office` says of versions of a document, whichever they are; false where one cannot be read. */
async function askWhole(files: readonly string[], env: NodeJS.ProcessEnv, limit: Limit, pdf: (reads: readonly PdfRead[]) => boolean, office: (docs: readonly OpenDocument[]) => boolean): Promise<boolean> {
  if (kindOf(files[0] ?? "") === "pdf") {
    const ports = aoPorts(env, null, limit);
    try {
      const reads: (PdfRead | string)[] = [];
      for (const file of files) reads.push(await pdfRead(bytesOf(file), ports.of("pdf").pdfium));
      const read = reads.filter((r): r is PdfRead => typeof r !== "string");
      return read.length === files.length && pdf(read);
    } finally {
      await ports.close();
    }
  }
  const docs = files.flatMap((file) => {
    const opened = openPackage(bytesOf(file), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
    return opened.ok ? [opened.doc] : [];
  });
  return docs.length === files.length && office(docs);
}
/** Whether `b` is otherwise than `a`, the same document before, in more than what a program's save changes: asked where handChanges sees nothing. */
export const isOtherwise = (a: string, b: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<boolean> =>
  askWhole([a, b], env, limit, ([was, now]) => was !== undefined && now !== undefined && pdfOtherwise(was, now), ([was, now]) => was !== undefined && now !== undefined && otherwise(was, now));

/** What was changed from `a` to `b` that `c`, the same document after, has not, and where nothing of that has a line, whether it has not; null where one of them cannot be read. */
export async function handLost(a: string, b: string, c: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[] | null> {
  const lost = await readAll([a, b, c], env, limit, (kind, [was, now, last]) => (was === undefined || now === undefined || last === undefined ? [] : lostByHand(kind, was, now, last)));
  if (lost === null || lost.length > 0 || (await handChanges(a, b, env, limit))?.length !== 0) return lost;
  const back = await askWhole(
    [a, b, c], env, limit,
    ([was, now, last]) => was !== undefined && now !== undefined && last !== undefined && pdfSetBack(was, now, last),
    ([was, now, last]) => was !== undefined && now !== undefined && last !== undefined && setBackIn(was, now, last),
  );
  return back ? [UNNAMED_LOST] : [];
}

/** What a check against `was` found, less that things are gone which `older`, the same document before, did not hold; null where one cannot be read. */
export const lessPutIn = (found: readonly Finding[], older: string, was: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[] | null> =>
  readAll([older, was], env, limit, (kind, [first, last]) => {
    if (first === undefined || last === undefined) return found;
    const isOwn = putInSince(kind, first, last);
    return found.filter((f) => !isOwn(f));
  });
