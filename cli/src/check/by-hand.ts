// What somebody changed in a document between two versions of it, and what of that a third has not, for the hooks that
// keep a document as a turn left it and as the next request found it.
import { bookLines, changedByHand, deckLines, lostByHand, otherwise, pdfLines, pdfOtherwise, pdfRead, putInSince, wordLines, wordRead, type Finding, type Lines } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { modelOf } from "../xlsx/layout.ts";
import { readOf } from "./deck-shown.ts";
import { bytesOf, kindOf } from "./kinds.ts";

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

/** Whether `b` is otherwise than `a`, the same document before, in more than what a program's save changes: asked where handChanges sees nothing. */
export async function isOtherwise(a: string, b: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<boolean> {
  if (kindOf(a) === "pdf") {
    const ports = aoPorts(env, null, limit);
    try {
      const engine = ports.of("pdf").pdfium;
      const [was, now] = [await pdfRead(bytesOf(a), engine), await pdfRead(bytesOf(b), engine)];
      return typeof was !== "string" && typeof now !== "string" && pdfOtherwise(was, now);
    } finally {
      await ports.close();
    }
  }
  const [x, y] = [a, b].map((file) => openPackage(bytesOf(file), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]));
  return x?.ok === true && y?.ok === true && otherwise(x.doc, y.doc) !== null;
}

/** What was changed from `a` to `b` that `c`, the same document after, has not; null where one of them cannot be read. */
export const handLost = (a: string, b: string, c: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[] | null> =>
  readAll([a, b, c], env, limit, (kind, [was, now, last]) => (was === undefined || now === undefined || last === undefined ? [] : lostByHand(kind, was, now, last)));

/** What a check against `was` found, less that things are gone which `older`, the same document before, did not hold; null where one cannot be read. */
export const lessPutIn = (found: readonly Finding[], older: string, was: string, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[] | null> =>
  readAll([older, was], env, limit, (kind, [first, last]) => {
    if (first === undefined || last === undefined) return found;
    const isOwn = putInSince(kind, first, last);
    return found.filter((f) => !isOwn(f));
  });
