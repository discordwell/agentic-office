// A new markup of a draft held against the markup of it that lay there when the request came: a script that makes the
// second one from the draft may leave out a paragraph that the first one struck, and the reader finds it standing.
import { statSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, listed, struckBack, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { Copy } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import { sameDraft, type Reader } from "./made-from.ts";
import { quoted } from "@agentic-office/service/ao/found";

const docIn = (path: string): OpenDocument | null => {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing"]);
  return read.ok ? read.doc : null;
};

/** `from`: what the new file was made from; `kept`: the copy of each document that lay there, by its path. */
export async function earlierMarkup(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string, reader: Reader): Promise<Finding[]> {
  if (kindOf(file) !== "docx" || kept.has(file) || from.length !== 1) return [];
  const others = [...kept].filter(([was]) => kindOf(was) === "docx").toSorted(([, a], [, b]) => statSync(b).mtimeMs - statSync(a).mtimeMs);
  for (const [was, at] of others) {
    if (!(await sameDraft(at, file, reader))) continue;
    const [earlier, later] = [docIn(at), docIn(file)];
    const back = earlier === null || later === null ? [] : struckBack(earlier, later);
    if (back.length === 0) return [];
    const one = back.length === 1;
    const seen = `${listed(back.map((t) => quoted(cut(t))))} ${one ? "stands" : "stand"} here as text, and "${nameOf(was)}" strikes ${one ? "it" : "them"}`;
    return [{ key: `struck before ${back.join(" ")}`, at: "the text", seen, fix: `Strike ${one ? "it" : "them"} here too, unless the request takes that back`, rank: 1 }];
  }
  return [];
}
