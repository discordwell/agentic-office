// The parts of a Word file that hold the words a reader sees: the body, the heads and feet, the notes.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { namedPart, relTypeIs, type Named } from "../wml/index.ts";

export interface StoryPart {
  readonly part: PartName;
  readonly n: Named;
}

const KINDS = ["header", "footer", "footnotes", "endnotes"] as const;

/** The body first, then the others as the file relates them, each once. */
export function storyParts(doc: OpenDocument): StoryPart[] {
  const main = mainDocumentPart(doc);
  const others = relationshipsOf(doc, main).flatMap((r) => (r.part !== null && KINDS.some((k) => relTypeIs(r.type, k)) ? [r.part] : []));
  return [...new Set([main, ...others])].flatMap((part) => {
    const n = namedPart(doc, part);
    return n === null ? [] : [{ part, n }];
  });
}
