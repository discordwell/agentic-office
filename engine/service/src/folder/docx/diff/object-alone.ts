// The line of an object that stands alone, such as ⟦text box: "…" · kept as is⟧, typed again without its anchor, as in
// a text an agent wrote out anew: it is that object's line again. A line of these words can be no other, since a save
// adds no such object.
import type { FolderLine } from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { type BaseView, groupOf, linesGone } from "./base.ts";
import { lineText, mapped } from "./line.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;

/** The words of a line with no anchor that types one object and nothing else, or null. */
function typedAlone(l: FolderLine): string | null {
  if (l.kind !== "block" || l.anchor !== "new" || l.marker !== null || l.meta.length > 0) return null;
  const [only, more] = l.text;
  return only?.t === "atom" && more === undefined ? atomText(only.token) : null;
}

/** A line as it reads with no anchor. */
const bare = (l: FolderLine | undefined): string =>
  l === undefined ? "" : lineText(l.kind === "attach" ? l : { ...l, anchor: "new" });

interface Missing {
  readonly anchor: AnchorId;
  /** The line above the object's in the base. */
  readonly under: string;
}

/** The objects whose lines no anchor names, by file group and words. A table's and a section's have their own rules. */
function missingObjects(view: BaseView, now: Lines): Map<string, Missing[]> {
  const missing = new Map<string, Missing[]>();
  for (const { anchor, line, group, order } of linesGone(view, now)) {
    if (line.kind !== "fixed" || line.nested === true) continue;
    if (/^⟦(?:table|section break)\b/u.test(line.raw)) continue;
    const key = `${group}\n${line.raw}`;
    missing.set(key, [...(missing.get(key) ?? []), { anchor, under: bare(view.groups.get(group)?.[order - 1]?.line) }]);
  }
  return missing;
}

/** The lines with the anchors of such objects given back: of two of the same words, the one under the same line. */
export function objectLinesBack(view: BaseView, now: Lines): Lines {
  const missing = missingObjects(view, now);
  if (missing.size === 0) return now;
  const back = (path: string, l: FolderLine, above: FolderLine | undefined): FolderLine => {
    const raw = typedAlone(l);
    const left = raw === null ? [] : (missing.get(`${groupOf(path)}\n${raw}`) ?? []);
    const own = left.findIndex((b) => b.under === bare(above));
    const [b] = left.splice(Math.max(own, 0), 1);
    return raw === null || b === undefined ? l : { kind: "fixed", at: l.at, anchor: b.anchor, raw };
  };
  return new Map([...now].map(([path, lines]) => [path, mapped(lines, (l, k) => back(path, l, lines[k - 1]))]));
}
