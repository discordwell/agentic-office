// What a tracked save wrote that Word keeps no revision of, such as a tick or a link's address: `reject` leaves it as
// written, so a note says it. A link that a rejection brings back whole, as one whose words were struck, needs none.
import type { ChangeLine } from "@agentic-office/contracts/folder";
import { attr, linkCodeTarget, textContent, type Named } from "@agentic-office/service/core";
import { untrackedIn } from "@agentic-office/service/folder";
import type { AnchorId } from "@agentic-office/types";
import type { Laid, Layout } from "./layout.ts";
import { idAt, idsIn, storiesOf, up } from "./revisions.ts";
import { sentence } from "./said.ts";
import type { Note } from "./types.ts";

const ADDS: ReadonlySet<string> = new Set(["w:ins", "w:moveTo"]);

/** The words in an element that show a link, each with where it leads, but those of the insertions `without`. */
function linkedWords(n: Named, el: number, without: (id: string) => boolean): string {
  const out: { to: string; words: string }[] = [];
  const fields: { code: string; shows: boolean }[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el + 1; i < last; i++) {
    const name = n.name[i];
    const mark = name === "w:fldChar" ? attr(n, i, "w", "fldCharType") : undefined;
    const field = fields.at(-1);
    if (mark === "begin") fields.push({ code: "", shows: false });
    else if (mark === "separate" && field !== undefined) field.shows = true;
    else if (mark === "end") fields.pop();
    if (field !== undefined && (name === "w:instrText" || name === "w:delInstrText")) field.code += textContent(n.t, i);
    if (name !== "w:t" && name !== "w:delText") continue;
    const round = up(n, i);
    if (round.some((at) => ADDS.has(n.name[at] ?? "") && without(idAt(n, at)))) continue;
    const link = round.find((at) => n.name[at] === "w:hyperlink" || n.name[at] === "w:fldSimple");
    const to =
      link === undefined
        ? linkCodeTarget(fields.findLast((f) => f.shows)?.code ?? "")
        : n.name[link] === "w:hyperlink"
          ? `${attr(n, link, "r", "id") ?? ""}#${attr(n, link, "w", "anchor") ?? ""}`
          : linkCodeTarget(attr(n, link, "w", "instr") ?? "");
    if (to === null) continue;
    const before = out.at(-1);
    if (before?.to === to) before.words += textContent(n.t, i);
    else out.push({ to, words: textContent(n.t, i) });
  }
  return JSON.stringify(out);
}

/** The untracked part of each line's change, on the line of the file given back that it is about. */
export function untrackedNotes(
  said: readonly ChangeLine[],
  before: Layout,
  after: Layout,
  lineNow: (anchor: AnchorId) => Laid | undefined,
): Note[] {
  const [old, now] = [storiesOf(before.doc), storiesOf(after.doc)];
  const had = new Set([...old.values()].flatMap(idsIn));
  const linksStand = (was: Laid | undefined, l: Laid | undefined): boolean => {
    const [b, n] = [was && old.get(was.scope), l && now.get(l.scope)];
    if (was === undefined || l === undefined || b === undefined || n === undefined || was.el < 0 || l.el < 0) return false;
    return linkedWords(b, was.el, () => false) === linkedWords(n, l.el, (id) => !had.has(id));
  };
  return said.flatMap((c): Note[] => {
    const part = c.k === "op" ? untrackedIn(c.words) : null;
    if (c.k !== "op" || part === null) return [];
    const line = c.anchor === null ? undefined : lineNow(c.anchor);
    if (part.what === "a link" && linksStand(c.anchor === null ? undefined : before.lineOf(c.anchor), line)) return [];
    const told = `Word tracks no change of ${part.what}, so \`reject\` leaves this as it is now: ${part.words}`;
    return [{ code: "not_tracked", line: line?.line ?? null, said: sentence(told) }];
  });
}
