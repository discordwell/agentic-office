// The page numbers of a file ao new made (new.ts): once a save leaves it more than one page and no line of
// header-footer.md is a footer's or holds a page number, its pages are numbered at the foot, as 2 / 5, which reads the
// same in every language. Cut back to one page, it has none again. A footer or a page number the agent writes is the
// agent's, and takes the place of ao's in the same save; so is the choice of none, once the agent takes ao's line out.
// The pages are those of the layout a save goes by (laid-pages.ts); with none, nothing is numbered. ao undo's record of
// the save ends at the version this turn writes.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import type { CallId, VersionId } from "@agentic-office/types";
import { folderText } from "@agentic-office/host/page-marks";
import { openTurn } from "@agentic-office/host/session";
import { keepNewFoot, readHost, readNewFoot, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import { laidPages, laysOutAs } from "./laid-pages.ts";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";
import type { Files } from "./new-paper.ts";

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

const FILE = "header-footer.md";
const LOOK = "footer · centered";
/** The start of the first section's footer line as the folder shows it: its anchor, and its placement. */
const HEAD = String.raw`^(\{[0-9a-z]{6}\} )\[(sections? 1(?:, \d+)*) · `;
/** ao's own line. */
const OURS = new RegExp(
  `${HEAD}${LOOK}\\] ⟦field PAGE(?:: "\\d+")?⟧ / ⟦field NUMPAGES(?:: "\\d+")?⟧$`,
  "u",
);
/** A footer's line with no words, as ao's is once the file is one page again. */
const BLANK = new RegExp(`${HEAD}footer[^\\]]*\\] ?$`, "u");
/** A footer's line the agent typed for the first section, with no anchor. */
const TYPED = /^\[sections? 1(?:, \d+)* · footer(?=[ \]])/u;
const FOOTER = /^(?:\{[0-9a-z]{6}\} )?\[sections? [\d, ]+ · [^\]]*footer/u;

const linesOf = (text: string | undefined): string[] => (text ?? "").split("\n");
/** A line that says how the foot or the page numbers are: a footer's with words, or any with a page number. */
const says = (l: string): boolean => (FOOTER.test(l) && !BLANK.test(l)) || l.includes("⟦field PAGE");

export interface FootOfSave {
  /** header-footer.md as the save reads it, ao's line out where the agent wrote a foot beside it. */
  readonly over: Files;
  /** Whether the foot stays ao's choice. */
  readonly ours: boolean;
}

/**
 * What a save of the folder `now`, laid out as `base`, does with the foot of a file ao new made; null for another. The
 * first footer line typed beside ao's, or in its place, is that line reworded: the section has one footer.
 */
export function footOfSave(p: Paths, base: Files, now: Files): FootOfSave | null {
  if (!readNewFoot(p)) return null;
  const was = linesOf(base.get(FILE));
  const own = was.find((l) => OURS.test(l));
  const lines = linesOf(now.get(FILE));
  const theirs = lines.some((l) => l !== own && says(l));
  if (!theirs) return { over: new Map(), ours: own === undefined || lines.includes(own) };
  const held = own ?? was.find((l) => BLANK.test(l));
  if (held === undefined) return { over: new Map(), ours: false };
  const [, anchor = "", place = ""] = (OURS.exec(held) ?? BLANK.exec(held)) ?? [];
  const left = lines.filter((l) => l !== held);
  const typed = left.some((l) => l.startsWith(anchor)) ? -1 : left.findIndex((l) => TYPED.test(l));
  const text = left.map((l, i) => (i === typed ? l.replace(TYPED, `${anchor}[${place} · footer`) : l));
  return { over: new Map([[FILE, text.join("\n")]]), ours: false };
}

/** One turn that saves header-footer.md as `text`: the folder it opened on, or null when nothing was written. */
async function footTurn(p: Paths, text: string, before: VersionId): Promise<Files | null> {
  const host = readHost(p);
  if (host === null) return null;
  const t = await openTurn(p, host);
  const was = t.door.onDisk().version;
  let wrote = false;
  try {
    t.store.over(new Map([[FILE, text]]));
    const saved = await t.folder.save({ outcome: "edited" }, `ao-foot-${host.turns + 1}` as CallId);
    wrote = saved.outcome === "applied";
  } finally {
    t.store.over(null);
    const closed = await t.close([before]);
    if (closed.documents.some((d) => d.applied === "failed_checks")) wrote = false;
  }
  const now = t.door.onDisk().version;
  const undos = readUndos(p);
  if (now !== was && undos.at(-1)?.before === before)
    writeUndos(p, [...undos.slice(0, -1), { before, after: now }]);
  return wrote && now !== was ? t.base : null;
}

/**
 * After a save's own turn wrote every line: the foot of a file whose foot is ao's numbered where it has pages, and
 * emptied where it has one; the folder laid out again by `lay` where that wrote, and the receipt's line on it.
 */
export async function footPass(
  p: Paths,
  foot: FootOfSave | null,
  before: VersionId,
  lay: (since?: Files) => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid | null; readonly line: string | null }> {
  const none = { laid: null, line: null };
  if (foot === null) return none;
  if (!foot.ours) {
    keepNewFoot(p, false);
    return none;
  }
  const bytes = new Uint8Array(readFileSync(p.file));
  const drawn = await laidPages(p, bytes, env, limit);
  if (drawn === null) return none;
  const lines = linesOf(folderText(join(p.folder, FILE))).filter((l) => l !== "");
  const [own, count] = [lines.findIndex((l) => OURS.test(l)), drawn.pages.length];
  if (count > 1 === own >= 0) return none;
  const numbers = count > 1 ? `⟦field PAGE⟧ / ⟦field NUMPAGES: "${count}"⟧` : "";
  const at = own >= 0 ? own : lines.findIndex((l) => BLANK.test(l));
  const [, anchor = "", place = "section 1"] = new RegExp(HEAD, "u").exec(lines[at] ?? "") ?? [];
  const ours = `${anchor}[${place} · ${LOOK}] ${numbers}`;
  const text = at < 0 ? [...lines, ours] : lines.with(at, ours);
  const since = await footTurn(p, `${text.join("\n")}\n`, before);
  if (since === null) return none;
  laysOutAs(new Uint8Array(readFileSync(p.file)), bytes, env, drawn.by);
  const line =
    count > 1
      ? `Its ${plural(count, "page")} are numbered at the foot, as "2 / ${count}", since nothing numbered them: ${FILE} has that line, to change or take out.`
      : `It is one page now, so the page numbers ao gave its foot are out again.`;
  return { laid: await lay(since), line };
}
