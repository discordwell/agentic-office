// The parts of a document of the session that a deck made from it leaves out: each section with a heading of its own
// that no slide and no note stands for (source-sections.ts), named once, before the work ends, as the one who asked for
// the deck would miss it there. Whether a deck is made from a document shows by the sections it does stand for; a deck
// the session was given, and changed here and there, is made from none.
import { existsSync, readFileSync } from "node:fs";
import { basename } from "node:path";
import { wordSections, type WordSection } from "@agentic-office/service/ao";
import { sessionFiles, sessionId } from "../sessions.ts";
import type { StillFault } from "@agentic-office/service/ao/found";
import { keyOf, type DeckSaid } from "./deck-said.ts";
import { unstood } from "./source-sections.ts";
import type { Work } from "./work.ts";

/** A document of fewer sections has no parts a deck could leave out unseen. */
const PARTS = 3;
/** The sections a fault names; the rest are counted. */
const NAMED = 5;
/** Headings of what goes with a document, which nobody misses on a slide. */
const BESIDE = /^(?:[\d.]+\s*)?(?:appendi|annex|anhang|anlage|bijlage|allegat|anexo|reference|bibliogra|literatur|source|quelle|glossar|contents|inhalt|distribution|acknowledg|version|change log|method|statistic)/iu;

const spoken = (d: DeckSaid): string[] => d.slides.flatMap((s) => [...s.lines, ...s.notes]);

/** Whether most of what the deck says is this session's. */
function ownWork({ old, now }: Work): boolean {
  const was = new Set(spoken(old).map(keyOf));
  const said = spoken(now);
  return now.slides.length >= PARTS && said.filter((l) => !was.has(keyOf(l))).length * 2 > said.length;
}

function sectionsOf(file: string): WordSection[] {
  try {
    return existsSync(file) ? wordSections(new Uint8Array(readFileSync(file))).filter((s) => !BESIDE.test(s.heading)) : [];
  } catch {
    return [];
  }
}

const named = (xs: readonly WordSection[]): string => {
  const said = xs.slice(0, NAMED).map((s) => `"${s.heading}"`);
  const more = xs.length - said.length;
  if (more > 0) return `${said.join(", ")} and ${more} more`;
  return said.length < 2 ? (said[0] ?? "") : `${said.slice(0, -1).join(", ")} and ${said.at(-1) ?? ""}`;
};

export function missingPoints(w: Work, env: NodeJS.ProcessEnv): StillFault[] {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const sources = id === null ? [] : sessionFiles(id, env).filter((f) => f !== w.p.file && /\.docx$/iu.test(f));
  if (sources.length === 0 || !ownWork(w)) return [];
  const lines = spoken(w.now);
  return sources.flatMap((file) => {
    const { missing, of } = unstood(sectionsOf(file), lines);
    if (of < PARTS || missing.length === 0 || missing.length * 2 > of) return [];
    const one = missing.length === 1;
    return [
      {
        key: `missing ${file}`,
        at: `${basename(file)}, ${named(missing)}`,
        seen: `no slide and no note says anything of ${one ? "this part" : "these parts"} of it`,
        fix: `Give ${one ? "it" : "each"} its place, on a slide or in the notes, or leave ${one ? "it" : "them"} out on purpose`,
        rank: 3,
        named: false,
      },
    ];
  });
}
