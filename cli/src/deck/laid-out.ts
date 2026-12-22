// A deck's file laid out as its folder shows it: the projection whole, read in a turn of its own, with each piece's
// facts and ⚑ (departs.ts), those ⚑ that are the deck's own habits said once in deck.md (uneven.ts).
import { readFileSync } from "node:fs";
import type { VersionId } from "@agentic-office/files";
import type { HostRecord, Paths } from "@agentic-office/host/state";
import { aoPorts, type Ports } from "../ports.ts";
import { advisedIn, followed, saidFollowed } from "./advised.ts";
import { withDepartures } from "./departs.ts";
import { openDeckTurn, wholeProjection } from "./engine.ts";
import { faintLines, faintLooks, withFaint } from "./faint.ts";
import { overflowing, overflowingLeft, ownAtOpen } from "./faults.ts";
import { layoutOf, readBase, type DeckBase, type Layout } from "./folder.ts";
import type { OnFlag } from "./backs.ts";
import { stillUnshown } from "./deck-way.ts";
import { quietOf, type Before } from "./lone-words.ts";
import { settled } from "./uneven.ts";

/** The file laid out as it is on disk now, from the projection whole, in a turn of its own. */
export async function laidOut(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  was: Before | null = null,
  keep: readonly VersionId[] = [],
  flagged: ReadonlySet<string> = new Set(),
): Promise<Layout> {
  const t = openDeckTurn(p, host, ports);
  const version = t.door.onDisk().version;
  const x = await wholeProjection(t);
  await t.close(keep);
  const base = readBase(p);
  const before = base?.advised ?? {};
  const d = withDepartures(followed(x, before), new Uint8Array(readFileSync(p.file)), was, flagged);
  const own = ownAtOpen(p);
  const unshown = stillUnshown(was?.quiet ?? quietOf(Object.values(base?.quiet ?? {}).flat()), was, x.header.places);
  const added: OnFlag = (v, f) => d.added(v, f) || unshown(v, f);
  const s = settled(withFaint(saidFollowed(d.x, before), d.faint, own?.faint ?? null), d.signs, own, added);
  const laid = {
    ...d,
    deckLines: [...d.deckLines, ...faintLines(d.faint, own?.faint ?? null), ...s.lines],
    quiet: s.quiet,
    advised: advisedIn(s.x, before),
    ...(host.guide === undefined ? {} : { guide: host.guide }),
  };
  return {
    ...layoutOf(version, s.x, laid),
    overs: d.overs,
    sizes: d.sizes,
    paras: d.paras,
    ...(d.drawn === undefined ? {} : { drawn: d.drawn }),
    own: { signs: d.signs, habits: s.habits, faint: new Set(faintLooks(d.faint)) },
  };
}

export async function laidOutNow(
  p: Paths,
  host: HostRecord,
  env: NodeJS.ProcessEnv,
  base: DeckBase | null,
): Promise<Layout> {
  const ports = aoPorts(env);
  try {
    return await laidOut(p, host, ports, null, [], base === null ? overflowingLeft(p) : overflowing(base));
  } finally {
    await ports.close();
  }
}
