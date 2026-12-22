// A Word file as it is now against the file as it was: what is gone from it, what it says of itself that is not so any
// more, looks lost, and, with none to go by, what is wrong in itself.
import type { OpenDocument } from "@agentic-office/contracts";
import { pairedPlaces, unseenPlaces, untrueIn } from "../stale/index.ts";
import { apartFindings } from "./word-cells-apart.ts";
import { chartFindings } from "./charts-drawn.ts";
import { fontFindings } from "./word-fonts.ts";
import { lookFindings } from "./word-looks.ts";
import { rebuiltFindings } from "./word-rebuilt.ts";
import { openFindings, packageFaults } from "./opens.ts";
import { wordStops } from "./word-opens.ts";
import { wordReadPlaces } from "./word-places.ts";
import { pairedParas, wordRead } from "./word-read.ts";
import { referenceFindings } from "./word-refs.ts";
import { withoutFilled, wordHolding } from "./word-things.ts";
import { mostGone, unrecorded } from "./word-kept.ts";
import { untrueFindings, goneFrom, goneSaid, type Finding } from "./things.ts";

/** What a file with no old one says that is not so, by itself: words that say openly that something is not known yet are no fault of it. */
export function wordUntrueAlone(doc: OpenDocument, today: string): Finding[] {
  return untrueFindings(untrueIn({ before: [], after: wordReadPlaces(wordRead(doc)) }, () => [], today).filter((u) => u.rank < 3));
}

/** What the change left untrue in words it did not touch. `today`: YYYY-MM-DD, which a day the file calls the last is weighed against. */
export function wordUntrue(old: OpenDocument, doc: OpenDocument, today: string): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const before = wordReadPlaces(was);
  const after = pairedPlaces(before, wordReadPlaces(now));
  const had = new Set(unseenPlaces(was.doc).map((p) => p.text));
  const unseen = () => unseenPlaces(now.doc).filter((p) => had.has(p.text));
  return untrueFindings(untrueIn({ before, after }, unseen, today));
}

/** `joined`: `old` is one of several that `doc` was joined from. */
export function wordChange(old: OpenDocument, doc: OpenDocument, joined = false): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const pairs = pairedParas(was, now);
  const holds = wordHolding(now, { was, pairs });
  // One of several documents gives the joined one its look.
  const rebuilt = joined ? [] : rebuiltFindings(was, now, pairs);
  return [
    ...wordStops(doc),
    ...openFindings("Word", packageFaults(old), packageFaults(doc)),
    ...goneSaid(goneFrom(withoutFilled(wordHolding(was, null), holds), holds), joined),
    ...chartFindings(old, doc),
    ...referenceFindings(was, now),
    ...fontFindings(was, now),
    ...rebuilt,
    ...lookFindings(was, now, pairs, rebuilt.length > 0),
    ...apartFindings(was, now, pairs),
    ...unrecorded(was, now),
    ...mostGone(was, now, pairs),
  ];
}

/** A Word file with no old one to go by. */
export function wordAlone(doc: OpenDocument): Finding[] {
  const now = wordRead(doc);
  return [...wordStops(doc), ...openFindings("Word", null, packageFaults(doc)), ...referenceFindings(null, now), ...fontFindings(null, now)];
}
