// A Word file as it is now against the file as it was: what is gone from it, what it says of itself that is not so any
// more, looks lost, and, with none to go by, what is wrong in itself.
import type { OpenDocument } from "@agentic-office/contracts";
import { pairedPlaces, unseenPlaces, untrueIn } from "../stale/index.ts";
import { fontFindings } from "./word-fonts.ts";
import { lookFindings } from "./word-looks.ts";
import { openFindings, packageFaults } from "./opens.ts";
import { wordReadPlaces } from "./word-places.ts";
import { pairedParas, wordRead, type WordRead } from "./word-read.ts";
import { referenceFindings } from "./word-refs.ts";
import { withoutFilled, wordHolding } from "./word-things.ts";
import { mostGone, unrecorded } from "./word-kept.ts";
import { asFinding, goneFrom, goneSaid, type Finding } from "./things.ts";

/** What the change left untrue in words it did not touch. */
function untrueNow(was: WordRead, now: WordRead, today: string): Finding[] {
  const before = wordReadPlaces(was);
  const after = pairedPlaces(before, wordReadPlaces(now));
  const had = new Set(unseenPlaces(was.doc).map((p) => p.text));
  const unseen = () => unseenPlaces(now.doc).filter((p) => had.has(p.text));
  return untrueIn({ before, after }, unseen, today).map(asFinding);
}

/** `today`: YYYY-MM-DD, which a day the file calls the last is weighed against. */
export function wordChange(old: OpenDocument, doc: OpenDocument, today: string): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const pairs = pairedParas(was, now);
  const holds = wordHolding(now, pairs);
  return [
    ...openFindings("Word", packageFaults(old), packageFaults(doc)),
    ...goneSaid(goneFrom(withoutFilled(wordHolding(was, null), holds), holds)),
    ...referenceFindings(was, now),
    ...fontFindings(was, now),
    ...lookFindings(was, now, pairs),
    ...untrueNow(was, now, today),
    ...unrecorded(was, now, pairs),
    ...mostGone(was, now, pairs),
  ];
}

/** A Word file with no old one to go by. */
export function wordAlone(doc: OpenDocument): Finding[] {
  const now = wordRead(doc);
  return [...openFindings("Word", null, packageFaults(doc)), ...referenceFindings(null, now), ...fontFindings(null, now)];
}
