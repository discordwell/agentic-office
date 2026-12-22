// A Word file as it is now against the file as it was: what is gone from it, what it says of itself that is not so any
// more, looks lost, and, with none to go by, what is wrong in itself.
import type { OpenDocument } from "@agentic-office/contracts";
import { fontFindings } from "./word-fonts.ts";
import { lookFindings } from "./word-looks.ts";
import { openFindings, packageFaults } from "./opens.ts";
import { pairedParas, wordRead } from "./word-read.ts";
import { referenceFindings } from "./word-refs.ts";
import { withoutFilled, wordHolding } from "./word-things.ts";
import { mostGone, unrecorded } from "./word-kept.ts";
import { goneFrom, goneSaid, type Finding } from "./things.ts";

export function wordChange(old: OpenDocument, doc: OpenDocument): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const pairs = pairedParas(was, now);
  const holds = wordHolding(now, pairs);
  return [
    ...openFindings("Word", packageFaults(old), packageFaults(doc)),
    ...goneSaid(goneFrom(withoutFilled(wordHolding(was, null), holds), holds)),
    ...referenceFindings(was, now),
    ...fontFindings(was, now),
    ...lookFindings(was, now, pairs),
    ...unrecorded(was, now, pairs),
    ...mostGone(was, now, pairs),
  ];
}

/** A Word file with no old one to go by. */
export function wordAlone(doc: OpenDocument): Finding[] {
  const now = wordRead(doc);
  return [...openFindings("Word", null, packageFaults(doc)), ...referenceFindings(null, now), ...fontFindings(null, now)];
}
