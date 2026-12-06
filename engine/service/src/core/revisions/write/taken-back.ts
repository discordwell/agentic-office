// Words typed back where the turn's own pending deletion took them: the deletion is rejected and no insertion is
// written, so a line written back as it was leaves no change, as an undo of your own deletion does in Word. Only a
// deletion of text, tabs and breaks wholly the turn's own is taken back, and only when it sits in the region or at
// one of its ends and holds the very words the region writes.
import { PARAGRAPH_BREAK, type Region } from "../../ops/diff.ts";
import type { GoneSeg, Layout } from "../../ops/layout.ts";
import type { Named, Revision } from "../../wml/index.ts";
import type { XmlSplice } from "../../xml/index.ts";
import { rejectedDeletion } from "./decide.ts";

/** The splices that take back the own deletion beside region `r` whose words `r` types again, or null. */
export function takenBack(
  n: Named,
  layout: Layout,
  own: (r: Revision) => boolean,
  r: Region,
): XmlSplice[] | null {
  if (r.text === "" || r.runs !== undefined || r.text.includes(PARAGRAPH_BREAK)) return null;
  const gone = layout.segments.filter(
    (s): s is GoneSeg => s.k === "gone" && s.from >= r.from && s.from <= r.to,
  );
  for (const at of new Set(gone.map((s) => s.from))) {
    const group = gone.filter((s) => s.from === at);
    const ours = group.every(
      (s) => s.revs.length > 0 && s.revs.every((x) => x.kind === "del" && own(x)),
    );
    if (!ours || group.map((s) => s.text ?? "\u0000").join("") !== r.text) continue;
    return [...new Set(group.flatMap((s) => s.revs.map((x) => x.at)))].flatMap((el) =>
      rejectedDeletion(n, el),
    );
  }
  return null;
}
