// A change of a Word file's language as its receipt says it: the languages taken off styles and runs, and those left
// marked in another language, whose words Word goes on checking in it, so "set to English" is never said of a file
// Word will still flag.
import type { MarkCount, ReceiptNote, Remarked } from "../receipt-notes.ts";
import { andList } from "../pdf-view/words.ts";
import { plural } from "../view/lines.ts";

/** "2 styles and 1 run". */
const onWhat = (m: MarkCount): string =>
  andList([
    ...(m.styles > 0 ? [plural(m.styles, "style")] : []),
    ...(m.runs > 0 ? [plural(m.runs, "run")] : []),
  ]);

/** "de-DE taken off 2 styles and fr-FR off 7 runs". */
const offText = (off: readonly MarkCount[]): string =>
  andList(off.map((m, k) => `${m.tag} ${k === 0 ? "taken off" : "off"} ${onWhat(m)}`));

/** "fr-FR stays on 7 runs", "de-DE stays on 2 styles and fr-FR on 7 runs". */
const leftText = (left: readonly MarkCount[]): string =>
  andList(left.map((m, k) => `${m.tag} ${k === 0 ? "stays on" : "on"} ${onWhat(m)}`));

/** "the default, 2 styles, 3 runs and 3 paragraph marks that named de-DE now name en-GB". */
const remarkedText = (r: Remarked, from: string, language: string): string =>
  `${andList([
    "the default",
    ...(r.styles > 0 ? [plural(r.styles, "style")] : []),
    ...(r.runs > 0 ? [plural(r.runs, "run")] : []),
    ...(r.marks > 0 ? [plural(r.marks, "paragraph mark")] : []),
  ])} that named ${from} now name ${language}`;

export function languagesText(n: Extract<ReceiptNote, { note: "languages_marked" }>): string {
  const language = n.language === "" ? "the document's language" : n.language;
  const parts: string[] = [];
  if (n.remarked !== undefined) parts.push(remarkedText(n.remarked, n.from ?? "", language));
  if (n.off.length > 0)
    parts.push(
      n.left.length === 0
        ? `${offText(n.off)}: every word now follows ${language}`
        : offText(n.off),
    );
  const [only] = n.left;
  if (only !== undefined) {
    const which = n.left.length === 1 ? only.tag : "those languages";
    const named = n.left.length === 1 ? only.tag : "them";
    parts.push(
      `${leftText(n.left)}, whose words Word checks in ${which}, not ${language}: to set them to ${language}, take ${named} out of "also marked"`,
    );
  }
  if (n.untracked === true)
    parts.push(
      "Word tracks no change of a style's or the document's language, so those were set directly",
    );
  return `note: ${parts.join("; ")}`;
}
