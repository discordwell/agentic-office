// A copy of a Word file that its name calls clean and that still holds tracked changes: whoever gets it reads the words
// that were struck out, and by whom.
import { plural } from "@agentic-office/contracts/view";
import { reviewCount, type FileNames } from "@agentic-office/service/ao";
import { listed, type Finding } from "@agentic-office/service/ao/check";

/** "Lease - clean.docx", "clean_lease v2.docx", "Lease (clean copy).docx"; not "Cleaning.docx". */
const CLEAN = /(?<![\p{L}\p{N}])clean(?![\p{L}\p{N}])/iu;

export function calledClean(now: Uint8Array, names: FileNames | undefined): Finding[] {
  // A file whose old name has the word may be of clean air.
  if (names === undefined || names.was === "" || !CLEAN.test(names.now) || CLEAN.test(names.was)) return [];
  const count = reviewCount(now);
  if (count === null) return [];
  const kinds = [["insertion", count.insertions], ["deletion", count.deletions], ["move", count.moves], ["format change", count.formats]] as const;
  const held = kinds.flatMap(([kind, n]) => (n === 0 ? [] : [plural(n, kind)]));
  if (held.length === 0) return [];
  return [
    {
      key: "called clean",
      at: "the file",
      seen: `its name calls it clean, and it still holds tracked changes (${listed(held)}), which whoever gets it can read, the words struck out too`,
      fix: 'Accept or reject them in this copy (ao open, then "accept" or "reject" for "pending" on each ↳ line), or take "clean" out of its name',
      rank: 1,
    },
  ];
}
