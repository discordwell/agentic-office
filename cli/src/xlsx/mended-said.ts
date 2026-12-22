// What a save put right in the file beside its own lines: the parts an earlier ao left as Excel repairs them or does not
// read them, each in one line of the receipt with the sheet it is of.
import { relationshipsOf } from "@agentic-office/service/core";
import { mends } from "@agentic-office/service/core/sheet-write";
import type { WorkbookLayout } from "./layout.ts";

type Book = Pick<WorkbookLayout, "doc" | "model">;

const broken = ({ doc, model }: Book): string[] => mends(doc, model.sheets.flatMap((s) => s.part ?? [])).map((e) => e.part);

export function mendedSaid(was: Book, now: Book): string[] {
  const still = new Set(broken(now));
  return broken(was)
    .filter((part) => !still.has(part))
    .map((part) => {
      const sheet = was.model.sheets.find((s) => s.part === part);
      if (sheet !== undefined)
        return `Put right in the file: "${sheet.name}" held two lists of its tables, as an earlier version of ao left it, and Excel repairs such a file when it opens it; its tables stand in one list now.`;
      const of = was.model.sheets.filter((s) => s.part !== null && relationshipsOf(was.doc, s.part).some((r) => r.part === part));
      return `Put right in the file: the part that draws the notes of ${of.map((s) => `"${s.name}"`).join(", ") || "a sheet"} used names it did not declare, as an earlier version of ao left it, and Excel cannot read such a part; it declares them now.`;
    });
}
