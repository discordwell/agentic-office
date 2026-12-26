// Notes that a script put beside a PDF's page and not on it, at a place reckoned for a page of another size: nobody who
// reads the page sees their sign, and only a viewer's list of comments holds their words.
import type { NoteModel } from "@agentic-office/contracts";
import { cut, pageName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { fresh, type PdfLook } from "./parts.ts";

/** Kinds that show nothing by themselves, or go with a page's own words. */
const QUIET: ReadonlySet<NoteModel["kind"]> = new Set(["link", "other"]);

function offPage({ model }: PdfRead): Finding[] {
  return model.pages.flatMap((page): Finding[] => {
    const [left, bottom, right, top] = page.boxes.crop;
    const [across, down] = page.rotate % 180 === 0 ? [right - left, top - bottom] : [top - bottom, right - left];
    const off = model.notes.filter(({ page: key, hidden, kind, replyTo, rect: r }) =>
      key === page.key && !hidden && !QUIET.has(kind) && replyTo === null && (r.x0 >= across || r.x1 <= 0 || r.top >= down || r.bottom <= 0));
    if (off.length === 0) return [];
    const one = off.length === 1;
    const words = off.map((n) => (n.text ?? "").trim()).filter((t) => t !== "");
    return [
      {
        key: `notes off ${pageName(model, page)} ${words.join("|")}`,
        at: pageName(model, page),
        seen: `${one ? "a note" : `${off.length} notes`}${words.length === 0 ? "" : ` (${some(words.map((w) => `"${cut(w, 40)}"`))})`} ${one ? "stands" : "stand"} outside the page, which is ${Math.round(right - left)} by ${Math.round(top - bottom)} pt: nobody who looks at the page sees ${one ? "it" : "them"}`,
        fix: `Set ${one ? "its place" : "their places"} (/Rect) inside the page's own box, in the margin beside what ${one ? "it speaks" : "they speak"} of`,
        rank: 1,
      },
    ];
  });
}

export const notesOff = (at: PdfLook): Finding[] => fresh(at, offPage);
