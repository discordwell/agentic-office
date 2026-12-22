// The pages of a PDF left empty in their lower part because a picture went to the next one, in one line.
import { holesIn, some, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type PdfLook } from "./parts.ts";

const percent = (share: number): string => `${Math.round(share * 20) * 5} %`;

export const holesLeft = (at: PdfLook): Finding[] =>
  fresh(at, ({ model }) => {
    const holes = holesIn(model);
    const [first] = holes;
    if (first === undefined) return [];
    const one = holes.length === 1;
    const pages = holes.map((h) => `page ${h.page + 1}`);
    return [
      {
        key: `holes ${holes.map((h) => model.pages[h.page]?.lines.map((l) => l.text).join(" ").slice(0, 200) ?? "").join("|")}`,
        at: one ? (pages[0] ?? "the file") : "the file",
        seen: one
          ? `the lower ${percent(first.share)} of the page is empty, as the picture at the head of page ${first.page + 2} did not fit under its text`
          : `${holes.length} pages (${some(pages)}) are empty in their lower part, ${pages[0] ?? ""} by ${percent(first.share)}, as the picture at the head of the next one did not fit under their text`,
        fix: `Let the text that comes after ${one ? "the picture" : "each picture"} run on before it, where the picture is named by its number`,
        rank: 3,
      },
    ];
  });
