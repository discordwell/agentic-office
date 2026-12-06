// deck.read as the model reads it: the header first and an END line last, which says complete or gives the next call.
// P-A prints each slide as a tree; the plain control as its text and a flat shape list. The value is the same in every
// arm; the switches choose what prints.
import type { CallRenderer } from "@agentic-office/tools";
import type { DeckProjection, DeckViewSwitches } from "../deck/projection.ts";
import { slideCount } from "./flags.ts";
import { headerLines } from "./header.ts";
import { paSlideLines } from "./pa.ts";
import { plainSlideLines } from "./plain.ts";

export function endLine(p: DeckProjection, r: CallRenderer): string {
  const f = p.footer;
  const d = `draft ${p.header.draft}`;
  if (f.of === 0) return `END read · complete · ${p.lines.length} slide lines · ${d}`;
  if (f.complete) return `END read · complete · ${f.shown} of ${f.of} slides · ${d}`;
  const next = f.next === null ? "" : ` · next: ${r.call("deck.read", { ...f.next })}`;
  return `END read · ${f.shown} of ${f.of} slides · more: yes${next} · ${d}`;
}

// The builder sizes each read to the budget by rendering it; this cut is the backstop. It drops whole lines before the
// END line and says so, so a cut result never reads as complete.
export function fitToBudget(lines: readonly string[], budgetChars: number): string {
  const text = lines.join("\n");
  if (text.length <= budgetChars) return text;
  const body = lines.slice(0, -1);
  const end = (lines.at(-1) ?? "").replace(
    /^END (\w+) · (?:complete · )?/u,
    "END $1 · not complete · ",
  );
  const tail = (dropped: number): string[] => [`${dropped} lines left out to fit this result`, end];
  let keep = body.length;
  const size = (k: number): number =>
    [...body.slice(0, k), ...tail(body.length - k)].join("\n").length;
  while (keep > 1 && size(keep) > budgetChars) keep--;
  return [...body.slice(0, keep), ...tail(body.length - keep)].join("\n");
}

export function renderDeckProjection(
  p: DeckProjection,
  arm: DeckViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  const total = slideCount(p.header);
  const slides = p.slides.flatMap((s) =>
    arm.view === "plain"
      ? plainSlideLines(s, arm, total, p.header.draft)
      : paSlideLines(s, arm, p.header.places),
  );
  return fitToBudget([...headerLines(p, arm, r), ...slides, endLine(p, r)], budgetChars);
}
