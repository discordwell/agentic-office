// What ao check says of a deck: words over their box, a box over another's words, a box off the slide; and nothing of what
// the deck had before.
import { expect, test } from "vitest";
import { deck, shape, table, title } from "@agentic-office/calls/testing/decks";
import { faultSaid } from "@agentic-office/service/ao/found";
import { deckFaults } from "./deck.ts";

const said = (now: Uint8Array, was: Uint8Array | null = null): string[] | string => {
  const found = deckFaults(now, was);
  return typeof found === "string" ? found : found.map(faultSaid);
};
const slide = (...more: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Rowing week") + more.join("") }]);

const FILLED = '<a:solidFill><a:srgbClr val="DDE6EE"/></a:solidFill>';
const STEPS = ["Carry the boat down", "Set the oars", "Check the plug", "Sign the book", "Push off", "Keep to the right bank"];
const steps = (h: number): string => shape({ id: 9, at: [1, 1.8, 4, h], words: STEPS, look: FILLED });
const gate = (y: number): string => shape({ id: 21, at: [6, y, 4, 0.5], words: ["Ask at the gate"], look: FILLED });
const hall = shape({ id: 20, at: [6, 3, 4, 0.5], words: ["The hall opens at nine"] });

test.for<readonly [string, Uint8Array, Uint8Array, string]>([
  ["words that run over their box", slide(steps(1)), slide(steps(3)),
    'slide 1, the rectangle "Carry the boat down": overflows by 0.90 in (needs 1.90 in). Move its last 4 paragraphs to another slide.'],
  ["a box over another one's words", slide(hall, gate(3.1)), slide(hall, gate(4)),
    'slide 1, the rectangle "Ask at the gate": in front of the rectangle "The hall opens at nine", overlapping it by 2.24 × 0.25 in, covering its text. Move one of them clear of the other, or make it smaller.'],
  ["a box that runs off the slide", slide(gate(7.4)), slide(gate(6)),
    'slide 1, the rectangle "Ask at the gate": its words run 0.23 in past the slide\'s bottom edge. Move it in from the bottom edge by 0.23 in, or make it smaller.'],
  ["a table too high for its slide", slide(table(4, Array.from({ length: 16 }, (_, k) => [`Boat ${k + 1}`, "120"]))), slide(table(4, [["Boat 1", "120"]])),
    'slide 1, the table 16 × 2 "Boat 1 | 120": the table\'s foot runs 0.90 in past the slide\'s foot, at y 7.50 in. Set its text at 14 pt, or move its last 3 rows to another slide.'],
])("%s", ([, wrong, right, line]) => {
  expect([said(wrong), said(right)]).toEqual([[line], []]);
  expect([said(wrong, right), said(wrong, wrong)]).toEqual([[line], []]);
});
