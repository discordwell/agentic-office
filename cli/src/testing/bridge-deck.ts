// A deck a session is given to make another from: seven slides on the mending of a footbridge, with a person, dates,
// prices, a contact line, notes, a picture, a chart and a table that are its own; and the words of a deck on a school's reading
// room that takes the place of each.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GSlide } from "@agentic-office/bench/generator/pptx";
import { contentOf, titleOf } from "./small-deck.ts";

export const CREDIT = "Ilka Dormund, Brackwold parish council, 12 June 2027";
export const CONTACT = "Ilka Dormund, clerk@brackwold.example, 01632 960 114";
export const PIER = "The north pier at low water";
export const NOTE = "Hand the photographs of the pier round before you go on";

const points = (title: string, lines: readonly string[], notes: readonly string[] = []): GSlide => ({
  layout: "Title and Content",
  pieces: [titleOf(title), contentOf(lines)],
  ...(notes.length > 0 ? { notes } : {}),
});

/** That deck's bytes, `more` slides of points after its own. */
export function bridgeDeck(more = 0): Uint8Array {
  return writePptx({
    title: "The Brackwold footbridge",
    theme: {
      name: "Office",
      colors: {
        ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
        ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
        ...{ hlink: "0563C1", folHlink: "954F72" },
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    charts: [{ title: "Crossings", categories: ["Spring", "Autumn"], series: [{ name: "Walkers", values: [612, 844] }] }],
    media: [{ w: 60, h: 40, bands: ["7FA3B5"], disc: "2E5266" }],
    slides: [
      points("The Brackwold footbridge", [CREDIT]),
      {
        ...points("It carries more feet each year", ["Some 844 people cross it on a market day", "The north pier has sunk by 35 mm"], [NOTE]),
        pieces: [
          titleOf("It carries more feet each year"),
          contentOf(["Some 844 people cross it on a market day", "The north pier has sunk by 35 mm"]),
          { kind: "picture", name: "Pier", alt: PIER, box: box(8, 4, 3, 2), media: 0 },
        ],
      },
      points("Three ways to mend it", ["Prop the north pier for £18,000", "Lay a new deck for £62,000", "Build a new span for £140,000"]),
      { layout: "Title Only", pieces: [titleOf("Crossings by season"), { kind: "chart", name: "Crossings", box: box(1, 2, 8, 4), chart: 0 }] },
      points("What the parish decides", ["Ilka Dormund asks for the new span", "Work starts in September 2027"]),
      points("Questions", [CONTACT]),
      {
        layout: "Title Only",
        pieces: [
          titleOf("What each way costs"),
          { kind: "table", name: "Costs", box: box(1, 2, 9, 2), rows: [["Way", "Cost", "Weeks"], ["Props", "£18,000", "3"], ["New deck", "£62,000", "9"], ["New span", "£140,000", "21"]] },
        ],
      },
      ...Array.from({ length: more }, (_, i) => points(`Survey ${i + 1} of the pier`, [`Reading ${i + 1} was ${20 + i} mm lower than the last`])),
    ],
  });
}

/** What each of its lines becomes in the deck on the reading room; the word "Questions" serves both. */
export const READING_ROOM: Readonly<Record<string, string>> = {
  "The Brackwold footbridge": "A reading room for Alder Road School",
  [CREDIT]: "Bettina Roske, head of the lower school, 3 February 2029",
  "It carries more feet each year": "Pupils borrow twice what they did",
  "Some 844 people cross it on a market day": "Each child took home 17 books last term",
  "The north pier has sunk by 35 mm": "Shelves stand in the corridor by the hall",
  [NOTE]: "Ask who has seen the shelves in the corridor",
  [PIER]: "Shelves along the corridor by the hall",
  "Three ways to mend it": "Where it could go",
  "Prop the north pier for £18,000": "The old music store, painted for £4,300",
  "Lay a new deck for £62,000": "Half of the dining hall behind a glass wall",
  "Build a new span for £140,000": "A cabin in the yard, rented by the month",
  "Crossings by season": "Loans by term",
  "What the parish decides": "What the governors decide",
  "Ilka Dormund asks for the new span": "Bettina Roske asks for the music store",
  "Work starts in September 2027": "Painting takes the Easter holiday of 2029",
  "What each way costs": "What each room costs",
  ...{ Props: "Music store", "£18,000": "£4,300", "New deck": "Glass wall", "£62,000": "£9,750", "New span": "Cabin", "£140,000": "£6,120 a year" },
  [CONTACT]: "Bettina Roske, office@alder-road.example, 01632 960 277",
};

/** The same deck in German: each line, no name, date or figure changed. */
export const GERMAN: Readonly<Record<string, string>> = {
  "The Brackwold footbridge": "Die Fußgängerbrücke von Brackwold",
  [CREDIT]: "Ilka Dormund, Gemeinderat von Brackwold, 12. Juni 2027",
  "It carries more feet each year": "Jedes Jahr gehen mehr Menschen darüber",
  "Some 844 people cross it on a market day": "An Markttagen gehen 844 Menschen darüber",
  "The north pier has sunk by 35 mm": "Der Nordpfeiler ist um 35 mm gesunken",
  "Three ways to mend it": "Drei Wege der Reparatur",
  "Prop the north pier for £18,000": "Den Nordpfeiler stützen für £18,000",
  "Lay a new deck for £62,000": "Einen neuen Belag legen für £62,000",
  "Build a new span for £140,000": "Einen neuen Bogen bauen für £140,000",
  "Crossings by season": "Übergänge nach Jahreszeit",
  "What each way costs": "Was jeder Weg kostet",
  ...{ Props: "Stützen", "New deck": "Neuer Belag", "New span": "Neuer Bogen" },
  "What the parish decides": "Was die Gemeinde entscheidet",
  "Ilka Dormund asks for the new span": "Ilka Dormund bittet um den neuen Bogen",
  "Work starts in September 2027": "Die Arbeit beginnt im September 2027",
};

/** Every line of the deck's folder that says a key of `words` says its value from now on. */
export function reworded(file: string, words: Readonly<Record<string, string>>): void {
  const folder = `${file}.ao`;
  const files = [join(folder, "deck.md"), ...readdirSync(join(folder, "slides")).map((f) => join(folder, "slides", f))];
  for (const path of files) {
    const was = readFileSync(path, "utf8");
    const is = Object.entries(words).reduce((text, [from, to]) => text.split(from).join(to), was);
    if (is !== was) writeFileSync(path, is);
  }
}
