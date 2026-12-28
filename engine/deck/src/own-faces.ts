// deck.md's line of the deck's own typefaces, those most of its slides or a kind of its pieces have though the theme's
// fonts are others: said once for the deck, where no piece in one of them has a ⚑ (core/pieces/house-faces.ts).
import {
  houseFaces,
  themeFaces,
  type FaceKind,
  type HouseFace,
} from "@agentic-office/service/core/pieces";
import type { DeckModel } from "@agentic-office/service/core/pml";

const KINDS: Readonly<Record<FaceKind["role"], string>> = {
  title: "titles",
  "cover.title": "titles",
  subtitle: "subtitles",
  body: "body text",
  "table.header": "tables",
  "table.body": "tables",
  text: "text boxes",
  notes: "notes",
};

const listed = (words: readonly string[]): string =>
  words.length < 2 ? (words[0] ?? "") : `${words.slice(0, -1).join(", ")} and ${words.at(-1) ?? ""}`;

/** `titles, body text and text boxes of 12 and 16 pt`; a face no kind has throughout is on most slides. */
function where(kinds: readonly FaceKind[]): string {
  const sizes = [...new Set(kinds.flatMap((k) => k.sizePt ?? []))].sort((a, b) => a - b);
  const names = new Set(kinds.map((k) => KINDS[k.role]));
  if (names.size === 0) return "on most slides";
  const boxes = sizes.length === 0 ? KINDS.text : `${KINDS.text} of ${listed(sizes.map(String))} pt`;
  return `in ${listed([...names].map((n) => (n === KINDS.text ? boxes : n)))}`;
}

/** The theme's fonts by name, each once: `Cambria and Calibri`. */
function themeFonts(deck: DeckModel): string {
  const names = deck.masters.flatMap((m) => [m.theme.fonts.major.latin, m.theme.fonts.minor.latin]);
  return listed([...new Set(names.flatMap((n) => n ?? []))]);
}

export function facesLine(deck: DeckModel): string[] {
  const theme = themeFaces(deck);
  const own: readonly HouseFace[] = houseFaces(deck).faces.filter((f) => !theme.has(f.face.toLowerCase()));
  if (own.length === 0) return [];
  const said = own.map((f) => `${f.face} ${where(f.kinds)}`).join("; ");
  return [`The deck's own typefaces: ${said}. The theme's fonts are ${themeFonts(deck)}.`];
}
