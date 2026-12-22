// The words the folder gives a departure's ⚑: what the piece has and what the deck's others like it have, as a reader
// would say it ("a "–" bullet where the deck's other text boxes have no bullet"). The typed tools name the class
// instead, which their style calls take (contracts deck-view words.ts). Several departures of one kind are said in the
// same words, with each value they have, for deck.md's line of them.
import type { DeckDeparture, PlaceClass } from "@agentic-office/contracts";
import { departureText } from "@agentic-office/contracts/deck-view";

type LookDiffers = Extract<DeckDeparture, { kind: "look_differs" }>;
type Prop = LookDiffers["diffs"][number]["prop"];
/** One property's values on the pieces said together, and its value on the others like them. */
interface Differs {
  readonly prop: Prop;
  readonly values: readonly string[];
  readonly others: string;
}

const ALIGNED: Readonly<Record<string, string>> = { left: "left-aligned", right: "right-aligned" };
const THEME_FONT = /^(?:heading|body) font$/u;
/** At most this many colours, faces or bullets are named of pieces said together. */
const NAMED = 3;

/** `A`, `A or B`, `A, B or others`. */
export function eitherOf(values: readonly string[]): string {
  const all = [...new Set(values)];
  const shown = all.length > NAMED ? [...all.slice(0, NAMED - 1), "others"] : all;
  return shown.length < 2 ? (shown[0] ?? "") : `${shown.slice(0, -1).join(", ")} or ${shown.at(-1) ?? ""}`;
}

/** Sizes as `16 pt`, or from the least to the largest, `14 to 18 pt`. */
export function sizesOf(sizes: readonly number[]): string {
  const [least, most] = [Math.min(...sizes), Math.max(...sizes)];
  return least === most ? `${least} pt` : `${least} to ${most} pt`;
}

const BULLETS: Readonly<Record<string, string>> = { "no bullet": "no bullet", numbered: "a number", "picture bullet": "a picture bullet" };
/** A character of a symbol font, which has no form of its own to print. */
const SYMBOL = /^"\p{Co}"$/u;
const bullet = (v: string): string => BULLETS[v] ?? (SYMBOL.test(v) ? "a symbol bullet" : `a ${v} bullet`);

function valueWords(prop: Prop, values: readonly string[]): string {
  if (prop === "sizePt") return sizesOf(values.map(Number));
  if (prop === "face") return `in ${eitherOf(values.map((v) => (THEME_FONT.test(v) ? `the ${v}` : v)))}`;
  if (prop === "color") return `in colour ${eitherOf(values)}`;
  if (prop === "align") return eitherOf(values.map((v) => ALIGNED[v] ?? v));
  if (prop === "bullet") return `with ${eitherOf(values.map(bullet))}`;
  return eitherOf(values);
}

const KINDS: Readonly<Record<string, string>> = {
  title: "titles",
  "cover.title": "cover titles",
  subtitle: "subtitles",
  "table.header": "other table header rows",
  "table.body": "other tables",
  text: "other text boxes",
  "body.1": "body text",
};

/** The deck's others like a piece of class `klass`: `titles`, `body text on "Comparison"`. */
function othersOf(klass: string): string {
  const at = klass.indexOf("@");
  const [role, on] = at < 0 ? [klass, ""] : [klass.slice(0, at), ` on "${klass.slice(at + 1)}"`];
  const level = /^body\.(\d+)$/u.exec(role)?.[1];
  return `${KINDS[role] ?? (level === undefined ? role : `level ${level} body text`)}${on}`;
}

/** What pieces of class `klass` have where the deck's others like them have something else. */
export function lookWords(klass: string, diffs: readonly Differs[]): string {
  const others = othersOf(klass);
  const [only] = diffs;
  if (only !== undefined && diffs.length === 1 && only.prop === "bullet") {
    const mine = eitherOf(only.values.map(bullet));
    return `${mine} where the deck's ${others} ${/\bbody text\b/u.test(others) ? "has" : "have"} ${bullet(only.others)}`;
  }
  const mine = diffs.map((d) => valueWords(d.prop, d.values)).join(", ");
  const theirs = diffs.map((d) => valueWords(d.prop, [d.others])).join(", ");
  const are = /\bbody text\b/u.test(others) ? "is" : "are";
  return `${mine}${diffs.length > 1 ? "," : ""} where the deck's ${others} ${are} ${theirs}`;
}

/** A departure's ⚑ in the folder's words. `places`: the deck's place habits, which a place's ⚑ names as the deck's. */
export function departureWords(d: DeckDeparture, places: readonly PlaceClass[]): string {
  if (d.kind === "look_differs")
    return `⚑ ${lookWords(d.klass, d.diffs.map((x) => ({ prop: x.prop, values: [x.value], others: x.classValue })))}`;
  if (d.kind === "shrunk")
    return `⚑ shrunk to ${d.scalePct}% to fit where the deck's others like it are drawn at ${d.classPct}%`;
  return departureText(d, places);
}
