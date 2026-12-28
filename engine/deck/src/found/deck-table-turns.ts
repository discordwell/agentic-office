// A table shaded by turns, one row light and the next dark, whose turns a change broke: a row put in with its
// neighbour's shade, or with none, leaves two alike beside each other. Said only where the old table kept its turns.
import { listed, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { quoted } from "@agentic-office/service/ao/found";
import { nameOf, tablesOf, type TableRead } from "./table-read.ts";

/** Fewer rows than this under the head show no turns. */
const ROWS = 3;

/** The fills of a table's rows from `from` on, its head and a last row in a look of its own left out. */
interface Body {
  readonly from: number;
  readonly fills: readonly (string | null)[];
}

const isHead = (t: TableRead): boolean => t.rows[0]?.fill !== t.rows[1]?.fill && t.rows[0]?.fill !== t.rows[2]?.fill;

function bodyOf(t: TableRead): Body {
  const from = isHead(t) ? 1 : 0;
  const fills = t.rows.slice(from).map((r) => r.fill);
  const own = fills.length > ROWS && fills.indexOf(fills.at(-1) ?? null) === fills.length - 1;
  return { from, fills: own ? fills.slice(0, -1) : fills };
}

const inTurns = ({ fills }: Body): boolean => fills.length >= ROWS && fills[0] !== fills[1] && fills.every((f, i) => f !== null && f === fills[i % 2]);

/** The shade each row that breaks the turns is to have, by its place in the body; null where there are no turns to keep. */
function toTurn({ fills }: Body): Map<number, string> | null {
  const often = [...Map.groupBy(fills, (f) => f)].toSorted((a, b) => b[1].length - a[1].length);
  const [[a = null] = [], [b = null, second = []] = []] = often;
  // One row of the second shade is a row marked, and rows in many shades have a meaning of their own.
  if (a === null || b === null || second.length < 2 || fills.filter((f) => f !== a && f !== b).length > 1) return null;
  const starting = (first: string, then: string): Map<number, string> =>
    new Map(fills.flatMap((f, i) => (f === (i % 2 === 0 ? first : then) ? [] : [[i, i % 2 === 0 ? first : then] as const])));
  const [one, other] = [starting(a, b), starting(b, a)];
  return other.size < one.size ? other : one;
}

/** The old deck's table that this one is, on the slide this one's slide was. */
export function oldOf(was: DeckRead, now: DeckRead): (t: TableRead) => TableRead | null {
  const olds = tablesOf(was.deck);
  const from = new Map([...slidesNow(was, now).to].map(([o, n]) => [now.deck.slides.indexOf(n) + 1, was.deck.slides.indexOf(o) + 1]));
  return (t) => {
    const there = olds.filter((o) => o.slide === from.get(t.slide));
    return there.find((o) => nameOf(o) === nameOf(t)) ?? there.find((o) => o.piece.name === t.piece.name) ?? null;
  };
}

const shade = (fill: string): string => (fill === "none" ? "no fill" : fill.toUpperCase() === "FFFFFF" ? "white" : fill);
const rows = (at: readonly number[]): string => `${at.length === 1 ? "row" : "rows"} ${listed(at.map(String))}`;

export function tableTurns({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const before = oldOf(was, now);
  return tablesOf(now.deck).flatMap((t): Finding[] => {
    const body = bodyOf(t);
    const old = inTurns(body) ? null : before(t);
    const turned = old === null || !inTurns(bodyOf(old)) ? null : toTurn(body);
    if (turned === null || turned.size === 0) return [];
    const numbered = [...turned].map(([i, fill]) => [i + body.from + 1, fill] as const);
    const alike = body.fills.findIndex((f, i) => i > 0 && f === body.fills[i - 1]);
    const seen = alike < 0 ? `${rows(numbered.map(([n]) => n))} ${numbered.length === 1 ? "breaks" : "break"} them` : `rows ${alike + body.from} and ${alike + body.from + 1} have one shade`;
    const fix = [...Map.groupBy(numbered, ([, fill]) => fill)].map(([fill, of]) => `${rows(of.map(([n]) => n))} ${shade(fill)}`);
    return [
      {
        ...{ key: `turns ${nameOf(t)}`, at: `slide ${t.slide}`, rank: 3 },
        seen: `the rows of the table ${quoted(nameOf(t))} are shaded by turns, and ${seen} since the change`,
        fix: `Give ${listed(fix)}, counted from its first row`,
      },
    ];
  });
}
