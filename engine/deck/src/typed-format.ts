// The number format a new chart, or a new series of one, draws its values in where its lines name none, from the values as typed: `40%` is drawn
// 40%, `$1,200` $1,200 and `12.345` with its three decimals. Null leaves it to the engine, which reads a unit in the
// chart's words: for bare numbers of up to two decimals, and for series typed in different signs, each of which then
// takes the format of its own values.
import { chartNumber, type SeriesNode } from "@agentic-office/service/ao/deck";

/** The most decimals the engine draws by itself. */
const OWN_PLACES = 2;
/** Typed decimals past this many are a figure worked out, not one written to be read. */
const MOST_PLACES = 4;

type Num = NonNullable<ReturnType<typeof chartNumber>>;

/** A format code of these digits with the sign a value is typed with; null for a bare one. */
function signedCode(v: Num, digits: string): string | null {
  if (v.percent) return `${digits}%`;
  if (v.money === null) return null;
  const { sign, after } = v.money;
  if (after) return `${digits}"${sign}"`;
  return sign === "$" ? `$${digits}` : `"${sign}"${digits}`;
}

export function typedFormat(series: readonly Pick<SeriesNode, "values">[]): string | null {
  const read = series.map((s) => s.values.map(chartNumber).filter((v) => v != null));
  const all = read.flat();
  const places = Math.max(0, ...all.map((v) => v.places));
  const decimals = places === 0 || places > MOST_PLACES ? "" : `.${"0".repeat(places)}`;
  const digits = `${all.every((v) => Math.abs(v.n) < 1000 && v.percent) ? "0" : "#,##0"}${decimals}`;
  // A series says its sign once where a person leaves it off the values after the first.
  const codes = new Set(read.map((vs) => vs.map((v) => signedCode(v, digits)).find((c) => c !== null) ?? null));
  if (codes.size !== 1) return null;
  const [code = null] = codes;
  return code ?? (places > OWN_PLACES && places <= MOST_PLACES ? digits : null);
}
