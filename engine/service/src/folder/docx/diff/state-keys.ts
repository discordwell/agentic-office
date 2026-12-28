// The cells and coloured words of a Word file that may be a key to a table's colours (contracts/states/keys.ts): the
// cells of each table along its rows and down its columns, and the words of a line or a cell each in a colour of their
// own or after a dot in one. A state is a key's own words ("Late: act today"), what it says of them ("Red: late") or the
// words in the cell beside. Read once for a base.
import type { InlineToken } from "@agentic-office/contracts";
import { keysAmong, keyMeaning, keyText, wordOf, type KeyCell, type StateCell } from "@agentic-office/contracts/states";
import type { AnchorId } from "@agentic-office/types";
import { shortWords } from "../../results/face-words.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import { shownFaces } from "./faces.ts";
import type { RowLine } from "./line.ts";
import { bodyOf, fillAt, lineOf, textAt } from "./state-cells.ts";

export interface KeyAt {
  /** The table it stands in, null for a line of its own. */
  readonly table: AnchorId | null;
  /** The state's words in the key's colour. */
  readonly tokens: readonly InlineToken[];
  /** Where it shows the look, as the rest of "as …". */
  readonly said: string;
}
type Key = KeyCell<KeyAt>;
type Text = Extract<InlineToken, { t: "text" }>;

const READ = new WeakMap<BaseView["groups"], readonly (readonly Key[])[]>();

const inked = (text: string, color: string | undefined): Text => ({
  t: "text",
  text,
  marks: [],
  ...(color === undefined ? {} : { look: { color } }),
});
const quoted = (text: string): string => `"${shortWords(text.trim()) ?? ""}"`;
const cellOf = (word: string, fill: string, tokens: readonly Text[]): StateCell => ({
  word,
  fill,
  ink: tokens.map((t) => t.look?.color ?? "").find((c) => c !== "") ?? "",
  words: "",
});

const lettered = (text: string): boolean => /[\p{L}\p{N}]/u.test(text);
type Read = (text: string) => string;
const READS: readonly Read[] = [keyText, keyMeaning];

/** The states a line of text colours, as `read` finds them: each word in a colour of its own, or after a sign in one. */
function inksIn(text: readonly InlineToken[], table: AnchorId | null, read: Read): Key[] {
  const texts = text.flatMap((t) => (t.t === "text" ? [t] : []));
  const where = `is in ${table === null ? "the line" : "the cell"} ${quoted(texts.map((x) => x.text).join(""))}`;
  return texts.flatMap((t, k): Key[] => {
    const color = t.look?.color;
    if (color === undefined || t.text.trim() === "") return [];
    const after = texts[k + 1];
    const next = after?.look?.color === undefined ? (after?.text ?? "") : "";
    const sign = !lettered(t.text);
    const state = read(sign ? next : `${t.text}${next}`);
    const tokens = sign ? [inked(t.text, color), inked(state, undefined)] : [inked(state, color)];
    const said = `${quoted(sign ? `${t.text}${state}` : read === keyText ? state : t.text)} ${where}`;
    return state.trim() === "" ? [] : [{ cell: cellOf(wordOf(state), "", tokens), at: { table, tokens, said } }];
  });
}

/** The state that a row's cell shows by its own words, as `read` finds it. */
function keyAt(r: RowLine, k: number, table: AnchorId, read: Read): Key[] {
  if (r.above?.[k] === true) return [];
  const words = textAt(r, k).trim();
  const state = read(words);
  const color = (r.cells[k] ?? []).flat().flatMap((t) => (t.t === "text" && t.text.trim() !== "" ? [t.look?.color] : []))[0];
  const tokens = [inked(state, color)];
  const said = `${quoted(words)} is in another table`;
  return state === "" ? [] : [{ cell: cellOf(wordOf(state), fillAt(r, k) ?? "", tokens), at: { table, tokens, said } }];
}

/** The state that a coloured cell of a row, or one with a coloured sign alone, shows for the plain cell after it. */
function besideAt(r: RowLine, k: number, table: AnchorId): Key[] {
  const words = textAt(r, k + 1).trim();
  const fill = fillAt(r, k) ?? "";
  const sign = (r.cells[k] ?? []).flat().find((t): t is Text => t.t === "text" && t.text.trim() !== "");
  const signed = sign?.look?.color !== undefined && !lettered(textAt(r, k));
  if (r.above?.[k] === true || words === "" || fillAt(r, k + 1) !== null || (fill === "" && !signed)) return [];
  const state = keyText(words);
  const tokens = [...(signed ? [inked(`${sign.text.trim()} `, sign.look?.color)] : []), inked(state, undefined)];
  return [{ cell: cellOf(wordOf(state), fill, tokens), at: { table, tokens, said: `${quoted(words)} is in another table` } }];
}

/** A row's line with the colours its table's own look gives its words, which the table's line shows for them all. */
const shownLine = (view: BaseView, b: BaseEntry): RowLine => ({
  ...lineOf(b),
  cells: lineOf(b).cells.map((ps, k) =>
    ps.map((p, i) => {
      const faces = view.base.faces?.get(b.cells?.[k]?.[i] ?? b.anchor);
      return faces === undefined ? p : shownFaces(p, faces.own, faces.style);
    }),
  ),
});

function tableKeys(view: BaseView, table: AnchorId, rows: readonly BaseEntry[]): Key[][] {
  const body = bodyOf(view, rows).map((b) => shownLine(view, b));
  const places = [...Array(Math.max(0, ...body.map((r) => r.cells.length))).keys()];
  const cells = [
    ...READS.map((read) => (r: RowLine, k: number) => keyAt(r, k, table, read)),
    (r: RowLine, k: number) => besideAt(r, k, table),
  ];
  return [
    ...cells.flatMap((at) => [
      ...body.map((r) => places.flatMap((k) => at(r, k))),
      ...places.map((k) => body.flatMap((r) => at(r, k))),
    ]),
    ...READS.flatMap((read) =>
      places.map((k) => body.flatMap((r) => (r.cells[k] ?? []).flatMap((p) => inksIn(p, table, read)))),
    ),
  ];
}

/** The groups of words the file colours apart, each in the order it stands. */
export function keysOf(view: BaseView): readonly (readonly Key[])[] {
  const known = READ.get(view.groups);
  if (known !== undefined) return known;
  const found = [...view.groups.values()].flatMap((entries) => {
    const tables = Map.groupBy(entries, (e) => (e.block.kind === "row" ? e.block.table : null));
    return [...tables].flatMap(([table, rows]) =>
      table === null
        ? rows.flatMap((e) => {
            const { line } = e;
            return line.kind === "block" ? READS.map((read) => inksIn(line.text, null, read)) : [];
          })
        : tableKeys(view, table, rows),
    );
  });
  const keys = keysAmong(found);
  READ.set(view.groups, keys);
  return keys;
}
