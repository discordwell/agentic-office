// What `make` is asked by a program in no typed language, looked at once at the entrance: what is no file, no list or no
// words there is said, and nothing is made of it.
import type { Refused } from "../types.ts";

type Fields = Readonly<Record<string, unknown>>;
const isFields = (x: unknown): x is Fields => typeof x === "object" && x !== null && !Array.isArray(x);
const isFile = (x: unknown): boolean => x instanceof Uint8Array;
const isLeft = (x: unknown): boolean => x === undefined || x === null;

const KINDS = ["word", "workbook", "deck", "copy", "pdf"];
/** The files that an ask is of, where it names them. */
const OF = ["fill", "of", "from"];

const unread = (said: string, edit: number | null = null): Refused => ({ ok: false, refused: [{ edit, code: "ask_unread", said }] });

/** Null for an ask that can be made. */
export function askFault(ask: unknown): Refused | null {
  if (!isFields(ask) || !KINDS.includes(String(ask["as"]))) return unread(`\`make\` takes an object whose \`as\` is one of ${KINDS.map((k) => `"${k}"`).join(", ")}.`);
  const as = String(ask["as"]);
  const file = OF.find((k) => k in ask && !isFile(ask[k])) ?? (as === "copy" && !("of" in ask) ? "of" : null);
  if (file !== null) return unread(`\`${file}\` is the bytes of a file, a Uint8Array.`);
  if (!isLeft(ask["like"]) && !isFile(ask["like"])) return unread("`like` is the bytes of a file, a Uint8Array, or left out.");
  if (!isLeft(ask["text"]) && typeof ask["text"] !== "string") return unread("`text` is words, lines parted by \\n.");
  if (!isLeft(ask["now"]) && !(ask["now"] instanceof Date && !Number.isNaN(ask["now"].getTime()))) return unread("`now` is a Date.");
  if ("fill" in ask && !isFields(ask["values"])) return unread("`values` is an object with a value for the name of each place, { Client: \"Ann\" }.");
  const list = as === "pdf" ? "papers" : as === "workbook" && !("from" in ask) ? "sheets" : "parts" in ask ? "parts" : null;
  if (list === null) return null;
  const all = ask[list];
  if (!Array.isArray(all) || !all.every(isFields)) return unread(`\`${list}\` is a list of objects.`);
  const [holds, isHeld] = list === "sheets" ? ["`rows`, a list", (x: Fields) => Array.isArray(x["rows"])] as const : ["`file`, the bytes of a file as a Uint8Array", (x: Fields) => isFile(x["file"])] as const;
  const wrong = all.findIndex((x: Fields) => !isHeld(x) || typeof x["name"] !== "string");
  return wrong < 0 ? null : unread(`Each of \`${list}\` has \`name\`, words, and ${holds}.`, wrong);
}
