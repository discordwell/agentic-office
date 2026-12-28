// A property's two values in the words of somebody who sees the slide: "12 pt → 16 pt", "bold", `layout "Title Slide" →
// "Blank"`. Where no figure or name says it, the property is named alone.
import type { PropDiff } from "./ctx.ts";
import type { Seen } from "./seen.ts";

type Value = { readonly stated: string | null; readonly seen: Seen | null };
type Say = (v: Value) => string | null;

const numberOf = ({ stated, seen }: Value): number | null => {
  if (seen !== null && typeof seen === "object" && "n" in seen) return seen.n;
  return stated !== null && /^-?\d+$/u.test(stated) ? Number(stated) : null;
};
const wordOf = ({ stated, seen }: Value): string | null => (typeof seen === "string" ? seen : seen !== null && "sign" in seen ? seen.sign : stated);
const inkOf: Say = ({ stated, seen }) => {
  if (seen !== null && typeof seen === "object" && "rgb" in seen) return `#${seen.rgb}`;
  if (seen !== null && typeof seen === "object" && "like" in seen) return "the style's";
  if (seen === "none" || /^<a:noFill/u.test(stated ?? "")) return "none";
  return /^<a:solidFill><a:srgbClr val=(\w{6})/iu.exec(stated ?? "")?.[1]?.replace(/^/u, "#") ?? null;
};
const points =
  (per: number, unit = " pt"): Say =>
  (v) => {
    const n = numberOf(v);
    return n === null ? null : `${Math.round((n / per) * 100) / 100}${unit}`;
  };
const inches = points(914_400, " in");
const named =
  (names: Readonly<Record<string, string>>): Say =>
  (v) => {
    const w = wordOf(v);
    return w === null ? null : (names[w] ?? w);
  };
const flag =
  (on: string, off: string): Say =>
  (v) => (["true", "1"].includes(wordOf(v) ?? "") ? on : off);
const quoted: Say = ({ stated }) => (stated === null || stated === "" ? null : `"${stated.split("\u0000")[0] ?? ""}"`);
const preset: Say = ({ stated }) => /prst=(\w+)/u.exec(stated ?? "")?.[1] ?? (stated === null ? null : "a drawn shape");
const spacing = (where: string): Say => (v) => {
  const n = numberOf(v);
  return n === null ? null : `${Math.round(n * 100) / 100} pt ${where}`;
};
const isNamed = /^(?:https?|mailto|ftp):|^#|^slide \d+$/u;

const ALIGN = { l: "left", ctr: "centered", r: "right", just: "justified", dist: "spread" };
const ANCHOR = { t: "top", ctr: "middle", b: "bottom" };

/** A word before the values, and how each is said; null: the property's name alone. */
const SAID: Readonly<Record<string, readonly [string, Say | null]>> = {
  "run size": ["", points(100)],
  "run bold": ["", flag("bold", "not bold")],
  "run italic": ["", flag("italic", "not italic")],
  "run underline": ["", (v) => (["none", null].includes(wordOf(v)) ? "not underlined" : "underlined")],
  "run strike": ["", (v) => (["noStrike", null].includes(wordOf(v)) ? "not struck out" : "struck out")],
  "run caps": ["capitals", named({ none: "none" })],
  "run spacing": ["letters", points(100, " pt apart")],
  "run baseline": ["", (v) => ((numberOf(v) ?? 0) > 0 ? "raised" : (numberOf(v) ?? 0) < 0 ? "lowered" : "on the line")],
  "run font": ["", (v) => /typeface=([^|>]+)/u.exec(wordOf(v) ?? "")?.[1] ?? wordOf(v)],
  "run fill": ["text", inkOf],
  "run link": ["link", (v) => (wordOf(v) === "" || wordOf(v) === null ? "none" : isNamed.test(wordOf(v) ?? "") ? wordOf(v) : null)],
  "run highlight": ["highlight", null],
  "run effects": ["text effects", null],
  "paragraph level": ["level", (v) => (typeof v.seen === "string" ? v.seen : String(Number(v.stated ?? "0") + 1))],
  "paragraph align": ["", (v) => named(ALIGN)({ stated: v.stated ?? "l", seen: v.seen })],
  "paragraph before": ["", spacing("before")],
  "paragraph after": ["", spacing("after")],
  "paragraph lineSpacing": ["lines", (v) => { const n = numberOf(v); return n === null ? wordOf(v) : `${Math.round(n)}%`; }],
  "paragraph bullet": ["bullet", wordOf],
  "paragraph bulletColour": ["bullet", inkOf],
  "paragraph marL": ["indent", inches],
  "paragraph indent": ["first line", inches],
  "body anchor": ["words at the", named(ANCHOR)],
  "body autofit": ["", (v) => { const [kind = "", scale = ""] = (wordOf(v) ?? "").split(" "); return kind === "shrink" ? `words shrink to fit${scale.startsWith("100/") ? "" : `, now to ${scale.split("/")[0]}%`}` : kind === "grow" ? "the box grows with its words" : "words keep their size"; }],
  "body columns": ["columns", wordOf],
  "body listStyle": ["list style", null],
  "box fill": ["fill", inkOf],
  "box line": ["line", (v) => (wordOf(v) === "none" ? "none" : null)],
  "box geometry": ["shape", preset],
  "box image": ["another picture", null],
  "box crop": ["cut otherwise", null],
  "box hidden": ["", (v) => (v.stated === null ? "shown" : "hidden")],
  "box name": ["named", quoted],
  "box link": ["link", (v) => (v.stated === null ? "none" : isNamed.test(v.stated) ? v.stated : null)],
  "box from": ["leads from another box", null],
  "box to": ["leads to another box", null],
  "box diagram": ["the diagram's look", null],
  "box object": ["what the object holds", null],
  "cell fill": ["fill", inkOf],
  "cell joined": ["cells joined otherwise", null],
  "table style": ["table style", null],
  "slide layout": ["layout", quoted],
  "slide hidden": ["", (v) => (v.stated === null ? "shown" : "hidden")],
  "slide background": ["background", inkOf],
  "slide transition": ["how it comes in", null],
  "slide movements": ["movements", null],
  "slide masterPieces": ["the master's pieces", (v) => v.stated ?? "shown"],
  "deck size": ["slides", (v) => { const [w = 0, h = 0] = (v.stated ?? "").split(" ").map(Number); return `${(w / 914_400).toFixed(2)} × ${(h / 914_400).toFixed(2)} in`; }],
  "deck sections": ["sections", (v) => (v.stated ?? "").split("\n").map((l) => l.replace(/: [^:]*$/u, "")).filter((l) => l !== "").join(", ") || "none"],
  "chart kind": ["chart", (v) => v.stated],
  "deck title": ["the file's title", quoted],
  "deck author": ["the file's author", quoted],
  "deck language": ["the file's language", quoted],
  "theme headingFont": ["heading font", wordOf],
  "theme bodyFont": ["body font", wordOf],
};

/** "insetLeft" as "inset left". */
const plainName = (key: string): string => {
  const [name = "", quoted = ""] = key.slice(key.indexOf(" ") + 1).split(/(?=")/u);
  return `${name.replace(/([A-Z])/gu, (c) => ` ${c.toLowerCase()}`)}${key.includes('"') ? key.slice(key.indexOf('"')) : quoted}`;
};

/** The difference from `a` to `b`, or with `back` from `b` to `a`. */
export function saidOf(d: PropDiff, back: boolean): string {
  const [was, now]: readonly [Value, Value] = back ? [{ stated: d.b, seen: d.seenB }, { stated: d.a, seen: d.seenA }] : [{ stated: d.a, seen: d.seenA }, { stated: d.b, seen: d.seenB }];
  const [name, say] = SAID[d.key] ?? (/^theme (?:accent|dk|lt|hlink|folHlink)|^chart colour of /u.test(d.key) ? [plainName(d.key), inkOf] : [plainName(d.key), null]);
  const [x, y] = say === null ? [null, null] : [say(was), say(now)];
  const lead = name === "" ? "" : `${name} `;
  if (x !== null && y !== null && x !== y) return /^(?:not |on the line$|shown$|hidden$|bold$|italic$|underlined$|struck out$|raised$|lowered$)/u.test(y) && name === "" ? y : `${lead}${x} → ${y}`;
  return name === "" ? plainName(d.key) : name;
}
