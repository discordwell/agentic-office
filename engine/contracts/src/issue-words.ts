// What a tool's schema finds wrong with an input, in a person's words. The schema library's own message, "Too small:
// expected array to have >=1 items", is a program's: a save shows its reason to the person whose line it was, so every
// one of them is said here as what is missing or too much, by the field's name. A message a schema was given in words of
// its own stays as it is.

/** The field an issue is at, as a person says it: `charts[0].numberFormat` is number format. */
function fieldOf(path: string): string {
  const name = path.replace(/\[\d+\]/gu, "").split(".").at(-1) ?? "";
  return name.replace(/([a-z])([A-Z])/gu, (_, a: string, b: string) => `${a} ${b.toLowerCase()}`);
}

const ONE: Readonly<Record<string, string>> = { items: "one", characters: "a character", keys: "one", entries: "one" };
const TYPES: Readonly<Record<string, string>> = {
  string: "text",
  number: "a number",
  int: "a whole number",
  boolean: "yes or no",
  array: "a list",
  object: "an entry with its own fields",
  record: "an entry with its own fields",
  null: "nothing",
  undefined: "nothing",
};
const typed = (t: string): string => TYPES[t] ?? t;
const listed = (options: string): string => {
  const all = options.split("|").map((x) => x.replaceAll('"', ""));
  return all.length < 2 ? (all[0] ?? "") : `${all.slice(0, -1).join(", ")} or ${all.at(-1) ?? ""}`;
};

type Said = (what: string, m: RegExpExecArray) => string;
/** Each form of the library's messages (zod's English ones), and what is said for it. */
const FORMS: readonly (readonly [RegExp, Said])[] = [
  [/^Too small: expected \w+ to have >=?1 (items|characters|keys|entries)$/u, (w, m) => `${w} is empty, where it takes ${ONE[m[1] ?? ""] ?? "one"} at least`],
  [/^Too small: expected \w+ to have (>=?)(\S+) (\w+)$/u, (w, m) => `${w} has too few ${m[3]}: it takes ${m[1] === ">" ? "more than " : ""}${m[2]}${m[1] === ">" ? "" : " at least"}`],
  [/^Too big: expected \w+ to have (<=?)(\S+) (\w+)$/u, (w, m) => `${w} has too many ${m[3]}: it takes ${m[1] === "<" ? "fewer than " : ""}${m[2]}${m[1] === "<" ? "" : " at most"}`],
  [/^Too small: expected \w+ to be (>=?)(\S+)$/u, (w, m) => `${w} is too small: it is ${m[1] === ">" ? "above" : "at least"} ${m[2]}`],
  [/^Too big: expected \w+ to be (<=?)(\S+)$/u, (w, m) => `${w} is too big: it is ${m[1] === "<" ? "below" : "at most"} ${m[2]}`],
  [/^Invalid option: expected one of (.+)$/u, (w, m) => `${w} is one of ${listed(m[1] ?? "")}`],
  [/^Invalid input: expected (\w+), received undefined$/u, (w) => `${w} is missing`],
  [/^Invalid input: expected (\w+), received (\w+)$/u, (w, m) => `${w} is ${typed(m[1] ?? "")}, and this is ${typed(m[2] ?? "")}`],
  [/^Invalid input: expected (.+)$/u, (w, m) => `${w} is ${listed(m[1] ?? "")}`],
  [/^Invalid number: must be a multiple of (\S+)$/u, (w, m) => `${w} is a multiple of ${m[1]}`],
  [/^Unrecognized keys?: (.+)$/u, (_, m) => `there is no field ${(m[1] ?? "").replaceAll('"', "")}`],
  [/^Invalid (?:string|key|input|value|element|\w+)\b.*$/u, (w) => `${w} is in no form this takes`],
];

/** What a schema's message at `path` says of the input. */
export function issueWords(message: string, path: string): string {
  const what = fieldOf(path) === "" ? "the input" : fieldOf(path);
  for (const [form, say] of FORMS) {
    const m = form.exec(message);
    if (m !== null) return say(what, m);
  }
  return message;
}
