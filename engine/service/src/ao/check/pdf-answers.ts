// The answers of a PDF's form that no longer read as they did: emptied, or held in the file while the field shows
// nothing or another answer; and those that a drop-down does not offer. A viewer draws a field from its look (/AP),
// which a script that writes the value alone (/V) leaves as it was.
import type { FieldModel } from "@agentic-office/contracts";
import { refOf, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { PAINTS, opsOf } from "../../core/pdf/form/widgets.ts";
import { at } from "../../core/pdf/read/index.ts";
import { answerLine } from "./lines.ts";
import { lostBoxes } from "./pdf-answers-left.ts";
import { answerOf, fieldBefore, fieldName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Emptied, type Finding } from "./things.ts";

/** Fields with one and the same answer from which it is the form's own prompt, "Type here", which an empty one takes away. */
const PROMPT = 3;
/** What draws the answer of a field of cells one letter to a cell: pypdf sets one whose letters size themselves by the width of the whole answer. */
export const CELLS_BY = "pymupdf's `widget.update()` does so";
const TEXT: ReadonlySet<FieldModel["kind"]> = new Set(["text", "combo"]);

/** A look's drawing; null for none, or for one that does not decode. */
function lookOf(doc: ObjectDoc, w: FieldModel["widgets"][number]): Uint8Array | null {
  const ref = refOf(at(doc, { t: "ref", v: w.ref }, "AP")?.t === "dict" ? (dictAt(doc, w) ?? null) : null);
  const data = ref === null ? null : doc.decoded(ref);
  return data instanceof Uint8Array ? data : null;
}
const dictAt = (doc: ObjectDoc, w: FieldModel["widgets"][number]): ReturnType<typeof at> => {
  const ap = at(doc, { t: "ref", v: w.ref }, "AP");
  return ap?.t === "dict" ? (ap.v.get("N") ?? null) : null;
};

const letters = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "").toLowerCase();
/** The words a look writes with plain letters, "" for none or for letters coded in another way. */
const drawnIn = (data: Uint8Array): string =>
  [...new TextDecoder("latin1").decode(data).matchAll(/\(((?:\\[\s\S]|[^\\)])*)\)/gu)].map((m) => (m[1] ?? "").replace(/\\([\\()])/gu, "$1")).join("");

/** What a field shows in place of its answer: "" for nothing; null where it shows it, or nobody can tell. */
export function showsElse(doc: ObjectDoc, f: FieldModel): string | null {
  const answer = answerOf(f);
  if (answer === "" || f.flags.password || !TEXT.has(f.kind)) return null;
  const seen = f.widgets.filter((w) => w.visible === "yes");
  if (seen.some((w) => w.appearance === "missing")) return "";
  const looks = seen.map((w) => lookOf(doc, w));
  for (const look of looks) {
    if (look === null) continue;
    if (!PAINTS.test(opsOf(look).replace(/(?:^|\s)(?:f\*?|F|S|s|B\*?|b\*?)(?=\s|$)/gu, " "))) return "";
    const drawn = drawnIn(look);
    if (letters(drawn) !== "" && f.kind === "text" && /^[\x20-\x7e]*$/u.test(answer + drawn) && !letters(drawn).includes(letters(answer)) && !letters(answer).includes(letters(drawn))) return drawn;
  }
  return null;
}

/** The form's own prompt, "Type here", still in fields where at least as many others that showed it were filled in. */
function promptsLeft(same: ReadonlyMap<string, readonly FieldModel[]>, now: ReadonlyMap<string, FieldModel>): Finding[] {
  return [...same].flatMap(([prompt, held]): Finding[] => {
    const still = held.filter((f) => TEXT.has(f.kind) && f.widgets.some((w) => w.visible === "yes"));
    const left = still.flatMap((f) => now.get(f.fullName) ?? []).filter((f) => answerOf(f) === prompt);
    const filled = still.filter((f) => ![prompt, ""].includes(answerOf(now.get(f.fullName) ?? f))).length;
    if (still.length < PROMPT || !/\p{L}{3}/u.test(prompt) || left.length === 0 || filled < PROMPT) return [];
    const [one, it] = [left.length === 1, left.length === 1 ? "it" : "them"];
    return [{
      key: `answers prompt ${prompt}`,
      at: "the form",
      seen: `${one ? "a field still prints" : `${left.length} fields still print`} the form's own prompt "${cut(prompt, 32)}" (${named(left)}), where ${filled} others were filled in`,
      fix: `Fill ${it} in only where the request gives the answer; else empty ${it} and name ${it} in your reply. Never make one up`,
      rank: 1,
    }];
  });
}

const named = (fs: readonly FieldModel[]): string => some(fs.map((f) => `"${cut(fieldName(f), 32)}"`));
const keyOf = (fs: readonly FieldModel[]): string => fs.map((f) => f.fullName).join("|");

const emptiedIn = (f: FieldModel): Emptied => ({ field: f.fullName, name: fieldName(f), held: answerOf(f), place: answerLine(f) });
/** The finding for the answers that a change took out of a form; none where it took none. */
export function emptiedSaid(emptied: readonly Emptied[]): Finding[] {
  if (emptied.length === 0) return [];
  const [is, it, was] = emptied.length === 1 ? ["is", "it", "it was"] : ["are", "them", "they were"];
  return [{
    key: `answers emptied ${emptied.map((e) => e.field).join("|")}`,
    at: "the form",
    seen: `${some(emptied.map((e) => `"${cut(e.name, 32)}"`))} ${is} empty, where the file held ${some(emptied.map((e) => `"${cut(e.held, 32)}"`))}`,
    fix: `Say in your reply that ${was} emptied, or fill ${it} in where the request gives the answer`,
    rank: 1,
    emptied,
  }];
}

/** The answers of a drop-down or a list that are none of its choices, neither as it stores them nor as it shows them. */
function unoffered(fields: readonly FieldModel[]): Finding[] {
  const isOne = (f: FieldModel, answer: string): boolean => f.choices.some((c) => [c.export, c.shown].some((t) => letters(t) === letters(answer)));
  const bad = fields.filter((f) => f.value.v === "chosen" && !f.flags.editable && f.choices.length > 0 && f.widgets.some((w) => w.visible === "yes") && f.value.exports.some((e) => letters(e) !== "" && !isOne(f, e)));
  const [first] = bad;
  if (first === undefined) return [];
  const [one, count] = [bad.length === 1, first.choices.length];
  const its = `its ${count > 3 ? `${count} ` : ""}choices (${some(first.choices.map((c) => `"${cut(c.shown, 32)}"`))})`;
  return [{
    key: `answers unoffered ${bad.map((f) => `${f.fullName} ${answerOf(f)}`).join("|")}`,
    at: "the form",
    seen: `${one ? "" : `${bad.length} drop-downs (${named(bad)}) hold an answer that is none of their choices: `}"${cut(fieldName(first), 32)}" holds "${cut(answerOf(first), 32)}"${one ? `, which is none of ${its}` : `, none of ${its}`}`,
    fix: `Take the one that is meant, in the form's own words, or leave it empty and say in your reply that the form has none that fits`,
    rank: 1,
  }];
}

export function answers(was: PdfRead | null, now: PdfRead): Finding[] {
  const before = fieldBefore(was, now);
  // A field whose page or box was taken out answers nobody any more; what it still holds is named by itself.
  const off = new Set(was === null ? [] : lostBoxes(was, now).map((l) => l.field));
  const fields = (now.model.form?.fields ?? []).filter((f) => !off.has(f));
  const same = Map.groupBy(was?.model.form?.fields ?? [], answerOf);
  const answered = (f: FieldModel | undefined): boolean => f !== undefined && answerOf(f) !== "" && (same.get(answerOf(f))?.length ?? 0) < PROMPT;
  const emptied = fields.filter((f) => answerOf(f) === "" && f.kind !== "checkbox" && f.kind !== "radio" && answered(before(f)));
  // With no old file to go by, words that several fields hold alike are the form's own prompt, which nobody wrote there.
  const alike = Map.groupBy(was === null ? fields : [], answerOf);
  const unshown = fields.filter((f) => {
    if ((alike.get(answerOf(f))?.length ?? 0) >= PROMPT) return false;
    const old = before(f);
    return showsElse(now.doc, f) !== null && (was === null || old === undefined || answerOf(old) !== answerOf(f) || showsElse(was.doc, old) === null);
  });
  const [first] = unshown;
  const shows = first === undefined ? "" : (showsElse(now.doc, first) ?? "");
  const what = shows === "" ? "nothing" : `"${cut(shows, 32)}"`;
  const combs = [...new Set(unshown.filter((f) => f.flags.comb).map((f) => `"${cut(fieldName(f), 32)}"`))];
  return [
    ...promptsLeft(same, new Map(fields.flatMap((f) => { const old = before(f); return old === undefined ? [] : [[old.fullName, f] as const]; }))),
    ...emptiedSaid(emptied.map((f) => emptiedIn(before(f) ?? f))),
    ...unoffered(fields.filter((f) => { const old = before(f); return old === undefined || answerOf(old) !== answerOf(f); })),
    ...(first === undefined
      ? []
      : [{
          key: `answers unshown ${keyOf(unshown)}`,
          at: "the form",
          seen:
            unshown.length === 1
              ? `"${cut(fieldName(first), 32)}" holds "${cut(answerOf(first), 32)}" and shows ${what} in many viewers`
              : `${unshown.length} fields (${named(unshown)}) hold an answer that many viewers do not show: "${cut(fieldName(first), 32)}" holds "${cut(answerOf(first), 32)}" and shows ${what}`,
          fix: `Write each field's look (/AP) with its value, not the value alone${combs.length === 0 ? "" : `. ${some(combs)} ${combs.length === 1 ? "takes" : "take"} one letter to a cell (${CELLS_BY}, and pypdf may set the letters left of the box)`}`,
          rank: 1 as const,
        }]),
  ];
}
