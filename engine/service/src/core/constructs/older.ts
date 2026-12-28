// An older form field filled (w:ffData, ECMA-376 17.16.17): a text field takes words of the length and the kind it
// takes in Word, and a drop-down one of its entries. A text field Word works out itself is refused.
import type { Named, Piece, WPara } from "../wml/index.ts";
import { removes } from "../revisions/read/shape.ts";
import { layoutOf, type Layout } from "../ops/layout.ts";
import { found, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import type { RefusalReason } from "@agentic-office/contracts";
import { dateProblem, listProblem, pendingIn, revisionProblem } from "./fill.ts";
import { fieldName } from "../wml/index.ts";
import { issue } from "./words.ts";

export type FieldPiece = Extract<Piece, { k: "field" }>;

export type OlderItem =
  | {
      readonly k: "typed";
      readonly target: Target;
      readonly n: Named;
      readonly para: WPara;
      readonly field: FieldPiece;
      /** Its result laid out as a paragraph of its own. */
      readonly layout: Layout;
      readonly text: string;
    }
  | {
      readonly k: "chosen";
      readonly target: Target;
      readonly n: Named;
      readonly para: WPara;
      readonly field: FieldPiece;
      /** The w:ddList, and the entry chosen in it, from 0. */
      readonly list: number;
      readonly entry: number;
      readonly text: string;
    };

const OLDER = new Set(["FORMTEXT", "FORMDROPDOWN"]);

/** An older form field that takes words, by its code; one with no form data is one too, which a fill refuses. */
export const isOlder = (p: FieldPiece): boolean => !removes(p.revs) && OLDER.has(fieldName(p.instr));

/** The older drop-downs among these pieces, in reading order. */
export const listsIn = (
  pieces: readonly Piece[],
): Extract<NonNullable<FieldPiece["form"]>, { k: "list" }>[] =>
  pieces.flatMap((p) => {
    if (p.k === "link" || p.k === "control") return listsIn(p.children);
    return p.k === "field" && p.form?.k === "list" && !removes(p.revs) ? [p.form] : [];
  });

/** The kinds of text field whose words Word works out (17.18.34 ST_FFTextType). */
const WORKED: ReadonlySet<string> = new Set(["calculated", "currentTime", "currentDate"]);

type TextForm = Extract<NonNullable<FieldPiece["form"]>, { k: "text" }>;

/** Why the text field does not take these words, or null. */
function textProblem(form: TextForm, text: string, path: string, shown: boolean): RefusalReason | null {
  if (WORKED.has(form.type))
    return issue(`${path}.text`, "Word works out this field's words itself", "the field as it was");
  if (form.max !== null && [...text].length > form.max)
    return issue(
      `${path}.text`,
      `"${text}" is longer than the field takes`,
      `at most ${form.max} characters`,
    );
  if (text === "" || shown) return null;
  if (form.type === "number" && !/\d/u.test(text))
    return issue(`${path}.text`, `"${text}" is not a number`, "a number, which the field takes");
  return form.type === "date" ? dateProblem({ format: form.format, lid: null }, text, path) : null;
}

/** `shown`: the words are as the field shows its value, worked out before (core/fields). */
export function resolveOlder(
  c: Context,
  at: { readonly target: Target; readonly n: Named; readonly para: WPara },
  field: FieldPiece,
  text: string,
  path: string,
  shown = false,
): Found<OlderItem> {
  const { form } = field;
  if (form === undefined || field.end < 0)
    return refuse(
      issue(
        `${path}.place`,
        form === undefined ? "the field holds no form data" : "the field goes on past its paragraph",
        "the field as it was",
      ),
    );
  if (form.k === "list") {
    const entry = form.entries.indexOf(text);
    return entry < 0
      ? refuse(listProblem(text, "", form.entries, path))
      : found({ k: "chosen", ...at, field, list: form.at, entry, text });
  }
  const problem = textProblem(form, text, path, shown);
  if (problem !== null) return refuse(problem);
  const layout = layoutOf(
    { ...at.para, pieces: field.result },
    c.wdoc,
    (el) => at.n.name[el] === "w:t",
  );
  if (layout === null || layout.segments.some((s) => s.k === "atom"))
    return refuse(
      issue(`${path}.place`, "the field holds more than words", "a field that holds only text"),
    );
  const p = pendingIn(layout);
  const stop = revisionProblem(c, at.target, [...field.revs, ...p.revs], p.text, path);
  return stop !== null ? refuse(stop) : found({ k: "typed", ...at, field, layout, text });
}
