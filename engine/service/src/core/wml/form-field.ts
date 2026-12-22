// An older form field's data (w:ffData, ECMA-376 17.16.17), which the field's begin marker holds: a check box's state,
// what a text field takes, and a drop-down's entries with the one chosen.
import { child, children, toggleOn, wVal, type Named } from "./names.ts";

/** A text field (w:textInput, 17.16.33) or a drop-down (w:ddList, 17.16.9), each by its token. */
export type FormField =
  | {
      readonly k: "text";
      readonly at: number;
      /** w:type: "regular", "number", "date", or one Word works out: "currentTime", "currentDate", "calculated". */
      readonly type: string;
      /** w:maxLength; null for any length. */
      readonly max: number | null;
      /** w:format: how Word shows a date or a number typed in it. */
      readonly format: string | null;
    }
  | {
      readonly k: "list";
      readonly at: number;
      readonly entries: readonly string[];
      /** The entry the field shows: w:result, else w:default, else the first. */
      readonly chosen: number;
    };

/** What the begin marker's data makes of its field. */
export interface FormData {
  /** A check box's state: w:checked, else w:default, else unticked (17.16.7). */
  readonly box?: boolean;
  readonly form?: FormField;
}

function boxState(n: Named, box: number): boolean {
  const set = child(n, box, "w:checked");
  const at = set >= 0 ? set : child(n, box, "w:default");
  return at >= 0 && toggleOn(n, at);
}

/** The form data of the begin w:fldChar at `fldChar`: empty for a field that is no form field. */
export function formData(n: Named, fldChar: number): FormData {
  const data = child(n, fldChar, "w:ffData");
  if (data < 0) return {};
  const box = child(n, data, "w:checkBox");
  if (box >= 0) return { box: boxState(n, box) };
  const textOf = (el: number, name: string): string | null => {
    const at = child(n, el, name);
    return at < 0 ? null : (wVal(n, at) ?? null);
  };
  const input = child(n, data, "w:textInput");
  if (input >= 0) {
    const max = Number(textOf(input, "w:maxLength") ?? "0");
    return {
      form: {
        k: "text",
        at: input,
        type: textOf(input, "w:type") ?? "regular",
        max: Number.isInteger(max) && max > 0 ? max : null,
        format: textOf(input, "w:format"),
      },
    };
  }
  const list = child(n, data, "w:ddList");
  if (list < 0) return {};
  const entries = children(n, list)
    .filter((c) => n.name[c] === "w:listEntry")
    .map((c) => wVal(n, c) ?? "");
  const at = Number(textOf(list, "w:result") ?? textOf(list, "w:default") ?? "0");
  return { form: { k: "list", at: list, entries, chosen: Number.isInteger(at) && at >= 0 ? at : 0 } };
}
