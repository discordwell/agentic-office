// What each source's form itself sets the boxes a page list brought into the result (objects/form-own.ts), by the
// result's references: a box a save of ours shrank, widened or set to wrap for a long value goes back to its own form's
// size, width and one line in the file its page went to, as it does in the file it came from.
import type { ObjRef } from "@agentic-office/types";
import type { FormOwn } from "../objects/index.ts";
import type { Copier } from "./copy.ts";

/** `parts`: each source's form and its copier, once every object of the result is written. */
export function formOfResult(
  parts: readonly { readonly form: FormOwn | undefined; readonly copy: Copier }[],
): FormOwn {
  const held = <T>(of: (form: FormOwn) => ReadonlyMap<ObjRef, T>): Map<ObjRef, T> =>
    new Map(
      parts.flatMap(({ form, copy }) =>
        [...(form === undefined ? [] : of(form))].flatMap(([ref, v]) => {
          const to = copy.held(ref);
          return to === null ? [] : [[to, v] as const];
        }),
      ),
    );
  return { sizes: held((f) => f.sizes), flags: held((f) => f.flags), boxes: held((f) => f.boxes) };
}
