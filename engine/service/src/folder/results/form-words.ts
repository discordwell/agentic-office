// A form field's fill or tick as its receipt line says it, and that Word tracks none of it where the field keeps a state
// and no words: a tick, and the entry an older drop-down has chosen, which rejecting the changes leaves as written.
import type { FolderBase } from "@agentic-office/contracts/folder";
import { formPlaces } from "@agentic-office/contracts/marks";
import type { DocOp, FillPlace, SetCheck } from "@agentic-office/types";

type FormOp = FillPlace | SetCheck;
export const isFormOp = (op: DocOp): op is FormOp => op.op === "fill_place" || op.op === "set_check";

const choosesEntry = (base: FolderBase, op: FillPlace): boolean => {
  const block = base.blocks.get(op.anchor)?.block;
  const text = block !== undefined && "text" in block ? block.text : "";
  return formPlaces(text)[op.place - 1]?.token.startsWith("⟦field FORMDROPDOWN") === true;
};

/** Said of a write that rejecting the changes leaves as written. */
export const notTracked = (what: string): string =>
  ` (not tracked: Word records no change of ${what})`;

export function formWords(base: FolderBase, op: FormOp, tracked: boolean): string {
  if (op.op === "set_check")
    return `check box ${op.box} ${op.checked ? "ticked" : "cleared"}${tracked ? notTracked("a tick") : ""}`;
  const chosen = tracked && choosesEntry(base, op) ? notTracked("an entry chosen in an older drop-down") : "";
  return `form field filled: "${op.text}"${chosen}`;
}
