// The failed-edit ledger: every Edit, Write or MultiEdit on a folder file that failed or was cancelled, numbered in
// the turn. An entry closes when a later edit of the same file that landed has an old_string at least 0.5 like the
// failed one's by word bags; when the failed new_string's words stand in the file at a save; when the notDone of a
// save that stands names it as "failed edit N"; or, for a Write, when a later Write of the file landed. An entry still
// open at a save refuses it as edit_failed_open, which uses no attempt.
import type { ClaimedGap } from "@agentic-office/contracts";
import type { EditSeen, FailedEdit } from "@agentic-office/contracts/folder";
import { bagOf, similarity } from "../../core/compare/align.ts";

/** The closing rule's bar for two old_strings, the same as a dropped anchor's. */
export const CLOSES_AT = 0.5;

export interface LedgerEntry {
  /** "failed edit 1": numbered from 1 in the turn. */
  readonly n: number;
  /** Its file inside its document's folder, as the agent reads it. */
  readonly edit: FailedEdit;
  /** The file as the notice named it, the folder's name first: two documents' folders each hold a body.md. */
  readonly where: string;
  /** The entry was open when a save before it applied. */
  readonly afterSave: boolean;
  open: boolean;
}

const WHY: { readonly [K in FailedEdit["error"]]: string } = {
  not_found: "its old_string was not found",
  not_unique: "its old_string was found more than once",
  not_read: "the file was not read first",
  stale: "the file changed after it was read",
  cancelled: "it was cancelled when another call of its message failed",
  other: "it failed",
};

const squeeze = (text: string): string => text.replace(/\s+/gu, " ").trim();

/** `on` names entry n: "failed edit 1", with any case and spacing. */
const names = (gap: ClaimedGap, n: number): boolean =>
  squeeze(gap.on).toLowerCase() === `failed edit ${n}`;

export class FailedEdits {
  private readonly list: LedgerEntry[] = [];
  private saves = 0;

  /** One edit a host reported, its file already inside the document's folder. */
  seen(e: EditSeen, file: string): void {
    if (e.failed !== null) {
      const edit: FailedEdit = {
        call: e.call,
        tool: e.tool,
        file,
        old: e.old,
        fresh: e.fresh,
        error: e.failed,
      };
      const n = this.list.length + 1;
      this.list.push({ n, edit, where: e.file, afterSave: this.saves > 0, open: true });
      return;
    }
    for (const x of this.list) {
      if (!x.open || x.where !== e.file) continue;
      if (x.edit.tool === "Write") x.open = e.tool !== "Write";
      else if (e.tool !== "Write" && x.edit.old !== null && e.old !== null)
        x.open = similarity(bagOf(x.edit.old), bagOf(e.old)) < CLOSES_AT;
    }
  }

  /**
   * The entries that refuse a save over these files, each by its path with the folder's name first: open after the
   * second closing rule, and not named by its notDone. Those stay open until the save stands (`disclosed`), as a
   * refused save leaves the ledger as it was.
   */
  atSave(files: ReadonlyMap<string, string>, notDone: readonly ClaimedGap[]): LedgerEntry[] {
    for (const x of this.list) {
      if (!x.open) continue;
      const text = files.get(x.where);
      const fresh = x.edit.fresh === null ? "" : squeeze(x.edit.fresh);
      if (fresh !== "" && text !== undefined && squeeze(text).includes(fresh)) x.open = false;
    }
    return this.open().filter((x) => !notDone.some((g) => names(g, x.n)));
  }

  /** The third closing rule, once a save applied or its claim alone was judged: the entries its notDone names. */
  disclosed(notDone: readonly ClaimedGap[]): void {
    for (const x of this.list) if (notDone.some((g) => names(g, x.n))) x.open = false;
  }

  /** A save applied: entries opened from now on are since that save. */
  applied(): void {
    this.saves += 1;
  }

  open(): LedgerEntry[] {
    return this.list.filter((x) => x.open);
  }
}

/** A failed edit as a built closing save states it (built.ts): what failed, with no ask. */
export function failedEditSaid(x: LedgerEntry): string {
  const since = x.afterSave ? "since your last save" : "this turn";
  return `Failed edit ${x.n}, on ${x.edit.file}, ${since}: ${WHY[x.edit.error]}. Its change is not in the folder.`;
}

export function failedEditText(x: LedgerEntry): string {
  return `${failedEditSaid(x)} Redo it, or add it to notDone with on: "failed edit ${x.n}".`;
}
