// The folder's checker, beside the engine's in the one repair message: folder.unsaved when the folder holds changes
// no save landed, and folder.edit_failed for each failed edit still open, each with a doc_save to send. A save after
// the closing one applies, so edits made after it are a finding too.
import type {
  ClaimedChange,
  ClaimedGap,
  DocTurnCheck,
  DocTurnFinding,
  FinishInput,
} from "@agentic-office/contracts";
import type { FolderChange, FolderStatement, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { lineOf } from "../docx/plan/index.ts";
import { excerpts, renderSave } from "../results/index.ts";
import { failedEditText, type LedgerEntry } from "./ledger.ts";
import { STOP_CLAIM, stopped } from "./problems.ts";
import { readFolder, type ReadDoc } from "./read.ts";
import type { SessionState } from "./types.ts";

export const FOLDER_CHECKER = "documents.folder";
/** About the most one result holds. */
const BUDGET = 16_000;

const finding = (
  statement: FolderStatement,
  text: string,
  input: FinishInput | null,
): DocTurnFinding => ({
  checker: FOLDER_CHECKER,
  severity: "hard",
  subject: statement.kind,
  statement: text,
  fix: input === null ? null : { tool: "doc.save", input: { ...input } },
  data: statement,
});

/** A phrase of a line's words now, as a claim names them. */
const phrase = (text: string): string => {
  const cut = text.slice(0, 60);
  const space = cut.lastIndexOf(" ");
  return text.length <= 60 || space < 20 ? cut : cut.slice(0, space);
};

/** A line's words as typed, its anchor taken off: what a claim of a format change quotes. */
const typed = (d: ReadDoc, at: LineAt): string =>
  (d.agent.get(at.file)?.split("\n")[at.line - 1] ?? "").replace(/^\{[0-9a-z]{6}\} /u, "");

/** The ↳ forms: a review or a comment leaves its block's text, or takes out a rejected insertion. */
const ATTACHED: ReadonlySet<DocOp["op"]> = new Set([
  "review_revisions",
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
]);

/**
 * What a claim of a ↳ change quotes: its block's text after the change, never the ↳ line. The longest run of the
 * text outside its objects and pending insertions, which any decision leaves.
 */
function kept(d: ReadDoc, anchor: AnchorId): string {
  const b = d.doc.base.blocks.get(anchor)?.block;
  if (b === undefined || !("text" in b)) return "";
  let runs = b.text.split(/⟦[^⟦⟧]*⟧/u);
  for (const p of b.pending)
    if (p.kind === "insertion" && p.text !== "") runs = runs.flatMap((x) => x.split(p.text));
  return runs.map((x) => x.trim()).reduce((a, x) => (x.length > a.length ? x : a), "");
}

const atKey = (at: LineAt): string => `${at.file}:${at.line}`;

/**
 * The lines the save writes again as new blocks under the anchor they carry: a moved line, and a line made a row
 * of a new table. Each is claimed by that anchor with its new words, never by "+" as well.
 */
function carried(d: ReadDoc): {
  readonly at: ReadonlySet<string>;
  readonly now: Map<string, string>;
} {
  const at = new Set<string>();
  const now = new Map<string, string>();
  for (const n of d.notes) {
    if (n.note !== "moved_as_delete_insert" && n.note !== "row_from_line") continue;
    const l = d.lines.get(n.at.file)?.find((x) => x.at.line === n.at.line);
    if (l === undefined || l.kind === "attach" || l.kind === "fixed" || l.anchor === "new")
      continue;
    at.add(atKey(n.at));
    const words =
      l.kind === "row" ? tokensMatchText(l.cells[0]?.[0] ?? []) : tokensMatchText(l.text);
    now.set(l.anchor, phrase(words));
  }
  return { at, now };
}

/** One change as the claim names it: its line's anchor, "+" for a new line, "" for a deletion. */
function claimed(d: ReadDoc, c: FolderChange): ClaimedChange[] {
  const line = (a: string): string => d.doc.heldBy.get(a as never) ?? a;
  const summary = "…";
  const carry = carried(d);
  switch (c.c) {
    case "text":
      return [
        { anchor: line(c.anchor), now: phrase(excerpts(c.before, c.after)[0]?.now ?? ""), summary },
      ];
    case "inserted":
      return c.blocks.flatMap((b, j) =>
        carry.at.has(atKey(c.at[j] ?? { file: "", line: 0 }))
          ? []
          : [
              {
                anchor: "+",
                now: phrase(b.text ?? b.cells?.[0] ?? b.rows?.[0]?.[0] ?? ""),
                summary,
              },
            ],
      );
    case "deleted":
      return [...new Set(c.anchors.map(line))].map((anchor) => ({
        anchor,
        now: carry.now.get(anchor) ?? "",
        summary,
      }));
    case "rows":
      return [
        {
          anchor: c.change === "added" ? "+" : line(c.table),
          now: phrase(c.cells[0] ?? ""),
          summary,
        },
      ];
    case "column":
      return [{ anchor: line(c.table), now: "", summary }];
    case "format": {
      const now = c.ops.some((op) => ATTACHED.has(op.op)) ? kept(d, c.anchor) : typed(d, c.at);
      return [{ anchor: line(c.anchor), now: phrase(now), summary }];
    }
    case "moved":
      return [{ anchor: line(c.anchor), now: "", summary }];
  }
}

/** The claim a dry save of the folder makes: one change per line, deduplicated. */
export function dryClaim(docs: readonly ReadDoc[]): FinishInput {
  const seen = new Set<string>();
  const changes = docs
    .flatMap((d) => d.changes.flatMap((c) => claimed(d, c)))
    .filter((c) => {
      const key = c.anchor === "+" ? `+${c.now}` : c.anchor;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  return { outcome: "edited", changes };
}

const linesText = (at: readonly LineAt[]): string => {
  const files = [...new Set(at.map((a) => a.file))];
  return files
    .map((f) => {
      const ns = [...new Set(at.filter((a) => a.file === f).map((a) => a.line))].sort(
        (x, y) => x - y,
      );
      return `${f} ${ns.length === 1 ? "line" : "lines"} ${ns.join(", ")}`;
    })
    .join("; ");
};

function unsaved(st: SessionState, docs: readonly ReadDoc[]): DocTurnFinding | null {
  const changes = docs.flatMap((d) => d.changes);
  const problems = docs.flatMap((d) => d.problems);
  if (changes.length === 0 && problems.length === 0) return null;
  const at = [...changes.map(lineOf), ...problems.flatMap((p) => (p.at === null ? [] : [p.at]))];
  const n = changes.length + problems.length;
  const last = st.lastRefused;
  const statement: FolderStatement = {
    kind: "folder.unsaved",
    at: at.length === 0 ? [{ file: "body.md", line: 1 }] : at,
  };
  // After a fault the one step left is the closing claim the refusal named, never a claim of the refused lines.
  if (stopped(last))
    return finding(
      statement,
      `A fault in ao refused your last doc_save, and nothing was saved: ${linesText(at)}. Now ${STOP_CLAIM}, then reply.`,
      { outcome: "declined", why: "not_possible_with_tools", text: "…" },
    );
  const text =
    last !== null && last.length > 0
      ? `These changes failed ao's checks and were not saved: ${linesText(at)}.\n${last.map((f) => renderSave(f, BUDGET)).join("\n")}`
      : `Your folder holds ${n === 1 ? "1 change" : `${n} changes`} that ${n === 1 ? "was" : "were"} never saved: ${linesText(at)}. Nothing reached the document.`;
  return finding(statement, text, changes.length === 0 ? null : dryClaim(docs));
}

function failed(open: readonly LedgerEntry[], base: FinishInput): DocTurnFinding {
  const gaps: ClaimedGap[] = open.map((x) => ({
    what: `the change of failed edit ${x.n}`,
    why: "the edit failed",
    on: `failed edit ${x.n}`,
  }));
  const statement: FolderStatement = { kind: "folder.edit_failed", edits: open.map((x) => x.edit) };
  return finding(statement, open.map(failedEditText).join("\n"), {
    ...base,
    notDone: [...(base.notDone ?? []), ...gaps],
  });
}

function afterFault(docs: readonly ReadDoc[]): string[] {
  const at = docs.flatMap((d) => [
    ...d.changes.map(lineOf),
    ...d.problems.flatMap((p) => (p.at === null ? [] : [p.at])),
  ]);
  return at.length === 0
    ? []
    : [`folder.unsaved: ${linesText(at)} a fault in ao refused, and not saved`];
}

export async function folderCheck(st: SessionState): Promise<DocTurnCheck> {
  const report = (findings: DocTurnFinding[], end: string[] = []): DocTurnCheck => ({
    findings,
    checked: ["folder"],
    notChecked: [],
    end,
  });
  const docs: ReadDoc[] = [];
  for (const d of st.docs) docs.push(await readFolder(st, d));
  if (st.closed && st.unwritten) return report([], afterFault(docs));
  const findings: DocTurnFinding[] = [];
  const u = unsaved(st, docs);
  if (u !== null) findings.push(u);
  const open = st.ledger.open();
  const claim = st.last.find((f) => f.claim !== null)?.claim ?? null;
  const dry = dryClaim(docs);
  const base: FinishInput =
    (dry.changes ?? []).length > 0
      ? dry
      : (claim ?? { outcome: "no_change", why: "already_satisfied" });
  if (open.length > 0) findings.push(failed(open, base));
  return report(findings);
}
