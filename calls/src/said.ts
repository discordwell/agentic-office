// What ao says of a line, as a sentence for a program: its words are written for an agent with the document's folder
// open, who has files of lines and ↳ lines to write, a next save to make and a person to tell. A call has none of these.
import type { RefusalReason } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { reasonLines } from "@agentic-office/contracts/results";
import { problemText } from "@agentic-office/service/ao";
import type { Laid } from "./layout.ts";
import { chartKeptSaid } from "./objects/chart-asked.ts";
import type { Refusal } from "./types.ts";

const NEW_NOTE = "A new note is an edit of its own: { footnote: line, text, on } or { endnote: line, text, on }, with the words its mark stands after";
const IN_A_CALL: readonly (readonly [RegExp, string])[] = [
  [/\bA new note is \[\^[^\]]*\] right after its words in the body, and a line \[\^[^\]]*\]: its words in notes\.md/gu, NEW_NOTE],
  [/\bA new note is a line \[\^N\]: its words, N a number no note has, with \[\^N\] right after its words in the body/gu, NEW_NOTE],
  [/\bA (?:footnote|endnote)(?: \d+)? is not text, and a save cannot add one\b/gu, NEW_NOTE],
  [/\bA picture is not text, and a save cannot add one\b/gu, "A new picture goes in with { after, picture }, and one of the file is moved by taking its line out and putting the same text in after another"],
  [/ To keep its point, add it again on kept words, or say it in your reply\.?/gu, ""],
  [/,? and say in your reply that ((?:they|it) (?:are|is)|their link is) (\w+(?: off)? in Word)/gu, "; $1 $2"],
  [/,? (?:and|or) (?:tell the user|name it in notDone|say (?:so )?in your reply)\b[^:;.]*/gu, ""],
  [/: say in your reply that they are changed in Word/gu, "; they are changed in Word"],
  // Where a line stands in the folder's files is no place in the document.
  [/ was moved: it is now after (?:line \d+|the start of the file)\./gu, " was moved."],
  [/ back after line \d+(?: of \S+\.md)?/gu, " back where it was"],
  [/\bin a save without --track\b/gu, "in a call with `tracked: false`"],
  [/, or keep your edit and leave the change pending/gu, ", or make the edit in a call of its own"],
  [/\bwrite ↳ (?:your )?accept .*? under it in this save\b/gu, "`accept` it in this call"],
  [/ on (?:its|that) ↳ line/gu, ""],
  [/\bthose ↳ lines\b/gu, "those changes"],
  [/\b[Aa] ↳ line\b/gu, "a tracked change"],
  [/\b(?:the|its|this) ↳ line\b/gu, "it"],
  [/\bits line in notes\.md\b/gu, "its line among the notes"],
  [/\b(?:in|of) the line in body\.md\b/gu, "of the line"],
  [/\bin notes\.md\b/gu, "among the notes"],
  [/\bnotes\.md\b/gu, "the file"],
  [/, and save; header-footer\.md then shows its lines, a copy to edit/gu, "; the file given back then has its lines, a copy to edit"],
  [/\bheader-footer\.md\b/gu, "the headers and footers"],
  [/, or space its style on its line in styles\.md/gu, ""],
  [/\bbody\.md\b/gu, "the body"],
  [/\b[Ss]tyles\.md\b/gu, "the file's styles"],
  [/(?:,|:) (?:save|then save)(?:, and|, then|,| and) (?:then )?/gu, ", and in a later call "],
  [/ and save, and then /gu, ", and in a later call "],
  [/\bsave (it|this one|them) (?:first, then)\b/gu, "make $1 in a call of its own first, then"],
  [/\bfix that (\w+) and save again\b/gu, "mend that $1"],
  [/\bsave it (alone|in )/gu, "make it $1"],
  [/\bsave the lines in /gu, "make the edits in "],
  [/\bSave your lines in /gu, "Make the edits in "],
  [/\bsave the other lines, then this one\b/gu, "make the other edits, then this one"],
  [/, a fault of the save and not of the line\b/gu, ", a fault of ao and not of the edit"],
  [/\bwhich is the save's fault and not the line's\b/gu, "which is a fault of ao and not of the edit"],
  [/\bthe save's own check\b/gu, "ao's own check"],
  [/\b(?:the|your) folder\b/gu, "the document"],
  [/\b(this|This|one|a|A|a tracked) save\b/gu, "$1 call"],
  [/\byour save\b/gu, "this call"],
  [/\bthe save that\b/gu, "the call that"],
  [/\bthe rest of the save\b/gu, "the rest of the call"],
  [/\bthe next save\b/gu, "a later call"],
  [/\bthis same save\b/gu, "this call"],
  [/(, and in a later call [^:;.]*?) in a later call\b/gu, "$1"],
  [/\b(?:the|The) save\b/gu, "ao"],
  [/^\{(\w+)\} was moved(?:: it is now after [^.]*)?\. A call cannot move this line, since (.*): put it back [^,:]*, (?:and|or) (.*)$/gu, "The line $1 cannot be moved, since $2: $3"],
  [/, which a (?:new line|row written anew) cannot hold: save the move in a call with `tracked: false`/gu, ", which no tracked move can hold: move it with `tracked: false`"],
];

/** A sentence of ao's words. */
export function sentence(words: string): string {
  const said = IN_A_CALL.reduce((t, [from, to]) => t.replace(from, to), words);
  return `${said.charAt(0).toUpperCase()}${said.slice(1)}${/[.!?]$/u.test(said) ? "" : "."}`;
}

/** An edit that is refused for what ao would have made of it. `check`: what found it, for a report of the fault. */
export const faultSaid = (check: string | null): string =>
  `With this edit the file would not pass ao's own check of it${check === null ? "" : ` (${check})`}. That is a fault of ao and not of the edit, which was left out.`;

/** What a refusal of the core says to a caller where it is not in the words of the folder's. */
function reasonSaid(r: RefusalReason, lines: readonly Laid[]): string | null {
  switch (r.code) {
    case "core_fault":
      if (/^readback: the line's \[tag\]/u.test(r.id))
        return "Before its words this line has a [ ] that says where it stands: write that part as `read` gives it.";
      // A typed number that would become an item's of the list beside it is the text's to mend, not a fault.
      return /^readback: joins the list\b/u.test(r.id) ? null : faultSaid(r.id);
    case "overlaps_foreign_revision": {
      const { key, kind, author, text } = r.revision;
      const id = key.slice("rev:".length);
      const change = lines.flatMap((l) => l.pending).find((p) => p.id.split("+").includes(id))?.id ?? id;
      const words = text === "" ? "" : `, "${text}"`;
      return `It would rewrite a tracked change that nobody has decided yet (${change}, a pending ${kind.replaceAll("_", " ")} by ${author === "" ? "no author" : author}${words}): \`accept\` or \`reject\` it in a call before this one, or leave the line as it is.`;
    }
    case "opaque_target": {
      const what = r.construct.startsWith("control") ? "a content control round whole paragraphs" : r.construct.startsWith("drawing") ? "a picture or a drawing" : "an object";
      return `It would take ${what} along (${r.anchor}), which no call takes out: leave that part of the document, or take the object out in Word first.`;
    }
    case "chart_not_editable":
      return chartKeptSaid(r);
    case "protected_part":
      return r.part === "restricted_editing"
        ? "The file restricts editing, and a call writes no header or footer in such a file: its body and its pages can be changed, and the headers and footers once the restriction is taken off in Word."
        : null;
    case "revision_not_found":
      return "The file gives this tracked change no id of its own, so a call cannot decide it: accept or reject it in Word.";
    case "stale_target":
    case "anchor_not_found":
    case "batch_overlap":
      return "Another edit of this call changes the same place: make this one in a later call, on the file given back.";
    case "invalid_input": {
      const [first] = r.issues;
      return first === undefined ? null : `It asks for what cannot be: ${first.problem}. What can be: ${first.expected}.`;
    }
    default:
      return null;
  }
}

/** A refusal of the core by itself, of an edit that is of no line's words. */
export const reasonOf = (r: RefusalReason, lines: readonly Laid[]): Pick<Refusal, "code" | "said"> => ({
  code: r.code,
  said: reasonSaid(r, lines) ?? sentence((reasonLines(r)[0]?.text ?? r.code).replace(/^[a-z_]+: /u, "")),
});

/** Why the save refused an edit. `named`: the lines of the file that the edit names, or that go with them; `lines`: all. */
export function problemSaid(p: FolderProblem, named: readonly Laid[], lines: readonly Laid[]): string {
  const pending = named.flatMap((l) => l.pending.map((x) => x.id));
  if ((p.reason?.code !== "overlaps_foreign_revision" && !/ write ↳ accept /u.test(p.said)) || pending.length === 0)
    return (p.reason === null ? null : reasonSaid(p.reason, lines)) ?? sentence(problemText(p) ?? p.said);
  const [change, it] = pending.length === 1 ? ["a tracked change", "it"] : ["tracked changes", "each of them"];
  return `The words hold ${change} that nobody has decided yet (${pending.join(", ")}): \`accept\` or \`reject\` ${it} in a call before this one, or leave the line as it is.`;
}
