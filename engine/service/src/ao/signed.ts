// Whose name a save's new comments carry, where it is not the one ao signs by default: a note the agent means for the
// person it works for goes out as another's where the save marks that other's changes under their name.
import { plural } from "@agentic-office/contracts/view";
import { DEFAULT_LIMITS, openPackage, readDocument } from "../core/index.ts";

/** How many comments and replies of `author` a file holds; none of a file the package reader refuses. */
function heldBy(bytes: Uint8Array, author: string): { readonly comments: number; readonly replies: number } {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  const all = opened.ok ? [...readDocument(opened.doc).comments.values()] : [];
  const mine = all.filter((c) => c.author === author);
  const comments = mine.filter((c) => c.replyTo === null).length;
  return { comments, replies: mine.length - comments };
}

/** The receipt's line of a save from `was` to `now` as `author`; `usual`: the name ao signs by default. */
export function signedSaid(
  was: Uint8Array,
  now: Uint8Array,
  author: string,
  usual: string,
): string[] {
  if (author === usual) return [];
  const [before, after] = [heldBy(was, author), heldBy(now, author)];
  const comments = Math.max(0, after.comments - before.comments);
  const replies = Math.max(0, after.replies - before.replies);
  if (comments + replies === 0) return [];
  const made = [
    ...(comments > 0 ? [plural(comments, "new comment")] : []),
    ...(replies > 0 ? [comments > 0 ? plural(replies, "reply", "replies") : plural(replies, "new reply", "new replies")] : []),
  ].join(" and ");
  const other =
    comments > 0
      ? `To sign a comment with another name, write its ↳ line again without its number and "by ${author}", as ↳ comment on "...": ..., and save with`
      : "To sign one with another name, take this save back (ao undo) and write it again in a save with";
  return [
    `${made} ${comments + replies === 1 ? "is" : "are"} signed "${author}", as --author asked. ${other} --author "<name>" ("${usual}" is ao's own).`,
  ];
}
