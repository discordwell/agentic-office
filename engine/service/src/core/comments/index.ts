// Comments: add, reply and resolve as operations, written across the comment parts, and the threads the checks,
// the guard and the card compare. Comments are not revisions.
export { resolveComment, type CommentPlan } from "./resolve.ts";
export { writeComments, type CommentsWritten } from "./write.ts";
export {
  boundOf,
  commentFacts,
  declaredComments,
  listedSets,
  listedUnder,
  rootOf,
  threadOf,
  type CommentFact,
} from "./threads.ts";
export { struckRanges, wordsOverLines } from "./visible.ts";
export { DURABLE_LIMIT, PARA_LIMIT } from "./ids.ts";
export { signerOf } from "./look.ts";
