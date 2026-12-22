// Policy on the document reaches editability here, after the view: the view of a document is cached per document
// and holds no policy, so one view serves every policy (core/projection/view.ts).
import type {
  ApplyContext,
  Editability,
  ProtectedPart,
  ViewContext,
} from "@agentic-office/contracts";
import type { FileId, StoryScope } from "@agentic-office/types";
import type { StoryView } from "./model.ts";

/** The part a protected header or footer names in its refusal: the document's own lock first (lock.ts). */
export function storyPart(story: StoryView): ProtectedPart {
  return story.lock ?? (story.scope.startsWith("ftr") ? "footer" : "header");
}

/** A header or footer the policy protects is protected_part in every block. Notes have no protected part. */
export function editabilityOf(
  e: Editability,
  scope: StoryScope,
  parts: readonly ProtectedPart[],
): Editability {
  const part = scope.startsWith("hdr") ? "header" : scope.startsWith("ftr") ? "footer" : null;
  return part !== null && parts.includes(part) ? { edit: false, why: "protected_part" } : e;
}

/**
 * Whether the document or the policy closes the words of the story's text boxes. A letterhead's lock leaves them open:
 * its box is the words it shows.
 */
export const shutBox = (story: StoryView, parts: readonly ProtectedPart[]): boolean =>
  story.lock === "restricted_editing" || !editabilityOf({ edit: true }, story.scope, parts).edit;

export function viewParts(view: ViewContext): readonly ProtectedPart[] {
  return view.policy.protectedParts(view.file);
}

export function applyParts(ctx: ApplyContext): readonly ProtectedPart[] {
  return ctx.policy.protectedParts(ctx.file ?? ("" as FileId));
}
