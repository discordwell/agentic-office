// Where a new block goes in reading order (core/anchors/inherit.ts places it by these): after a block, first in a
// cell, or at the body's start; and the refusal for a block of the wrong kind at an anchor.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import { pathKey } from "../projection/model.ts";
import { found, refuse, type Found, type Target } from "./targets.ts";

export function anchorAtPath(t: Target, path: readonly number[]): AnchorId | null {
  const key = pathKey(t.block.scope, path);
  const i = t.story.story.blocks.findIndex((b) => pathKey(b.scope, b.path) === key);
  return i < 0 ? null : (t.story.anchors[i] ?? null);
}

/**
 * Where a new block goes. `into`: first in that block, a cell; else after `after`, or where that is null at the start of
 * the body, or of the header or footer `top`.
 */
export interface Place {
  readonly after: AnchorId | null;
  readonly into: AnchorId | null;
  readonly top?: StoryScope;
}
/** What an effect says of it (OpEffect.inserted). */
export const placeSaid = ({ into, top }: Place): { readonly firstIn?: AnchorId; readonly story?: StoryScope } =>
  into !== null ? { firstIn: into } : top === undefined ? {} : { story: top };

/**
 * Where a new block placed before `t` goes: after the block before it in its container, first in its cell when it
 * starts one, or at the body's start. A paragraph that shows only a floating picture has no anchor: the picture's
 * unit stands for it, whether the new block goes before it or after it.
 */
export function placeBefore(t: Target): Found<Place> {
  const held = t.block.source.k === "object" || t.block.source.k === "sect";
  const path = held ? t.block.path.slice(0, -1) : t.block.path;
  const j = path.at(-1) ?? 0;
  if (j === 0 && path.length > 1) {
    const cell = anchorAtPath(t, path.slice(0, -1));
    if (cell !== null) return found({ after: null, into: cell });
  }
  if (j === 0) return found({ after: null, into: null, ...(t.block.scope === "body" ? {} : { top: t.block.scope }) });
  const before = [...path.slice(0, -1), j - 1];
  const anchor = anchorAtPath(t, before) ?? anchorAtPath(t, [...before, 0]);
  if (anchor !== null) return found({ after: anchor, into: null });
  return refuse({ code: "opaque_target", anchor: t.anchor, construct: "drawing.floating" });
}

/** The refusal for a block of the wrong kind at this anchor: `field` names what it takes. */
export function notText(t: Target, field: string, expected: string): RefusalReason {
  return {
    code: "invalid_input",
    issues: [
      {
        path: field,
        problem: `{${t.anchor}} is a ${t.block.kind}, which takes no ${field === "cells" ? "paragraph" : field}`,
        expected,
        didYouMean: null,
      },
    ],
  };
}
