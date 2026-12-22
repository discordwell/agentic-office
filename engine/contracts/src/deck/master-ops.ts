// The schemas of the ops on what a slide master draws under its slides (types/src/deck-masters.ts).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AddMasterPicture, EditMasterPiece, SetDrawnPicture, SetDrawnWords } from "@agentic-office/types";
import { AnchorIdSchema, FileIdSchema, opt } from "../schemas.ts";
import { BoxSchema } from "./model-values.ts";

export const AddMasterPictureSchema: Schema<AddMasterPicture> = z.strictObject({
  op: z.literal("add_master_picture"),
  image: FileIdSchema,
  alt: z.string().min(1),
  box: BoxSchema,
  masters: z.union([z.literal("all"), z.array(z.string()).min(1)]),
});
export const EditMasterPieceSchema: Schema<EditMasterPiece> = z.strictObject({
  op: z.literal("edit_master_piece"),
  pieces: z.array(AnchorIdSchema).min(1),
  box: opt(BoxSchema),
  alt: opt(z.string()),
  remove: opt(z.literal(true)),
});
export const SetDrawnPictureSchema: Schema<SetDrawnPicture> = z.strictObject({
  op: z.literal("set_drawn_picture"),
  picture: AnchorIdSchema,
  image: opt(FileIdSchema),
  alt: opt(z.string()),
});
export const SetDrawnWordsSchema: Schema<SetDrawnWords> = z.strictObject({
  op: z.literal("set_drawn_words"),
  was: z.string().min(1),
  words: z.string(),
});
