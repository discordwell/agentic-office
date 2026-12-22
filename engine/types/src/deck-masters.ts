// The deck ops on what the masters and layouts draw under the slides: a picture added to a master, one of its own
// pieces changed, and the words they draw.
import type { Box } from "./deck.ts";
import type { AnchorId, FileId } from "./ids.ts";

/**
 * A picture from a file of the session, in front of a master's other pieces, so every slide whose layout shows its
 * master's pieces draws it. `masters`: every master of the deck, or those of these labels.
 */
export interface AddMasterPicture {
  readonly op: "add_master_picture";
  readonly image: FileId;
  readonly alt: string;
  /** The box it is fitted into at its own aspect. */
  readonly box: Box;
  readonly masters: "all" | readonly string[];
}

/** A master's own pieces, one picture as each master holds it: a new box, a new alt text, or all of them deleted. */
export interface EditMasterPiece {
  readonly op: "edit_master_piece";
  /** Anchors of core/pieces/master-pieces.ts. */
  readonly pieces: readonly AnchorId[];
  readonly box?: Box;
  readonly alt?: string;
  readonly remove?: true;
}

/** A picture the layouts draw, on each that does: another image, another alt text, or neither, which takes it off. */
export interface SetDrawnPicture {
  readonly op: "set_drawn_picture";
  /** An anchor of core/pieces/drawn-pictures.ts. */
  readonly picture: AnchorId;
  readonly image?: FileId;
  readonly alt?: string;
}

/** The words the masters and layouts draw beside their placeholders: every paragraph of theirs that reads `was`. */
export interface SetDrawnWords {
  readonly op: "set_drawn_words";
  readonly was: string;
  /** "" takes the words off. */
  readonly words: string;
}
