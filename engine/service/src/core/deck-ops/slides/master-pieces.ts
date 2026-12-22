// A slide master's own pieces: a picture added in front of them, on every master or those named, so every slide whose
// layout shows its master's pieces draws it, a slide added later too; and a piece there moved, sized, given alt text
// or deleted. One image is one media part however many masters draw it. A layout that hides its master's pieces is
// left as it is. The words of a master's text box are not written here.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddMasterPicture, EditMasterPiece } from "@agentic-office/types";
import { dropUnnamed } from "../../deck-write/unnamed-rels.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import {
  fitted,
  imageFile,
  mediaFor,
  nameOfFile,
  picturePrefixes,
  pictureXml,
} from "../../deck-write/picture-file.ts";
import { relType } from "../../deck-write/parts.ts";
import { masterPieces } from "../../pieces/master-pieces.ts";
import type { MasterModel, PieceModel } from "../../pml/index.ts";
import { kid, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { pieceSplices } from "../look/write-pieces.ts";
import { fault, type SlideChain } from "./chain.ts";
import { frontOf } from "./layout-write.ts";
import { invalid, masterLabelled } from "./resolve.ts";

const quoted = (names: readonly string[]): string => names.map((n) => `"${n}"`).join(", ");

function mastersNamed(
  masters: readonly MasterModel[],
  op: AddMasterPicture,
  index: number,
): MasterModel[] | RefusalReason {
  if (op.masters === "all") return [...masters];
  const out: MasterModel[] = [];
  for (const label of op.masters) {
    const m = masterLabelled(masters, label);
    if (m === null)
      return invalid(
        `ops[${index}].masters`,
        `no master is labelled "${label}"`,
        `one of ${quoted(masters.map((x) => x.label))}`,
      );
    if (!out.includes(m)) out.push(m);
  }
  return out;
}

export function addMasterPicture(
  chain: SlideChain,
  op: AddMasterPicture,
  index: number,
): RefusalReason | null {
  const { deck, doc } = chain.state;
  const on = mastersNamed(deck.masters, op, index);
  if (!Array.isArray(on)) return on;
  const img = imageFile(chain.ctx.images, op.image);
  if ("code" in img) return img;
  const plan = chain.plan();
  const media = mediaFor(doc, plan, chain.used(), img);
  const box = fitted(op.box, img.px);
  for (const m of on) {
    const t = plan.tokens(m.part);
    const prefixes = picturePrefixes(t);
    if (prefixes === null) return fault(`prefixes of ${m.part}`);
    const rel = plan.relate(m.part, relType("image"), { part: media });
    const at = frontOf(t);
    const picture = { id: topShapeId(t, kid(t, t.root, "cSld", P)) + 1, name: nameOfFile(img.name), alt: op.alt, rel, box, ph: null, userDrawn: true as const };
    plan.splice(m.part, { from: at, to: at, text: pictureXml(prefixes, picture) });
  }
  const s = chain.step(plan);
  if (!s.ok) return s.reason;
  chain.said.push(`picture "${img.name}" on master ${quoted(on.map((m) => m.label))}`);
  return null;
}

/** Whether an animation or a connector of the master names a shape id of the piece. */
function heldElsewhere(t: XmlTokens, p: PieceModel): boolean {
  const ids = (x: PieceModel): number[] => [x.fileId, ...x.children.flatMap(ids)];
  const { from, to } = elementRange(t, p.src.token);
  const rest = t.source.slice(0, from) + t.source.slice(to);
  return ids(p).some((id) =>
    new RegExp(`\\sspid="${id}"|<(?:\\w+:)?(?:st|end)Cxn\\s[^>]*\\bid="${id}"`, "u").test(rest),
  );
}

function pieceEdits(t: XmlTokens, p: PieceModel, op: EditMasterPiece): XmlSplice[] {
  if (op.remove === true) return [{ ...elementRange(t, p.src.token), text: "" }];
  const { box, alt } = op;
  const moved =
    box !== undefined &&
    (["x", "y", "w", "h"] as const).some((k) => p.xfrm === null || p.box[k] !== box[k]);
  return pieceSplices(t, {
    piece: p,
    ...(moved ? { xfrm: { x: box.x, y: box.y, cx: box.w, cy: box.h } } : {}),
    ...(alt === undefined || alt === (p.alt ?? "") ? {} : { alt }),
  });
}

/** Why the piece cannot be written, or null. */
function refusedPiece(t: XmlTokens, p: PieceModel, op: EditMasterPiece): string | null {
  if (p.alternate) return `"${p.name}" is one of two ways the file draws it and is read only`;
  if (op.remove === true && heldElsewhere(t, p))
    return `an animation or a line of the master holds on to "${p.name}"`;
  return null;
}

export function editMasterPiece(
  chain: SlideChain,
  op: EditMasterPiece,
  index: number,
): RefusalReason | null {
  const all = masterPieces(chain.state.deck);
  const plan = chain.plan();
  let edits = 0;
  for (const [k, anchor] of op.pieces.entries()) {
    const at = `ops[${index}].pieces[${k}]`;
    const hit = all.find((x) => x.anchor === anchor);
    if (hit === undefined)
      return invalid(at, `no master holds a piece {${anchor}}`, "an anchor of a master's own piece");
    const { part } = hit.master;
    const t = plan.tokens(part);
    const no = refusedPiece(t, hit.piece, op);
    if (no !== null) return invalid(at, no, "another piece of the master");
    const splices = pieceEdits(t, hit.piece, op);
    for (const s of splices) plan.splice(part, s);
    if (op.remove === true) dropUnnamed(plan, part, splices);
    edits += splices.length;
  }
  if (edits === 0) return { code: "no_change", index, why: "already_formatted" };
  const s = chain.step(plan);
  return s.ok ? null : s.reason;
}
