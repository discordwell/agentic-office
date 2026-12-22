// What a person would see of a piece beyond its words and box: a crop, an autofit that is set, a build, a turn, a
// hidden piece, text no viewer sees, and a piece kept read only. Text off the slide or invisible prints in every arm,
// because it is the data notice's safety line, not a layout flag; with geometry flags on, the off-slide flag says it
// already.
import type { OpenDocument } from "@agentic-office/contracts";
import { cropWords } from "../pml/crop.ts";
import type { BodyProps, DeckModel, PieceModel, SlideModel } from "../pml/index.ts";
import { printedPart, printWords } from "../pdf/pictures/index.ts";
import { pieceLink } from "./text.ts";

function autofitFact(own: BodyProps["autofit"] | undefined): string[] | null {
  if (own === undefined || own === null) return null;
  if (own.kind === "none") return ["autofit off"];
  if (own.kind === "shrink")
    return [
      own.fontScale !== null && own.fontScale < 100
        ? `shrinks text to fit, now ${own.fontScale}%`
        : "shrinks text to fit",
    ];
  return null;
}

function buildFact(slide: SlideModel, p: PieceModel): string | null {
  const builds = slide.timing?.builds.filter((b) => b.spid === p.fileId) ?? [];
  if (builds.some((b) => b.build === "p")) return "builds one bullet at a time";
  if (builds.length > 0) return "builds in steps";
  const animated = slide.timing?.effects.some((e) => e.targets.some((t) => t.spid === p.fileId));
  return animated === true ? "animated" : null;
}

/** What a picture's line says of its file's colours, where they are print colours. */
function colourFact(doc: OpenDocument, p: PieceModel): string[] {
  const media = p.picture?.media ?? null;
  const inks = media === null ? null : printedPart(doc, media);
  return inks === null ? [] : [printWords(inks)];
}

/** How much of its image a picture's frame shows, where that is under half of a side. */
function littleShown(p: PieceModel): string[] {
  if (p.picture === null) return [];
  const { l, t, r, b } = p.picture.crop;
  const [wide, high] = [100_000 - l - r, 100_000 - t - b].map((x) => Math.round(x / 1_000)) as [number, number];
  const little = [...(wide < 50 ? [`${wide}% of its width`] : []), ...(high < 50 ? [`${high}% of its height`] : [])];
  return little.length === 0 ? [] : [`cropped to the frame, which shows ${little.join(" and ")}`];
}

function frameFacts(p: PieceModel, body: BodyProps): string[] {
  const crop = p.picture === null ? null : cropWords(p.picture.crop);
  const text = p.text !== null;
  return [
    ...(crop === null ? [] : [crop]),
    ...littleShown(p),
    ...(p.table !== null && !p.table.flags.firstRow ? ["no header row marked"] : []),
    ...(p.picture?.linked === true ? ["linked, not embedded"] : []),
    ...(autofitFact(p.text?.bodyPr.autofit) ?? []),
    ...(text && body.vert !== null && body.vert !== "horz" ? ["vertical text"] : []),
    ...(text && body.warp !== null ? ["WordArt"] : []),
  ];
}

/** Text a viewer does not see on this piece: off the slide, which the off-slide flag says with flags on, or invisible. */
function unseenFacts(deck: DeckModel, slide: SlideModel, path: readonly number[], flags: boolean) {
  return deck.hidden.flatMap((h) => {
    if (!("piece" in h) || h.slide !== slide.key || h.piece.join() !== path.join()) return [];
    if (h.kind === "off_slide_text")
      return flags ? [] : ["wholly off the slide; a viewer never sees it"];
    if (h.kind === "invisible_text")
      return [h.why === "under_4pt" ? "text under 4 pt" : "text in its own fill colour"];
    return [];
  });
}

export function pieceFacts(
  doc: OpenDocument,
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
  geometryFlags: boolean,
  body: BodyProps,
): string[] {
  const build = buildFact(slide, p);
  const link = pieceLink(doc, slide.part, p);
  return [
    ...colourFact(doc, p),
    ...frameFacts(p, body),
    ...(link === null ? [] : [`link ${link}`]),
    ...(build === null ? [] : [build]),
    ...(p.rotation === 0 ? [] : [`turned ${Math.round(p.rotation * 10) / 10}°`]),
    ...(p.hidden ? ["hidden"] : []),
    ...(p.alternate ? ["read only"] : []),
    ...unseenFacts(deck, slide, path, geometryFlags),
  ];
}
