// A deck version's anchor map in the sidecar, beside the version and never in the file, so every session that opens
// the version, the scripted person's among them, names its units alike. A stored map comes back as a deck's only when
// every entry is a deck's.
import type { DocSidecarStore } from "@agentic-office/contracts";
import type {
  AnchorMap,
  AnyAnchorEntry,
  DeckAnchorEntry,
  VersionId,
} from "@agentic-office/types";

const isDeckEntry = (e: AnyAnchorEntry): e is DeckAnchorEntry => e.format === "pptx";

const deckMap = (
  stored: AnchorMap<AnyAnchorEntry> | undefined,
): AnchorMap<DeckAnchorEntry> | undefined =>
  stored?.entries.every(isDeckEntry) === true
    ? { entries: stored.entries.filter(isDeckEntry), retired: stored.retired }
    : undefined;

export const storedDeckMap = async (
  sidecar: DocSidecarStore,
  version: VersionId,
): Promise<AnchorMap<DeckAnchorEntry> | undefined> => deckMap(await sidecar.anchorMap(version));

/** The anchors of the deck's last known version, for one from outside. */
export const lastDeckMap = async (
  sidecar: DocSidecarStore,
): Promise<AnchorMap<DeckAnchorEntry> | undefined> => deckMap(await sidecar.lastAnchors?.());

export function storeDeckMap(
  sidecar: DocSidecarStore,
  version: VersionId,
  map: AnchorMap<DeckAnchorEntry>,
): Promise<void> {
  return sidecar.putAnchorMap(version, map);
}
