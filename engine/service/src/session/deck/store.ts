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

export async function storedDeckMap(
  sidecar: DocSidecarStore,
  version: VersionId,
): Promise<AnchorMap<DeckAnchorEntry> | null> {
  const stored: AnchorMap<AnyAnchorEntry> | undefined = await sidecar.anchorMap(version);
  if (stored === undefined || !stored.entries.every(isDeckEntry)) return null;
  return { entries: stored.entries.filter(isDeckEntry), retired: stored.retired };
}

export function storeDeckMap(
  sidecar: DocSidecarStore,
  version: VersionId,
  map: AnchorMap<DeckAnchorEntry>,
): Promise<void> {
  return sidecar.putAnchorMap(version, map);
}
