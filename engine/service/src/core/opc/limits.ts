import type { OpenLimits } from "@agentic-office/contracts";

/**
 * Limits for a document a person works on. A large real file declares a few megabytes in some tens of entries and
 * compresses at most about 32 to 1; a bomb runs near 1,000 to 1.
 */
export const DEFAULT_LIMITS: OpenLimits = {
  maxEntries: 10_000,
  maxPartBytes: 256 * 1024 * 1024,
  maxTotalBytes: 512 * 1024 * 1024,
  maxRatio: 200,
};
