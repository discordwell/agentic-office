import { describe, expect, test } from "vitest";
import { z } from "zod";
import { anchorFindings, type CorpusAnchor, SourceAnchorSchema } from "./index.ts";

const display = {
  title: "Reporting of Class A conditions",
  cite: "Admin. Code § 64-310.4(b)",
  headingPath: ["Title 64", "Chapter 3"],
  officialUrl: null,
  pointInTimeUrl: null,
};

function corpus(): CorpusAnchor {
  return {
    display,
    sourceId: "corpus:/us/dc/code/s64-310.4/b",
    version: "sha256:9f2c",
    quote: "in no case later than 4 hours",
    quoteHash: "sha256:1a2b",
    quoteRange: { start: 40, end: 69 },
    sourceType: "corpus",
    ref: "/us/dc/code/s64-310.4/b",
    jurisdiction: "us-dc",
    sourceKind: "regulation",
    asOf: "2026-11-17",
    validFrom: "2024-01-01",
    validTo: null,
    dateKind: "effective",
    sourceIssue: null,
    authority: "binding_primary",
    officialStatus: "official",
    status: {
      value: "in_force",
      basis: [],
      checkedAt: "2026-11-17T00:00:00Z",
      confidence: "source_states",
    },
    provenance: {
      providerId: "standin",
      providerVersion: "1.0.0",
      providerVersionId: "v1",
      sourcePackage: "dc-law-xml@2026-11-18",
      sourceUrl: null,
      method: "lexical",
      retrievedAt: "2026-11-18T10:00:00Z",
      traceId: "t-1",
    },
    access: { kind: "public" },
  };
}

function without(anchor: CorpusAnchor, field: keyof CorpusAnchor): Record<string, unknown> {
  const copy: Record<string, unknown> = { ...anchor };
  delete copy[field];
  return copy;
}

describe("the corpus anchor's fields", () => {
  test("a complete corpus anchor has no finding", () => {
    expect(anchorFindings(corpus())).toEqual([]);
  });

  test("a corpus anchor without ref, asOf, or either end of its version interval fails", () => {
    for (const field of ["ref", "asOf", "validFrom", "validTo"] as const) {
      expect({ field, findings: anchorFindings(without(corpus(), field)) }).toEqual({
        field,
        findings: [expect.stringContaining(`corpus anchor ${field}`)],
      });
    }
  });

  test("a null validFrom is a stated unknown, and a null validTo means still current", () => {
    expect(anchorFindings({ ...corpus(), validFrom: null, validTo: null })).toEqual([]);
  });

  test("a corpus anchor needs its short cite", () => {
    expect(anchorFindings({ ...corpus(), display: { ...display, cite: null } })).not.toEqual([]);
  });

  test("dates are calendar dates, and a corpus version is a content hash", () => {
    expect(anchorFindings({ ...corpus(), asOf: "Nov 17, 2026" })).not.toEqual([]);
    expect(anchorFindings({ ...corpus(), version: "v12" })).not.toEqual([]);
  });

  test("an anchor carries no verification: the checks are not stored on it", () => {
    expect(anchorFindings({ ...corpus(), verification: { resolved: "yes" } })).not.toEqual([]);
  });
});

describe("the other members", () => {
  const shared = {
    sourceId: "file:9",
    version: "v3",
    quote: "q",
    quoteHash: "h",
    display: { ...display, cite: null },
  };

  test("each member takes its own typed locator", () => {
    expect(
      anchorFindings({ ...shared, sourceType: "file", locator: { page: 3, blockId: "b7" } }),
    ).toEqual([]);
    expect(
      anchorFindings({ ...shared, sourceType: "table", locator: { tableId: "t", rowKey: "12" } }),
    ).toEqual([]);
    expect(anchorFindings({ ...shared, sourceType: "table", locator: { page: 3 } })).not.toEqual(
      [],
    );
    expect(
      anchorFindings({
        ...shared,
        sourceType: "connector_item",
        locator: {
          connectionId: "c",
          itemId: "m-1",
          page: 2,
          blockId: "p4",
          connectorSourceId: "src",
        },
      }),
    ).toEqual([]);
    expect(
      anchorFindings({
        ...shared,
        sourceType: "tool_output",
        locator: { toolCallId: "call-1", snapshot: { hash: "abc", bytes: 10 } },
      }),
    ).toEqual([]);
  });

  test("a chat anchor's version is its sequence number", () => {
    const chat = { ...shared, sourceType: "chat", locator: { sessionId: "s-1", seq: 41 } };
    expect(anchorFindings({ ...chat, version: "41" })).toEqual([]);
    expect(anchorFindings({ ...chat, version: "40" })).toEqual([
      expect.stringContaining("version is its sequence number"),
    ]);
  });

  test("a document anchor parses by its type", () => {
    const doc = { type: "document", file: "memo.docx", version: "v2", anchor: "k3f9am" };
    expect(anchorFindings(doc)).toEqual([]);
    expect(z.safeParse(SourceAnchorSchema, doc).success).toBe(true);
  });

  test("a value of no known kind is not an anchor", () => {
    expect(anchorFindings({ sourceType: "rumor" })).toEqual([
      expect.stringContaining("not an anchor"),
    ]);
    expect(anchorFindings("S7")).toEqual([expect.stringContaining("not an anchor")]);
  });
});
