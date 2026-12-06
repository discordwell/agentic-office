import { expect, test } from "vitest";
import { z } from "zod";
import { ArtifactRefSchema } from "./index.ts";

test.each(["connect", "group_chat_notice"])("an ArtifactRef of kind %s parses", (kind) => {
  const ref = {
    kind,
    id: "microsoft",
    version: "1",
    title: "Connect Microsoft 365",
    owner: "office",
  };
  expect(z.safeParse(ArtifactRefSchema, ref).success).toBe(true);
});

test("versionNumber is kept when it is a whole number from 1, and refused otherwise", () => {
  const ref = {
    kind: "document",
    id: "doc-1",
    version: "0f3b2a4c-9d1e-4f6a-8b2c-7e5d1a9c3b4f",
    title: "Lease.docx",
    owner: "office",
  };
  expect(z.safeParse(ArtifactRefSchema, { ...ref, versionNumber: 3 })).toMatchObject({
    success: true,
    data: { versionNumber: 3 },
  });
  for (const bad of [0, 2.5, "3"])
    expect(z.safeParse(ArtifactRefSchema, { ...ref, versionNumber: bad }).success).toBe(false);
});
