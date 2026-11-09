import { expect, it } from "vitest";
import { classifyInFlightEvidence } from "./inFlightEvidence";

it.each([
  [true, false, "not_applied"], [false, true, "applied"],
  [true, true, "unknown"], [false, false, "unknown"]
] as const)("before=%s after=%s => %s", (before, after, expected) => {
  expect(classifyInFlightEvidence(before, after)).toBe(expected);
});
