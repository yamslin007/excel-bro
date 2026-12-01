import { describe, expect, it } from "vitest";
import { wpsWriteVersionStatus, wpsApplicationWriteVersionStatus } from "./wpsWriteVersionGate";

describe("WPS write version gate", () => {
  it("admits only the observed production version/build/platform tuple", () => {
    const host = { Version: "12.0", Build: 29158, OperatingSystem: "Windows (64-bit) NT 10.0" };
    expect(wpsApplicationWriteVersionStatus(host, false)).toBe("verified");
    expect(wpsApplicationWriteVersionStatus({...host, Build: "29158.0"}, false)).toBe("verified");
    for (const Build of [undefined, null, "", 29157, 29159, "29158.1", "29158x"]) {
      expect(wpsApplicationWriteVersionStatus({...host, Build}, false)).toBe("blocked");
    }
    for (const OperatingSystem of [undefined, "", "Windows (32-bit) NT 10.0", "Macintosh"]) {
      expect(wpsApplicationWriteVersionStatus({...host, OperatingSystem}, false)).toBe("blocked");
    }
    expect(wpsApplicationWriteVersionStatus({...host, Version:"12.1.0.29158"}, false)).toBe("blocked");
  });

  it("fails closed when a host proxy cannot read build metadata", () => {
    expect(wpsApplicationWriteVersionStatus({Version:"12.0",get Build(){throw new Error("unsupported");}},false)).toBe("blocked");
  });
  it("allows the observed JSAPI 12.0 only in the development add-in", () => {
    expect(wpsWriteVersionStatus("12.0", true)).toBe("development");
    expect(wpsWriteVersionStatus("12.0", false)).toBe("blocked");
  });

  it("does not mistake the installation directory's 12.1 product version for a verified JSAPI value", () => {
    expect(wpsWriteVersionStatus("12.1.0.28488", true)).toBe("blocked");
    expect(wpsWriteVersionStatus("12.1.0.28488", false)).toBe("blocked");
  });

  it("rejects missing and unrelated versions in both modes", () => {
    for (const version of [null, "", "11.0", "12.01", "13.0"]) {
      expect(wpsWriteVersionStatus(version, true)).toBe("blocked");
      expect(wpsWriteVersionStatus(version, false)).toBe("blocked");
    }
  });
});
