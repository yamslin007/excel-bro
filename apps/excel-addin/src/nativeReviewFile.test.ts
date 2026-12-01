import { describe, expect, it } from "vitest";
import { nativeColumnName, nativeReviewXml } from "./nativeReviewFile";

describe("review workbook OOXML helpers", () => {
  it.each([[1, "A"], [26, "Z"], [27, "AA"], [28, "AB"], [16384, "XFD"]])(
    "encodes column %s as %s", (column, name) => {
      expect(nativeColumnName(column)).toBe(name);
    }
  );
  it("escapes captured cell text before assembling the workbook", () => {
    expect(nativeReviewXml('<&"')).toBe("&lt;&amp;&quot;");
    expect(() => nativeReviewXml(String.fromCharCode(1))).toThrow("控制字符");
  });
});
