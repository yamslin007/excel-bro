import {expect, it} from "vitest";
import {probeWpsSelection, type WpsSelectionExpectation} from "./wpsSelectionProbe";

const expected: WpsSelectionExpectation = {
  workbookName: "isolated.xlsx", sheetName: "Source", address: "$B$2:$B$4",
  rows: 3, columns: 1, expectedValues: [[11], [22], [33]]
};

it("preserves the actual application receiver and the original eight arguments", () => {
  let reads = 0;
  let calls = 0;
  const application = {
    Version: "12.0",
    InputBox: function(this: unknown, ...args: unknown[]) {
      calls++;
      if (this !== application) throw new TypeError("Illegal invocation");
      expect(args).toEqual([
        "请用鼠标框选一个单元格区域（本测试簿可丢弃）：", "选区能力探测", "$B$2", 0, 0, "", 0, 8
      ]);
      return {
        Address: "$B$2:$B$4", Parent: {Name: "Source", Parent: {Name: "isolated.xlsx"}},
        Rows: {Count: 3}, Columns: {Count: 1},
        get Value2() { reads++; return expected.expectedValues; }
      };
    }
  };
  const report = probeWpsSelection(application, "receiver-test", expected);
  expect(report.outcome).toBe("returned-range");
  expect(report.range).toMatchObject({identityVerified: true, valueAttempts: 1, valueSuccesses: 1,
    valueShape: {rows: 3, columns: 1}, matchResult: "match"});
  expect(calls).toBe(1);
  expect(reads).toBe(1);
});

it("distinguishes interface missing, call threw and explicit cancellation", () => {
  const missing = probeWpsSelection({}, "missing", expected);
  expect(missing).toMatchObject({outcome: "host-unavailable", returnType: "undefined",
    failure: {kind: "interface-missing", stage: "inputbox-lookup", exceptionType: null}});
  const thrown = Object.assign(new TypeError("private path and credentials must never be logged"), {
    code: "E_ACCESSDENIED", number: -2147024891, HRESULT: "0x80070005"
  });
  const failed = probeWpsSelection({InputBox: function() {throw thrown;}}, "failed", expected);
  expect(failed).toMatchObject({outcome: "host-unavailable", returnType: "threw", range: null,
    failure: {kind: "call-threw", stage: "inputbox-call", exceptionType: "TypeError",
      errorCode: "E_ACCESSDENIED", errorNumber: -2147024891, hresult: "0x80070005"}});
  expect(JSON.stringify(failed)).not.toMatch(/private path|credentials/);
  const canceled = probeWpsSelection({InputBox: () => false}, "cancel", expected);
  expect(canceled).toMatchObject({outcome: "canceled", canceled: true, failure: null, range: null});
});

it("classifies a throwing InputBox property without invoking the method", () => {
  const application = {get InputBox(): () => unknown { throw new RangeError("private"); }};
  expect(probeWpsSelection(application, "lookup", expected)).toMatchObject({
    outcome: "host-unavailable", failure: {stage: "inputbox-lookup", kind: "property-access-threw", exceptionType: "RangeError"}
  });
});

it("tolerates inaccessible error metadata and never reads message or stack", () => {
  const accessed: string[] = [];
  const error = new Proxy({}, {get(_target, key) {accessed.push(String(key)); throw new Error("no access");}});
  const report = probeWpsSelection({InputBox: function() {throw error;}}, "opaque", expected);
  expect(report).toMatchObject({outcome: "host-unavailable", failure: {
    kind: "call-threw", exceptionType: "object", errorCode: null, errorNumber: null, hresult: null
  }});
  expect(accessed).not.toContain("message");
  expect(accessed).not.toContain("stack");
});

it("omits arbitrary exception names and unsafe code payloads", () => {
  const report = probeWpsSelection({InputBox: () => {throw {
    name: "private-workbook.xlsx", code: "Bearer secret", number: {secret: true}, hresult: "file:///private"
  };}}, "private", expected);
  expect(report).toMatchObject({failure: {exceptionType: "object", errorCode: null, errorNumber: null, hresult: null}});
  expect(JSON.stringify(report)).not.toMatch(/private-workbook|Bearer secret|file:\/\/\/private/);
});

it.each([undefined, null])("does not report an unexpected %s return as user cancellation", value => {
  const report = probeWpsSelection({InputBox: () => value}, "unexpected", expected);
  expect(report).toMatchObject({outcome: "unexpected-return", canceled: false, failure: null});
});
