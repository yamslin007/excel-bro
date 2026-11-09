import {afterEach, expect, it, vi} from "vitest";
import {cleanup, fireEvent, render, screen, waitFor} from "@testing-library/react";
import {WpsSelectionProbePanel} from "./WpsSelectionProbePanel";
import {getWpsApplication, type WpsApplication} from "./wpsHost";
import {copyTextToClipboard} from "../../excel-addin/src/utils";

vi.mock("./wpsHost", () => ({getWpsApplication: vi.fn()}));
vi.mock("../../excel-addin/src/utils", () => ({copyTextToClipboard: vi.fn()}));
afterEach(() => {cleanup(); localStorage.clear(); vi.clearAllMocks();});

it("copies the first classified failure and does not invoke again on rerender", async () => {
  let calls = 0;
  const application = {
    Version: "12.0", Caption: "SEL1-positive.xlsx - WPS 表格", ActiveWorkbook: {Name: "SEL1-positive.xlsx"},
    InputBox: function(this: unknown) {
      calls++;
      expect(this).toBe(application);
      throw Object.assign(new TypeError("do not expose private details"), {code: "E_INVALIDARG"});
    }
  };
  vi.mocked(getWpsApplication).mockReturnValue(application as unknown as WpsApplication);
  vi.mocked(copyTextToClipboard).mockResolvedValue(true);
  const view = render(<WpsSelectionProbePanel disabled={false}/>);
  expect(calls).toBe(0);
  fireEvent.click(screen.getByLabelText("我正在使用可丢弃的独立测试工作簿"));
  fireEvent.click(screen.getByText("触发选区框（InputBox Type=8）"));
  expect(screen.getByRole("status").textContent).toContain("call-threw");
  view.rerender(<WpsSelectionProbePanel disabled={false}/>);
  expect(calls).toBe(1);
  fireEvent.click(screen.getByText("复制逐次报告"));
  await waitFor(() => expect(copyTextToClipboard).toHaveBeenCalledTimes(1));
  const data = JSON.parse(vi.mocked(copyTextToClipboard).mock.calls[0][0]);
  expect(data.reports).toHaveLength(1);
  expect(data.reports[0]).toMatchObject({outcome: "host-unavailable", returnType: "threw", range: null,
    failure: {kind: "call-threw", stage: "inputbox-call", exceptionType: "TypeError", errorCode: "E_INVALIDARG"}});
  expect(JSON.stringify(data)).not.toContain("private details");
});

it("keeps explicit cancellation separate from failure diagnostics", () => {
  vi.mocked(getWpsApplication).mockReturnValue({ActiveWorkbook: {Name: "SEL1-positive.xlsx"}, InputBox: () => false} as unknown as WpsApplication);
  render(<WpsSelectionProbePanel disabled={false}/>);
  fireEvent.click(screen.getByLabelText("我正在使用可丢弃的独立测试工作簿"));
  fireEvent.click(screen.getByText("触发选区框（InputBox Type=8）"));
  expect(screen.getByText("已取消")).not.toBeNull();
  expect(screen.queryByRole("status")).toBeNull();
});
