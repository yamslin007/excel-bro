import { afterEach, describe, expect, it, vi } from "vitest";
import { claimCellCopyRestore } from "./api";

afterEach(() => vi.unstubAllGlobals());

describe("cell-copy restore claim transport used by both panels", () => {
  it.each(["office", "wps"] as const)("%s sends explicit user confirmation and the exact revision once", async host => {
    const fetch = vi.fn(async (_url: RequestInfo | URL, init?: RequestInit) => {
      const body = JSON.parse(String(init?.body));
      // Match OfficeExecutionResumeRequest: confirmed is required, not optional.
      return body.confirmed === true && body.expectedRevision === 8
        ? new Response("{}", { status: 200 })
        : new Response(JSON.stringify({ detail: [{ loc: ["body", "confirmed"], msg: "Field required" }] }), { status: 422 });
    });
    vi.stubGlobal("fetch", fetch);
    await expect(claimCellCopyRestore(host, "copy/child", 8)).resolves.toBeUndefined();
    expect(fetch).toHaveBeenCalledTimes(1);
    const [url, init] = fetch.mock.calls[0];
    expect(String(url)).toContain(`/api/${host}/executions/copy%2Fchild/restore-copy`);
    expect(init?.method).toBe("POST");
    expect(JSON.parse(String(init?.body))).toEqual({ expectedRevision: 8, confirmed: true });
  });

  it.each(["office", "wps"] as const)("%s preserves a refused claim without automatic retry", async host => {
    const fetch = vi.fn(async () => new Response(JSON.stringify({ detail: "restore owned by another pane" }), { status: 409 }));
    vi.stubGlobal("fetch", fetch);
    await expect(claimCellCopyRestore(host, "copy-child", 8)).rejects.toThrow("restore owned by another pane");
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});
