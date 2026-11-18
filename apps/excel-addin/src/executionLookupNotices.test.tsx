// @vitest-environment jsdom
import {act, renderHook} from "@testing-library/react";
import {beforeEach, expect, it} from "vitest";
import {useExecutionLookupNotices} from "@excel-bro/core/useExecutionLookupNotices";

const book = "url:e:/fixtures/a.xlsx";
const otherBook = "url:e:/other/a.xlsx";
const failure = "A1_UNBOUND_OPERATION_REFUSED";

beforeEach(() => localStorage.clear());

it("shows an undismissed task when the latest task is dismissed and retries keep their order", () => {
  const pane = renderHook(() => useExecutionLookupNotices("office", book));
  act(() => pane.result.current.failed(book, "B", failure));
  act(() => pane.result.current.failed(book, "A", failure));
  expect(pane.result.current.notice?.operationId).toBe("A");
  act(() => pane.result.current.dismiss("A"));
  expect(pane.result.current.notice?.operationId).toBe("B");
  act(() => pane.result.current.failed(book, "A", "SERVICE_UNREACHABLE"));
  expect(pane.result.current.notice?.operationId).toBe("B");
  expect(pane.result.current.history.map(({operationId}) => operationId)).toEqual(["A", "B"]);
});

it("reads the latest saved preferences before either pane updates a task and isolates another workbook", () => {
  const earlier = renderHook(() => useExecutionLookupNotices("office", book));
  const later = renderHook(() => useExecutionLookupNotices("office", book));
  act(() => earlier.result.current.failed(book, "A", failure));
  act(() => later.result.current.dismiss("A"));
  act(() => earlier.result.current.failed(book, "A", failure));
  act(() => earlier.result.current.failed(book, "B", failure));
  act(() => later.result.current.dismiss("B"));
  act(() => earlier.result.current.failed(book, "B", failure));
  expect(earlier.result.current.notice).toBeUndefined();
  const reopened = renderHook(() => useExecutionLookupNotices("office", book));
  expect(reopened.result.current.notice).toBeUndefined();
  expect(reopened.result.current.history).toEqual([
    {operationId: "B", active: true, dismissed: true},
    {operationId: "A", active: true, dismissed: true}
  ]);
  const different = renderHook(() => useExecutionLookupNotices("office", otherBook));
  act(() => different.result.current.failed(otherBook, "A", failure));
  expect(different.result.current.notice?.operationId).toBe("A");
});
