// Standalone driver. It owns every window and has no ET or workbook access.
#include "RecoveryCard.cpp"
#include <oleacc.h>
#include <cstdio>
#include <cstdlib>

#pragma comment(lib, "oleacc.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "ole32.lib")

namespace {
void expect(bool success, const char* observation) {
    std::printf("%s %s\n", success ? "PASS" : "FAIL", observation);
    if (!success) std::exit(1);
}

void checkContents(HWND element, bool wrap) {
    RECT area{}, client{};
    expect(GetWindowRect(element, &area) && GetClientRect(card, &client), "control geometry available");
    MapWindowPoints(HWND_DESKTOP, card, reinterpret_cast<POINT*>(&area), 2);
    expect(area.left >= client.left && area.top >= client.top && area.right <= client.right && area.bottom <= client.bottom,
           "complete control fits in card client area");
    wchar_t label[260]{};
    GetWindowTextW(element, label, ARRAYSIZE(label));
    HDC dc = GetDC(element);
    HGDIOBJ original = SelectObject(dc, cardFont);
    RECT text{0, 0, area.right - area.left, 0};
    DrawTextW(dc, label, -1, &text, DT_CALCRECT | (wrap ? DT_WORDBREAK : DT_SINGLELINE));
    SelectObject(dc, original);
    ReleaseDC(element, dc);
    std::printf("text %ld x %ld, useable %ld x %ld\n", text.right, text.bottom, area.right-area.left, area.bottom-area.top);
    expect(text.right <= area.right - area.left && text.bottom <= area.bottom - area.top,
           "font measurement fits its bounds");
}
}

int main() {
    SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    expect(SUCCEEDED(CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED)), "initialized accessibility apartment");
    module = GetModuleHandleW(nullptr);
    expect(initialize(), "initialized private native card class and receiver");
    HWND host = CreateWindowExW(WS_EX_APPWINDOW, L"STATIC", L"Excel Bro recovery card test", WS_POPUP | WS_VISIBLE,
                                -5200, -4000, 1500, 700, nullptr, nullptr, module, nullptr);
    expect(host != nullptr, "created separate driver document window");
    std::printf("actual DPI %u\n", GetDpiForWindow(host));
    Command command{};
    command.version = command.operation = 1;
    command.document = reinterpret_cast<std::uintptr_t>(host);
    command.key[0] = 19;
    command.verified = 2;
    command.total = 3;
    wcscpy_s(command.book, L"WPS-A1-RECOVERY-PANEL-03-ISOLATED-20261119.xlsx");
    wcscpy_s(command.targets, L"结果1!B2、结果2!E7、结果3!H12");
    expect(makeCard(command), "created actual native card with the long workbook title");
    expect(GetWindow(card, GW_OWNER) == host && GetParent(primary) == card, "card and button belong to the driver-owned document");
    const HWND label = FindWindowExW(card, nullptr, L"STATIC", nullptr);
    const HWND progress = FindWindowExW(card, label, L"STATIC", nullptr);
    const HWND targets = FindWindowExW(card, progress, L"STATIC", nullptr);
    checkContents(label, true);
    checkContents(progress, false);
    checkContents(targets, true);
    checkContents(primary, false);

    // A compact or partly off-screen owner must not hide the continue action.
    expect(SetWindowPos(host, nullptr, -30, -20, 200, 100, SWP_NOZORDER | SWP_NOACTIVATE) != FALSE,
           "reproduced a compact partly off-screen document");
    expect(present(card), "compact document retains its native continue card");
    RECT cardBounds{};
    MONITORINFO monitor{sizeof(MONITORINFO)};
    expect(GetWindowRect(card, &cardBounds) &&
           GetMonitorInfoW(MonitorFromWindow(host, MONITOR_DEFAULTTONEAREST), &monitor),
           "observed card and monitor working area");
    expect(cardBounds.left >= monitor.rcWork.left && cardBounds.top >= monitor.rcWork.top &&
           cardBounds.right <= monitor.rcWork.right && cardBounds.bottom <= monitor.rcWork.bottom,
           "card stays completely within the working area");
    checkContents(primary, false);

    IAccessible* accessible{};
    expect(SUCCEEDED(AccessibleObjectFromWindow(primary, static_cast<DWORD>(OBJID_CLIENT), IID_IAccessible,
           reinterpret_cast<void**>(&accessible))) && accessible, "button exposes Windows accessibility provider");
    VARIANT self{}, role{};
    self.vt = VT_I4;
    self.lVal = CHILDID_SELF;
    expect(SUCCEEDED(accessible->get_accRole(self, &role)) && role.vt == VT_I4 && role.lVal == ROLE_SYSTEM_PUSHBUTTON,
           "standard accessible push button role");
    BSTR name{}, action{};
    expect(SUCCEEDED(accessible->get_accName(self, &name)) && name && !wcscmp(name, L"继续上次任务"),
           "accessible button name matches visible action");
    expect(SUCCEEDED(accessible->get_accDefaultAction(self, &action)) && action && SysStringLen(action),
           "accessible provider exposes a default action");
    SysFreeString(name);
    SysFreeString(action);
    VariantClear(&role);
    accessible->Release();

    // All windows below belong to this test executable, never an ET instance.
    expect(SetWindowPos(host, HWND_TOP, 100, 100, 1000, 600, SWP_SHOWWINDOW) != FALSE,
           "moved isolated fixture into the working area");
    SetForegroundWindow(host);
    expect(present(card), "card positioned without activation or global topmost");
    expect(!(GetWindowLongPtrW(card, GWL_EXSTYLE) & WS_EX_TOPMOST), "card is not globally topmost");
    expect(GetWindowLongPtrW(card, GWL_EXSTYLE) & WS_EX_APPWINDOW, "card is a desktop accessibility target");
    SetWindowPos(card, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    if (!actionable()) {
        std::puts("Activate the isolated Excel Bro recovery card test window.");
        std::fflush(stdout);
        const auto deadline = GetTickCount64() + 60000;
        while (!actionable() && GetTickCount64() < deadline) {
            MSG message{};
            while (PeekMessageW(&message, nullptr, 0, 0, PM_REMOVE)) {
                TranslateMessage(&message);
                DispatchMessageW(&message);
            }
            Sleep(20);
        }
    }
    expect(actionable(), "foreground owner and physical button hits prove actual exposure");
    updateExposure();
    lastExposureTick -= 500;
    updateExposure();
    expect(exposureMs >= 500, "actual actionable time consumes exposure budget");
    HWND cover = CreateWindowExW(0, L"STATIC", L"isolated cover", WS_POPUP | WS_VISIBLE,
                                 0, 0, 2000, 1400, nullptr, nullptr, module, nullptr);
    expect(cover && SetForegroundWindow(cover), "isolated foreground cover reproduces occlusion");
    const auto beforeHidden = exposureMs;
    lastExposureTick -= 500;
    updateExposure();
    expect(!actionable() && exposureMs == beforeHidden, "covered button does not consume exposure budget");
    SendMessageW(primary, WM_KEYDOWN, VK_SPACE, 1);
    SendMessageW(primary, WM_KEYUP, VK_SPACE, 1);
    expect(!intent, "background default action cannot signal continue");
    DestroyWindow(cover);
    SetForegroundWindow(host);
    SetWindowPos(card, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    expect(actionable(), "return to owner restores a usable action");
    SetFocus(card);
    expect(GetFocus() == primary, "focus on card reaches its single button");
    SendMessageW(card, WM_COMMAND, MAKEWPARAM(Continue, BN_CLICKED), reinterpret_cast<LPARAM>(host));
    expect(!intent, "wrong control cannot signal continue");
    SendMessageW(primary, WM_KEYDOWN, VK_SPACE, 1);
    SendMessageW(primary, WM_KEYUP, VK_SPACE, 1);
    expect(intent == Continue && !IsWindowEnabled(primary), "standard keyboard activation signals continue once");
    intent = 0;
    SendMessageW(primary, WM_KEYDOWN, VK_SPACE, 1);
    SendMessageW(primary, WM_KEYUP, VK_SPACE, 1);
    expect(!intent, "disabled action cannot repeat");
    closeCard();
    DestroyWindow(host);
    xlAutoClose();
    CoUninitialize();
}
