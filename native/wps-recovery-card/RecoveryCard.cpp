// Owns a native task card. This module never opens a workbook or writes a cell.
#include <windows.h>
#include <cstdint>
#include <cwchar>

#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")

namespace {
constexpr wchar_t ReceiverClass[] = L"ExcelBro.WpsRecoveryCard.Receiver.v1";
constexpr wchar_t CardClass[] = L"ExcelBro.WpsRecoveryCard.Task.v1";
constexpr DWORD Magic = 0x45425243;
constexpr int Continue = 1;
constexpr UINT CardTimer = 1;

struct Command {
    std::uint32_t version, operation, verified, total;
    std::uint64_t document;
    BYTE key[16];
    wchar_t book[128], targets[256];
};
static_assert(sizeof(Command) == 808);

HINSTANCE module;
HWND receiver, card, primary;
HFONT cardFont;
Command binding{};
int intent;
bool blocked;
ULONGLONG exposureMs, lastExposureTick;
bool previouslyActionable;

bool currentThreadWindow(HWND hwnd) {
    DWORD pid{};
    return hwnd && GetWindowThreadProcessId(hwnd, &pid) == GetCurrentThreadId() && pid == GetCurrentProcessId();
}

HWND document() { return reinterpret_cast<HWND>(binding.document); }

int scaled(int value) {
    const auto dpi = GetDpiForWindow(document());
    return MulDiv(value, dpi ? static_cast<int>(dpi) : USER_DEFAULT_SCREEN_DPI, USER_DEFAULT_SCREEN_DPI);
}

bool visibleDocument() {
    return currentThreadWindow(document()) && IsWindowVisible(document()) && !IsIconic(GetAncestor(document(), GA_ROOT));
}

bool actionable() {
    if (!visibleDocument() || !card || !primary || !IsWindowVisible(card) || !IsWindowEnabled(primary)) return false;
    const HWND foreground = GetForegroundWindow();
    if (foreground != GetAncestor(document(), GA_ROOT) && foreground != card) return false;
    RECT bounds{};
    if (!GetWindowRect(primary, &bounds) || bounds.right <= bounds.left || bounds.bottom <= bounds.top) return false;
    const POINT points[] = {{(bounds.left + bounds.right) / 2, (bounds.top + bounds.bottom) / 2},
                            {bounds.left + 2, bounds.top + 2}, {bounds.right - 3, bounds.bottom - 3}};
    for (const auto& point : points) if (WindowFromPoint(point) != primary) return false;
    return true;
}

void updateExposure() {
    const auto now = GetTickCount64();
    const bool available = actionable();
    // Both ends must be actionable. Do not count a stalled host message loop
    // as usable time, or infer visibility from a background window capture.
    if (previouslyActionable && available && lastExposureTick && now - lastExposureTick <= 1000)
        exposureMs += now - lastExposureTick;
    lastExposureTick = now;
    previouslyActionable = available;
}

bool present(HWND hwnd) {
    RECT owner{};
    if (!visibleDocument() || !GetWindowRect(document(), &owner))
        return false;
    MONITORINFO monitor{sizeof(MONITORINFO)};
    if (!GetMonitorInfoW(MonitorFromWindow(document(), MONITOR_DEFAULTTONEAREST), &monitor))
        return false;
    const int width = scaled(418), height = scaled(192);
    const RECT area = monitor.rcWork;
    if (area.right - area.left < width || area.bottom - area.top < height)
        return false;
    // The document can briefly be shorter during WPS layout or remain small.
    // An owned popup can stay usable inside the monitor without resizing it.
    const int x = max(area.left, min(owner.right - scaled(430), area.right - width));
    const int y = max(area.top, min(owner.top + scaled(46), area.bottom - height));
    return SetWindowPos(hwnd, nullptr, x, y, width, height,
                        SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW) != FALSE;
}

HWND child(HWND parent, const wchar_t* kind, const wchar_t* text, int x, int y, int width, int height, int id = 0) {
    auto hwnd = CreateWindowExW(0, kind, text, WS_CHILD | WS_VISIBLE | (id ? WS_TABSTOP : 0),
                                scaled(x), scaled(y), scaled(width), scaled(height),
                                parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), module, nullptr);
    if (hwnd) SendMessageW(hwnd, WM_SETFONT, reinterpret_cast<WPARAM>(cardFont), TRUE);
    return hwnd;
}

void closeCard() {
    if (card) DestroyWindow(card);
    card = primary = nullptr;
    if (cardFont) DeleteObject(cardFont);
    cardFont = nullptr;
    SecureZeroMemory(&binding, sizeof(binding));
    intent = 0;
    blocked = false;
    exposureMs = lastExposureTick = 0;
    previouslyActionable = false;
}

LRESULT CALLBACK cardProcedure(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_TIMER:
        if (blocked || !present(hwnd)) ShowWindow(hwnd, SW_HIDE);
        updateExposure();
        return 0;
    case WM_CLOSE:
        // Closing a visible card cannot abandon or write anything.
        blocked = true;
        ShowWindow(hwnd, SW_HIDE);
        return 0;
    case WM_SETFOCUS:
        if (primary && IsWindowEnabled(primary)) SetFocus(primary);
        return 0;
    case WM_COMMAND: {
        const auto sender = reinterpret_cast<HWND>(lp);
        const int command = LOWORD(wp);
        if (HIWORD(wp) != BN_CLICKED || command != Continue || blocked || intent || !actionable() ||
            !sender || sender != primary || GetParent(sender) != hwnd || !IsWindowEnabled(sender)) return 0;
        intent = command;
        EnableWindow(primary, FALSE);
        return 0;
    }
    case WM_NCDESTROY:
        if (card == hwnd) card = primary = nullptr;
        return DefWindowProcW(hwnd, msg, wp, lp);
    default: return DefWindowProcW(hwnd, msg, wp, lp);
    }
}

bool makeCard(const Command& command) {
    if (card || command.total < 2 || command.total > 8 || command.verified >= command.total ||
        !command.book[0] || command.book[127] || !command.targets[0] || command.targets[255]) return false;
    binding = command;
    wchar_t progress[64]{};
    swprintf_s(progress, L"上次任务已核实 %u / %u", binding.verified, binding.total);
    if (visibleDocument()) {
        LOGFONTW font{};
        font.lfHeight = -scaled(14);
        wcscpy_s(font.lfFaceName, L"Microsoft YaHei UI");
        cardFont = CreateFontIndirectW(&font);
        // Keep the original document as owner while exposing the native card
        // as a separate keyboard and desktop accessibility target.
        card = CreateWindowExW(WS_EX_APPWINDOW | WS_EX_CONTROLPARENT, CardClass, L"Excel Bro · 上次任务", WS_POPUP | WS_CAPTION | WS_SYSMENU,
                               0, 0, 1, 1, document(), nullptr, module, nullptr);
    }
    if (!card || !cardFont || !child(card, L"STATIC", binding.book, 12, 8, 386, 42) ||
        !child(card, L"STATIC", progress, 12, 51, 386, 24) ||
        !child(card, L"STATIC", binding.targets, 12, 77, 386, 40) ||
        !(primary = child(card, L"BUTTON", L"继续上次任务", 12, 118, 146, 30, Continue)) ||
        !present(card) || !SetTimer(card, CardTimer, 300, nullptr)) {
        closeCard();
        return false;
    }
    return true;
}

LRESULT CALLBACK receive(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_APP + 0x51) return 4;
    if (msg != WM_COPYDATA) return DefWindowProcW(hwnd, msg, wp, lp);
    const auto* data = reinterpret_cast<const COPYDATASTRUCT*>(lp);
    if (!data || data->dwData != Magic || data->cbData != sizeof(Command) || !data->lpData) return 0;
    const auto& command = *static_cast<const Command*>(data->lpData);
    if (command.version != 1) return 0;
    if (command.operation == 1) return makeCard(command) ? 1 : 0;
    if (!card || memcmp(command.key, binding.key, sizeof(binding.key))) return 0;
    switch (command.operation) {
    case 5:
        updateExposure();
        return static_cast<LRESULT>(exposureMs + 1);
    case 2: {
        if (blocked || !visibleDocument()) return 10;
        const auto action = intent;
        intent = 0;
        return action ? action + 1 : 1;
    }
    case 4: closeCard(); return 1;
    default: return 0;
    }
}

bool initialize() {
    WNDCLASSW window{};
    window.hInstance = module;
    window.lpszClassName = CardClass;
    window.lpfnWndProc = cardProcedure;
    window.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    window.hbrBackground = reinterpret_cast<HBRUSH>(static_cast<INT_PTR>(COLOR_WINDOW + 1));
    if (!RegisterClassW(&window)) return false;
    window.lpszClassName = ReceiverClass;
    window.lpfnWndProc = receive;
    if (!RegisterClassW(&window)) return false;
    receiver = CreateWindowExW(0, ReceiverClass, nullptr, 0, 0, 0, 0, 0, HWND_MESSAGE, nullptr, module, nullptr);
    return receiver != nullptr;
}
}

extern "C" __declspec(dllexport) int WINAPI xlAutoOpen() {
    wchar_t image[MAX_PATH]{};
    if (!GetModuleFileNameW(nullptr, image, ARRAYSIZE(image))) return 0;
    const auto* basename = wcsrchr(image, L'\\');
    return basename && lstrcmpiW(basename + 1, L"et.exe") == 0 && (receiver || initialize());
}

extern "C" __declspec(dllexport) int WINAPI xlAutoClose() {
    closeCard();
    if (receiver) DestroyWindow(receiver);
    receiver = nullptr;
    UnregisterClassW(ReceiverClass, module);
    UnregisterClassW(CardClass, module);
    return 1;
}

BOOL WINAPI DllMain(HINSTANCE instance, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) module = instance;
    return TRUE;
}
