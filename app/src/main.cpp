#include "controller_session.h"
#include "settings.h"
#include "ui.h"

#include <winrt/base.h>
#include <d3d11.h>
#include <dxgi.h>

#include <algorithm>
#include <cmath>

#include "imgui.h"
#include "imgui_impl_dx11.h"
#include "imgui_impl_win32.h"

extern IMGUI_IMPL_API LRESULT ImGui_ImplWin32_WndProcHandler(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam);

static ID3D11Device*           g_pd3dDevice       = nullptr;
static ID3D11DeviceContext*    g_pd3dDeviceContext = nullptr;
static IDXGISwapChain*         g_pSwapChain        = nullptr;
static ID3D11RenderTargetView* g_mainRTV           = nullptr;
static HWND                    g_hwnd              = nullptr;

static HMONITOR g_scaleMonitor = nullptr;
static float g_autoUiScale = 1.f;

static float GetAutoUiScale(HMONITOR monitor, const RECT& workArea) {
    const float displayScale = workArea.bottom - workArea.top >= 1250 ? 1.5f : 1.f;
    return std::max(displayScale, ImGui_ImplWin32_GetDpiScaleForMonitor(monitor));
}

static RECT GetMonitorWorkArea(HMONITOR monitor) {
    MONITORINFO info{sizeof(MONITORINFO)};
    if (GetMonitorInfoW(monitor, &info)) return info.rcWork;
    RECT workArea{};
    SystemParametersInfoW(SPI_GETWORKAREA, 0, &workArea, 0);
    return workArea;
}

static void ApplyUiScale(const ImGuiStyle& baseStyle) {
    const auto monitor = MonitorFromWindow(g_hwnd, MONITOR_DEFAULTTONEAREST);
    if (monitor != g_scaleMonitor) {
        g_scaleMonitor = monitor;
        const auto workArea = GetMonitorWorkArea(monitor);
        g_autoUiScale = GetAutoUiScale(monitor, workArea);
    }
    const float scale = g_opts.uiScalePercent != 0 ? g_opts.uiScalePercent / 100.f : g_autoUiScale;
    auto& style = ImGui::GetStyle();
    if (style.FontScaleMain == scale) return;
    style = baseStyle;
    style.ScaleAllSizes(scale);
    style.FontScaleMain = scale;
}

static void CreateRTV() {
    ID3D11Texture2D* bb = nullptr;
    g_pSwapChain->GetBuffer(0, IID_PPV_ARGS(&bb));
    g_pd3dDevice->CreateRenderTargetView(bb, nullptr, &g_mainRTV);
    bb->Release();
}
static void CleanupRTV() { if (g_mainRTV){g_mainRTV->Release();g_mainRTV=nullptr;} }
static bool CreateDX11(HWND hwnd) {
    DXGI_SWAP_CHAIN_DESC sd{};
    sd.BufferCount=2; sd.BufferDesc.Width=0; sd.BufferDesc.Height=0;
    sd.BufferDesc.Format=DXGI_FORMAT_R8G8B8A8_UNORM;
    sd.BufferDesc.RefreshRate.Numerator=60; sd.BufferDesc.RefreshRate.Denominator=1;
    sd.Flags=DXGI_SWAP_CHAIN_FLAG_ALLOW_MODE_SWITCH;
    sd.BufferUsage=DXGI_USAGE_RENDER_TARGET_OUTPUT; sd.OutputWindow=hwnd;
    sd.SampleDesc.Count=1; sd.Windowed=TRUE; sd.SwapEffect=DXGI_SWAP_EFFECT_DISCARD;
    D3D_FEATURE_LEVEL fl;
    if (FAILED(D3D11CreateDeviceAndSwapChain(nullptr,D3D_DRIVER_TYPE_HARDWARE,nullptr,0,nullptr,0,
        D3D11_SDK_VERSION,&sd,&g_pSwapChain,&g_pd3dDevice,&fl,&g_pd3dDeviceContext))) return false;
    CreateRTV(); return true;
}
static void CleanupDX11() {
    CleanupRTV();
    if (g_pSwapChain)        { g_pSwapChain->Release();        g_pSwapChain=nullptr; }
    if (g_pd3dDeviceContext) { g_pd3dDeviceContext->Release();  g_pd3dDeviceContext=nullptr; }
    if (g_pd3dDevice)        { g_pd3dDevice->Release();         g_pd3dDevice=nullptr; }
}

void RequestImmediateExit() {
    RequestControllerShutdown();
    ExitProcess(0);
}

static LRESULT WINAPI WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    if (ImGui_ImplWin32_WndProcHandler(hWnd, msg, wParam, lParam)) return true;
    switch(msg) {
        case WM_CLOSE:
            RequestImmediateExit();
            return 0;
        case WM_SIZE:
            if (g_pd3dDevice && wParam != SIZE_MINIMIZED) {
                CleanupRTV();
                g_pSwapChain->ResizeBuffers(0,(UINT)LOWORD(lParam),(UINT)HIWORD(lParam),DXGI_FORMAT_UNKNOWN,0);
                CreateRTV();
            }
            return 0;
        case WM_DISPLAYCHANGE:
            g_scaleMonitor = nullptr;
            break;
        case WM_DPICHANGED: {
            g_scaleMonitor = nullptr;
            const auto* rect = reinterpret_cast<const RECT*>(lParam);
            SetWindowPos(hWnd, nullptr, rect->left, rect->top,
                         rect->right - rect->left, rect->bottom - rect->top,
                         SWP_NOZORDER | SWP_NOACTIVATE);
            return 0;
        }
        case WM_SYSCOMMAND:
            if ((wParam&0xfff0)==SC_KEYMENU) return 0;
            break;
        case WM_DESTROY:
            RequestControllerShutdown();
            g_hwnd = nullptr;
            PostQuitMessage(0);
            return 0;
    }
    return DefWindowProcW(hWnd, msg, wParam, lParam);
}

int WINAPI WinMain(HINSTANCE hInst, HINSTANCE, LPSTR, int) {
    ImGui_ImplWin32_EnableDpiAwareness();
    winrt::init_apartment();
    LoadProConfig();
    LoadInputSettings();
    LoadCalibrationProfiles("calibration.json");
    LoadGyroAxisMap();

    InitializeUi();

    WNDCLASSEXW wc{sizeof(WNDCLASSEXW), CS_CLASSDC, WndProc, 0L, 0L, hInst,
                   nullptr, nullptr, nullptr, nullptr, L"joycon2cpp", nullptr};
    RegisterClassExW(&wc);
    POINT cursor{};
    GetCursorPos(&cursor);
    const auto monitor = MonitorFromPoint(cursor, MONITOR_DEFAULTTONEAREST);
    const auto workArea = GetMonitorWorkArea(monitor);
    const float scale = g_opts.uiScalePercent != 0 ? g_opts.uiScalePercent / 100.f
                                                  : GetAutoUiScale(monitor, workArea);
    const int workWidth = workArea.right - workArea.left;
    const int workHeight = workArea.bottom - workArea.top;
    const int width = std::min(workWidth, static_cast<int>(std::lround(900 * scale)));
    const int height = std::min(workHeight, static_cast<int>(std::lround(620 * scale)));
    g_hwnd = CreateWindowW(L"joycon2cpp", L"joycon2cpp", WS_OVERLAPPEDWINDOW,
                           workArea.left + (workWidth - width) / 2,
                           workArea.top + (workHeight - height) / 2,
                           width, height, nullptr, nullptr, hInst, nullptr);

    if (!CreateDX11(g_hwnd)) { DestroyWindow(g_hwnd); UnregisterClassW(wc.lpszClassName, hInst); return 1; }
    ShowWindow(g_hwnd, SW_SHOWDEFAULT);
    UpdateWindow(g_hwnd);

    IMGUI_CHECKVERSION();
    ImGui::CreateContext();
    ImGuiIO& io = ImGui::GetIO();
    io.ConfigFlags |= ImGuiConfigFlags_NavEnableKeyboard;
    io.Fonts->AddFontDefaultVector();

    ImGui::StyleColorsDark();
    auto& style = ImGui::GetStyle();
    style.WindowPadding = {22.f, 18.f};
    style.FramePadding = {10.f, 6.f};
    style.ItemSpacing = {10.f, 9.f};
    style.ItemInnerSpacing = {8.f, 5.f};
    style.WindowRounding = 0.f;
    style.ChildRounding = 8.f;
    style.FrameRounding = 6.f;
    style.GrabRounding = 6.f;
    style.TabRounding = 6.f;
    style.WindowBorderSize = 0.f;

    auto* colors = style.Colors;
    colors[ImGuiCol_WindowBg]          = {0.07f, 0.09f, 0.13f, 1.f};
    colors[ImGuiCol_PopupBg]           = {0.10f, 0.13f, 0.19f, 1.f};
    colors[ImGuiCol_Text]              = {0.93f, 0.95f, 0.99f, 1.f};
    colors[ImGuiCol_TextDisabled]      = {0.58f, 0.65f, 0.75f, 1.f};
    colors[ImGuiCol_Border]            = {0.20f, 0.25f, 0.34f, 1.f};
    colors[ImGuiCol_Separator]         = colors[ImGuiCol_Border];
    colors[ImGuiCol_FrameBg]           = {0.14f, 0.18f, 0.26f, 1.f};
    colors[ImGuiCol_FrameBgHovered]    = {0.19f, 0.25f, 0.36f, 1.f};
    colors[ImGuiCol_FrameBgActive]     = {0.23f, 0.30f, 0.44f, 1.f};
    colors[ImGuiCol_Button]            = colors[ImGuiCol_FrameBg];
    colors[ImGuiCol_ButtonHovered]     = colors[ImGuiCol_FrameBgHovered];
    colors[ImGuiCol_ButtonActive]      = colors[ImGuiCol_FrameBgActive];
    colors[ImGuiCol_Header]            = colors[ImGuiCol_FrameBg];
    colors[ImGuiCol_HeaderHovered]     = colors[ImGuiCol_FrameBgHovered];
    colors[ImGuiCol_HeaderActive]      = colors[ImGuiCol_FrameBgActive];
    colors[ImGuiCol_Tab]               = {0.10f, 0.13f, 0.19f, 1.f};
    colors[ImGuiCol_TabHovered]        = colors[ImGuiCol_FrameBgHovered];
    colors[ImGuiCol_TabSelected]       = colors[ImGuiCol_FrameBgActive];
    colors[ImGuiCol_TabSelectedOverline] = {0.43f, 0.67f, 1.f, 1.f};
    colors[ImGuiCol_CheckMark]         = colors[ImGuiCol_TabSelectedOverline];

    style.FontSizeBase = 15.f;
    const ImGuiStyle baseStyle = style;

    ImGui_ImplWin32_Init(g_hwnd);
    ImGui_ImplDX11_Init(g_pd3dDevice, g_pd3dDeviceContext);

    bool done = false;
    while (!done) {
        MSG msg;
        while (PeekMessage(&msg, nullptr, 0U, 0U, PM_REMOVE)) {
            TranslateMessage(&msg); DispatchMessage(&msg);
            if (msg.message == WM_QUIT) done = true;
        }
        if (done) break;

        ImGui_ImplDX11_NewFrame();
        ImGui_ImplWin32_NewFrame();
        ApplyUiScale(baseStyle);
        ImGui::NewFrame();

        DrawUi();

        ImGui::Render();
        const float cc[4] = {0.06f,0.06f,0.08f,1.f};
        g_pd3dDeviceContext->OMSetRenderTargets(1, &g_mainRTV, nullptr);
        g_pd3dDeviceContext->ClearRenderTargetView(g_mainRTV, cc);
        ImGui_ImplDX11_RenderDrawData(ImGui::GetDrawData());
        g_pSwapChain->Present(1, 0);
    }

    ShutdownControllerSession();

    ImGui_ImplDX11_Shutdown();
    ImGui_ImplWin32_Shutdown();
    ImGui::DestroyContext();
    CleanupDX11();
    if (g_hwnd) {
        DestroyWindow(g_hwnd);
        g_hwnd = nullptr;
    }
    UnregisterClassW(wc.lpszClassName, hInst);
    winrt::uninit_apartment();
    return 0;
}
