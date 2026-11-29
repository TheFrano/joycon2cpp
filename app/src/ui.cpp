#include "ui.h"

#include "app_log.h"
#include "calibration.h"
#include "controller_session.h"
#include "settings.h"

#include "imgui.h"

#include <algorithm>
#include <cfloat>
#include <cstdio>

enum class AppScreen { Setup, Connecting, Running };

static AppScreen g_screen = AppScreen::Setup;
static bool g_showLayoutManager = false;
static std::vector<PlayerConfig> g_playerConfigs;

static float UiPixels(float pixels) {
    return pixels * ImGui::GetStyle().FontScaleMain;
}

static ImVec2 UiSize(float width, float height) {
    const auto available = ImGui::GetIO().DisplaySize;
    return {std::min(UiPixels(width), available.x), std::min(UiPixels(height), available.y)};
}

static void DrawUiScale() {
    constexpr const char* labels[] = {"Auto", "100%", "125%", "150%", "175%", "200%"};
    static_assert(IM_ARRAYSIZE(labels) == IM_ARRAYSIZE(UiScalePercents));
    int index = 0;
    for (int i = 0; i < IM_ARRAYSIZE(UiScalePercents); ++i) {
        if (UiScalePercents[i] == g_opts.uiScalePercent) index = i;
    }
    ImGui::SetNextItemWidth(UiPixels(120));
    if (ImGui::Combo("UI scale", &index, labels, IM_ARRAYSIZE(labels))) {
        g_opts.uiScalePercent = UiScalePercents[index];
        SaveInputSettings();
    }
}

static void DrawSwapCheckbox(const char* label) {
    bool swap = g_opts.swapABXY.load();
    if (ImGui::Checkbox(label, &swap)) {
        g_opts.swapABXY = swap;
        SaveInputSettings();
    }
}

static void HelpMarker(const char* txt) {
    ImGui::TextDisabled("(?)");
    if (ImGui::IsItemHovered()) { ImGui::BeginTooltip(); ImGui::TextUnformatted(txt); ImGui::EndTooltip(); }
}

static void DrawGyroAxisMapUI() {
    ImGui::PushID("gyroaxismap");
    MotionAxisMap m = GetMotionAxisMap();
    bool changed = false;

    const char* presets[] = {
        "Raw - as the controller sends it (Cemu)",
        "Switch -> DS4 axes (Switch emulators)",
        "Custom"
    };
    int preset = (m == MotionAxisMapRaw()) ? 0 : (m == MotionAxisMapSwitchToDS4()) ? 1 : 2;
    ImGui::SetNextItemWidth(UiPixels(320));
    if (ImGui::Combo("Gyro axis mapping", &preset, presets, 3)) {
        if (preset == 0)      { m = MotionAxisMapRaw();          changed = true; }
        else if (preset == 1) { m = MotionAxisMapSwitchToDS4();  changed = true; }
    }
    ImGui::SameLine();
    HelpMarker("The Switch 2 controllers report gyro/accel in Nintendo axis order, DS4/DSU expect a different one.\n"
               "If swinging left/right in a Switch emulator registers as a twist (or the other way round), use\n"
               "\"Switch -> DS4 axes\". Keep \"Raw\" for Cemu if it already works for you.\n"
               "Applies immediately to every connected controller, for both DSU and the virtual DS4.");

    const char* outNames[] = { "Pitch (X) from", "Yaw (Y) from  ", "Roll (Z) from " };
    const char* srcNames[] = { "Raw X", "Raw Y", "Raw Z" };
    for (int i = 0; i < 3; ++i) {
        ImGui::PushID(i);
        ImGui::AlignTextToFramePadding();
        ImGui::TextUnformatted(outNames[i]);
        ImGui::SameLine();
        ImGui::SetNextItemWidth(UiPixels(80));
        if (ImGui::Combo("##src", &m.src[i], srcNames, 3)) changed = true;
        ImGui::SameLine();
        if (ImGui::Checkbox("Invert", &m.invert[i])) changed = true;
        ImGui::PopID();
    }

    if (changed) { SetMotionAxisMap(m); SaveGyroAxisMap(); }
    ImGui::PopID();
}

static void DrawPlayerConfigRow(int i, PlayerConfig& cfg) {
    ImGui::PushID(i);
    ImGui::TableNextRow();

    ImGui::TableSetColumnIndex(0);
    ImGui::Text("Player %d", i+1);

    ImGui::TableSetColumnIndex(1);
    const char* ctypes[] = {"Single JoyCon","Dual JoyCon","Pro Controller","NSO GC"};
    int ct = (int)cfg.controllerType - 1;
    ImGui::SetNextItemWidth(-1);
    if (ImGui::Combo("##type", &ct, ctypes, 4)) {
        cfg.controllerType = static_cast<ControllerType>(ct + 1);
        g_lastControllerType = cfg.controllerType;
        SaveInputSettings();
    }

    ImGui::TableSetColumnIndex(2);
    if (cfg.controllerType == SingleJoyCon) {
        const char* sides[] = {"Left","Right"};
        int s = (cfg.joyconSide == JoyConSide::Left) ? 0 : 1;
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Combo("##side", &s, sides, 2))
            cfg.joyconSide = s==0 ? JoyConSide::Left : JoyConSide::Right;
    } else ImGui::TextDisabled("—");

    ImGui::TableSetColumnIndex(3);
    if (cfg.controllerType == SingleJoyCon) {
        const char* orients[] = {"Upright","Sideways"};
        int o = (cfg.joyconOrientation == JoyConOrientation::Upright) ? 0 : 1;
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Combo("##orient", &o, orients, 2))
            cfg.joyconOrientation = o==0 ? JoyConOrientation::Upright : JoyConOrientation::Sideways;
    } else ImGui::TextDisabled("—");

    ImGui::TableSetColumnIndex(4);
    if (cfg.controllerType == DualJoyCon) {
        const char* gs[] = {"Both","Left","Right"};
        int g = (cfg.gyroSource==GyroSource::Both)?0:(cfg.gyroSource==GyroSource::Left)?1:2;
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Combo("##gyrosrc", &g, gs, 3))
            cfg.gyroSource = g==0?GyroSource::Both:g==1?GyroSource::Left:GyroSource::Right;
    } else ImGui::TextDisabled("—");

    ImGui::TableSetColumnIndex(5);
    if (cfg.controllerType != NSOGCController) {
        const char* gm[] = {"Raw","DSU UDP"};
        int gv = (cfg.gyroMode==GyroMode::Raw)?0:1;
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Combo("##gyromode", &gv, gm, 2)) {
            cfg.gyroMode = gv==0?GyroMode::Raw:GyroMode::DsuUdp;
        }
    } else ImGui::TextDisabled("—");

    ImGui::TableSetColumnIndex(6);
    if (cfg.controllerType == SingleJoyCon) {
        ImGui::SetNextItemWidth(-1);
        ImGui::Checkbox("##mouse", &cfg.mouseEnabled);
    } else ImGui::TextDisabled("—");

    ImGui::TableSetColumnIndex(7);
    const bool leftJoyConDpadApplies =
        (cfg.controllerType == SingleJoyCon && cfg.joyconSide == JoyConSide::Left);
    if (leftJoyConDpadApplies) {
        const char* dp[] = {"Off","On"};
        int dv = (cfg.dpadMode==DpadMode::Off)?0:1;
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Combo("##dpad", &dv, dp, 2))
            cfg.dpadMode = dv==0?DpadMode::Off:DpadMode::On;
    } else ImGui::TextDisabled("—");


    ImGui::TableSetColumnIndex(8);
    const bool remapApplies = (cfg.controllerType == SingleJoyCon) &&
        (cfg.joyconOrientation == JoyConOrientation::Sideways);
    if (remapApplies) {
        bool remapChecked = (cfg.remapSideways == RemapSideways::Yes);
        ImGui::SetNextItemWidth(-1);
        if (ImGui::Checkbox("##remap", &remapChecked))
            cfg.remapSideways = remapChecked ? RemapSideways::Yes : RemapSideways::No;
    } else ImGui::TextDisabled("—");


    ImGui::PopID();
}

static void DrawSetupScreen() {
    ImGuiIO& io = ImGui::GetIO();
    ImGui::SetNextWindowPos({0,0}); ImGui::SetNextWindowSize(io.DisplaySize);
    if (io.DisplaySize.x < UiPixels(880))
        ImGui::SetNextWindowContentSize({UiPixels(860), 0});
    ImGui::Begin("##setup", nullptr,
        ImGuiWindowFlags_NoTitleBar|ImGuiWindowFlags_NoResize|ImGuiWindowFlags_NoMove|ImGuiWindowFlags_NoCollapse|ImGuiWindowFlags_HorizontalScrollbar);

    ImGui::Spacing();
    ImGui::SetCursorPosX((io.DisplaySize.x - ImGui::CalcTextSize("joycon2cpp").x) * 0.5f);
    ImGui::TextColored({0.4f,0.8f,1.f,1.f}, "joycon2cpp");
    ImGui::Separator(); ImGui::Spacing();

    const char* outputs[] = {"DualShock 4", "Xbox 360"};
    int outputIndex = g_opts.outputType == Xbox360Wired ? 1 : 0;
    ImGui::SetNextItemWidth(UiPixels(180));
    if (ImGui::Combo("Virtual controller output", &outputIndex, outputs, 2)) {
        g_opts.outputType = outputIndex == 1 ? Xbox360Wired : DualShock4Wired;
        SaveInputSettings();
    }
    if (g_opts.outputType == Xbox360Wired)
        ImGui::TextDisabled("For motion controls on Joy-Con or Pro Controller, select DSU UDP.");
    ImGui::Spacing();

    if (ImGui::CollapsingHeader("Players", ImGuiTreeNodeFlags_DefaultOpen)) {
        ImGui::Spacing();
        if (ImGui::BeginTable("players", 9,
            ImGuiTableFlags_Borders|ImGuiTableFlags_RowBg|ImGuiTableFlags_SizingStretchProp)) {
            ImGui::TableSetupColumn("Player",       ImGuiTableColumnFlags_WidthFixed, UiPixels(60));
            ImGui::TableSetupColumn("Type",         ImGuiTableColumnFlags_WidthStretch, 1.4f);
            ImGui::TableSetupColumn("Side",         ImGuiTableColumnFlags_WidthStretch, 0.8f);
            ImGui::TableSetupColumn("Orientation",  ImGuiTableColumnFlags_WidthStretch, 0.9f);
            ImGui::TableSetupColumn("Gyro Source",  ImGuiTableColumnFlags_WidthStretch, 0.9f);
            ImGui::TableSetupColumn("Gyro Output",  ImGuiTableColumnFlags_WidthStretch, 1.2f);
            ImGui::TableSetupColumn("Mouse",        ImGuiTableColumnFlags_WidthStretch, 0.7f);
            ImGui::TableSetupColumn("D-Pad",        ImGuiTableColumnFlags_WidthStretch, 1.1f);
            ImGui::TableSetupColumn("Remap",        ImGuiTableColumnFlags_WidthStretch, 0.9f);
            ImGui::TableHeadersRow();

            for (int i = 0; i < (int)g_playerConfigs.size(); ++i)
                DrawPlayerConfigRow(i, g_playerConfigs[i]);

            ImGui::EndTable();
        }
        ImGui::Spacing();
        if (ImGui::Button("+ Add Player") && g_playerConfigs.size() < 4)
            g_playerConfigs.push_back({g_lastControllerType});
        ImGui::SameLine();
        if (ImGui::Button("- Remove Last") && g_playerConfigs.size() > 1)
            g_playerConfigs.pop_back();
        ImGui::Spacing();
    }

    if (ImGui::CollapsingHeader("Settings")) {
        ImGui::Spacing();
        ImGui::Indent(UiPixels(10));

        DrawUiScale();
        const char* policies[] = {"Low Latency (immediate)","Balanced 120Hz","Legacy 60Hz"};
        int pol = (int)g_opts.updatePolicy.load();
        ImGui::SetNextItemWidth(UiPixels(220));
        if (ImGui::Combo("Update Policy", &pol, policies, 3))
            g_opts.updatePolicy = (UpdatePolicy)pol;
        ImGui::SameLine(); HelpMarker("Low Latency forwards every BLE packet immediately.\nBalanced/Legacy cap the output rate.");

        ImGui::Checkbox("Record latency metrics to CSV", &g_opts.latencyMetrics);
        if (g_opts.latencyMetrics) {
            ImGui::SetNextItemWidth(UiPixels(300));
            ImGui::InputText("CSV path", g_opts.latencyCsvPath, sizeof(g_opts.latencyCsvPath));
        }

        DrawSwapCheckbox("Swap A/B and X/Y buttons");
        ImGui::SameLine(); HelpMarker("Swaps Nintendo A<->B and X<->Y for every connected controller (Single JoyCon, Dual JoyCon, Pro Controller, and NSO GC).");
        if (ImGui::Checkbox("Map NSO GameCube ZL/ZR clicks to L1/R1", &g_opts.gcTriggersAsShoulders))
            SaveInputSettings();

        DrawGyroAxisMapUI();

        ImGui::Unindent(UiPixels(10));
        ImGui::Spacing();
    }

    if (ImGui::CollapsingHeader("Stick Calibration")) {
        ImGui::Spacing();
        ImGui::Indent(UiPixels(10));
        ImGui::TextWrapped("Calibrate after connecting. Connect your controllers first, then open this panel in-session.");

        const auto& cal = GetActiveCalibration();
        ImGui::Spacing();
        if (ImGui::BeginTable("calvals", 4, ImGuiTableFlags_Borders|ImGuiTableFlags_SizingStretchSame)) {
            ImGui::TableSetupColumn("Stick"); ImGui::TableSetupColumn("Center");
            ImGui::TableSetupColumn("Range X"); ImGui::TableSetupColumn("Range Y");
            ImGui::TableHeadersRow();
            ImGui::TableNextRow();
            ImGui::TableSetColumnIndex(0); ImGui::Text("Left");
            ImGui::TableSetColumnIndex(1); ImGui::Text("%d, %d", cal.leftStick.centerX, cal.leftStick.centerY);
            ImGui::TableSetColumnIndex(2); ImGui::Text("%d–%d", cal.leftStick.minX, cal.leftStick.maxX);
            ImGui::TableSetColumnIndex(3); ImGui::Text("%d–%d", cal.leftStick.minY, cal.leftStick.maxY);
            ImGui::TableNextRow();
            ImGui::TableSetColumnIndex(0); ImGui::Text("Right");
            ImGui::TableSetColumnIndex(1); ImGui::Text("%d, %d", cal.rightStick.centerX, cal.rightStick.centerY);
            ImGui::TableSetColumnIndex(2); ImGui::Text("%d–%d", cal.rightStick.minX, cal.rightStick.maxX);
            ImGui::TableSetColumnIndex(3); ImGui::Text("%d–%d", cal.rightStick.minY, cal.rightStick.maxY);
            ImGui::EndTable();
        }

        ImGui::Spacing();
        if (ImGui::Button("Reset to defaults")) {
            AddCalibrationProfile(CalibrationProfile{"Default"});
            while (GetCalibrationProfiles().size() > 1)
                DeleteCalibrationProfile(0);
            SetActiveCalibrationIndex(0);
            SaveCalibrationProfiles("calibration.json");
        }
        ImGui::Unindent(UiPixels(10));
        ImGui::Spacing();
    }

    bool hasProController = false;
    for (auto& pc : g_playerConfigs) if (pc.controllerType == ProController) { hasProController = true; break; }
    if (hasProController && ImGui::CollapsingHeader("Pro Controller GL/GR Layouts")) {
        std::lock_guard lock(g_proConfigMutex);
        ImGui::Spacing();
        ImGui::Indent(UiPixels(10));
        ImGui::Text("Active layout: %s", g_proConfig.layouts[g_proConfig.activeLayoutIndex].name);
        ImGui::Spacing();
        for (int i = 0; i < (int)g_proConfig.layouts.size(); ++i) {
            ImGui::PushID(i);
            auto& lay = g_proConfig.layouts[i];
            bool isActive = (i == g_proConfig.activeLayoutIndex);
            if (isActive) ImGui::PushStyleColor(ImGuiCol_Header, ImGui::GetStyleColorVec4(ImGuiCol_HeaderActive));
            bool open = ImGui::TreeNodeEx(lay.name, ImGuiTreeNodeFlags_Framed);
            if (isActive) ImGui::PopStyleColor();
            if (open) {
                ImGui::InputText("Name##n", lay.name, 64);
                int gl = (int)lay.glMapping, gr = (int)lay.grMapping;
                ImGui::SetNextItemWidth(UiPixels(160)); ImGui::Combo("GL##gl", &gl, BtnMapNames, 17); lay.glMapping=(ButtonMapping)gl;
                ImGui::SameLine();
                ImGui::SetNextItemWidth(UiPixels(160)); ImGui::Combo("GR##gr", &gr, BtnMapNames, 17); lay.grMapping=(ButtonMapping)gr;
                ImGui::Spacing();
                if (!isActive && ImGui::Button("Set Active")) { g_proConfig.activeLayoutIndex=i; SaveProConfig(); }
                ImGui::SameLine();
                if (g_proConfig.layouts.size()>1 && ImGui::Button("Delete")) {
                    g_proConfig.layouts.erase(g_proConfig.layouts.begin()+i);
                    if (g_proConfig.activeLayoutIndex>=(int)g_proConfig.layouts.size())
                        g_proConfig.activeLayoutIndex=(int)g_proConfig.layouts.size()-1;
                    SaveProConfig(); ImGui::TreePop(); ImGui::PopID(); break;
                }
                SaveProConfig();
                ImGui::TreePop();
            }
            ImGui::PopID();
        }
        if (ImGui::Button("+ New Layout")) {
            GLGRLayout nl; snprintf(nl.name,64,"Layout %d",(int)g_proConfig.layouts.size()+1);
            g_proConfig.layouts.push_back(nl); SaveProConfig();
        }
        ImGui::Unindent(UiPixels(10));
        ImGui::Spacing();
    }

    ImGui::Spacing(); ImGui::Separator(); ImGui::Spacing();

    const float btnW = UiPixels(180);
    ImGui::SetCursorPosX((io.DisplaySize.x - btnW) * 0.5f);
    ImGui::PushStyleColor(ImGuiCol_Button,        {0.2f,0.6f,0.2f,1.f});
    ImGui::PushStyleColor(ImGuiCol_ButtonHovered, {0.3f,0.75f,0.3f,1.f});
    ImGui::PushStyleColor(ImGuiCol_ButtonActive,  {0.15f,0.5f,0.15f,1.f});
    bool doConnect = ImGui::Button("Connect Controllers", {btnW, UiPixels(36)});
    ImGui::PopStyleColor(3);

    if (doConnect && !g_playerConfigs.empty()) {
        StartControllerSession(g_playerConfigs);
        g_screen = AppScreen::Connecting;
    }

    ImGui::End();
}

static void DrawConnectingScreen() {
    ImGuiIO& io = ImGui::GetIO();
    ImGui::SetNextWindowPos({0,0}); ImGui::SetNextWindowSize(io.DisplaySize);
    ImGui::Begin("##connecting", nullptr,
        ImGuiWindowFlags_NoTitleBar|ImGuiWindowFlags_NoResize|ImGuiWindowFlags_NoMove);

    ImGui::Spacing();
    ImGui::SetCursorPosX((io.DisplaySize.x - ImGui::CalcTextSize("Connecting...").x)*0.5f);
    ImGui::TextColored({0.4f,0.8f,1.f,1.f}, "Connecting...");
    ImGui::Spacing(); ImGui::Separator(); ImGui::Spacing();

    const auto progress = GetConnectionProgress();
    if (!progress.error.empty()) {
        ImGui::TextColored({1.f,0.3f,0.3f,1.f}, "Error: %s", progress.error.c_str());
        ImGui::Spacing();
        if (ImGui::Button("Back to Setup")) { g_screen=AppScreen::Setup; }
    } else {
        for (const auto& t : progress.tasks) {
            if (t.done) {
                ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "[OK] %s", t.label.c_str());
            } else {
                static float spin = 0.f; spin += ImGui::GetIO().DeltaTime * 3.f;
                const char* spinners[] = {"|","/","-","\\"};
                ImGui::TextColored({1.f,0.8f,0.2f,1.f}, "[%s] %s — %s",
                    spinners[(int)(spin)%4], t.label.c_str(), t.statusMsg.c_str());
                break;
            }
        }

        ImGui::Spacing();
        if (progress.done) {
            ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "All controllers connected!");
            ImGui::Spacing();
            const float bw = UiPixels(120);
            ImGui::SetCursorPosX((io.DisplaySize.x-bw)*0.5f);
            ImGui::PushStyleColor(ImGuiCol_Button,{0.2f,0.6f,0.2f,1.f});
            ImGui::PushStyleColor(ImGuiCol_ButtonHovered,{0.3f,0.75f,0.3f,1.f});
            ImGui::PushStyleColor(ImGuiCol_ButtonActive,{0.15f,0.5f,0.15f,1.f});
            if (ImGui::Button("Start!", {bw, UiPixels(36)})) g_screen=AppScreen::Running;
            ImGui::PopStyleColor(3);
        }
    }
    ImGui::End();
}

static void DrawCalibWizard() {
    std::lock_guard lock(g_calibBufMutex);
    if (!g_calib.active) return;
    UpdateCalibLiveValues();

    ImGui::OpenPopup("Stick Calibration Wizard");
    ImVec2 center = ImGui::GetMainViewport()->GetCenter();
    ImGui::SetNextWindowPos(center, ImGuiCond_Always, {0.5f,0.5f});
    ImGui::SetNextWindowSize(UiSize(480, 360), ImGuiCond_Always);

    if (ImGui::BeginPopupModal("Stick Calibration Wizard", &g_calib.active)) {
        const char* stickName = g_calib.isLeft ? "Left Stick" : "Right Stick";
        ImGui::TextColored({0.4f,0.8f,1.f,1.f}, "Calibrating: %s", stickName);
        ImGui::Separator(); ImGui::Spacing();

        ImGui::Text("Raw X: %4d   Raw Y: %4d", g_calib.rawX, g_calib.rawY);
        ImGui::Spacing();

        if (g_calib.step == 0) {
            ImGui::TextWrapped("This wizard will calibrate your stick's center and range.\n\n"
                               "Step 1: Release the stick and let it sit at rest. Then click Capture Center.");
            ImGui::Spacing();
            if (ImGui::Button("Capture Center", UiSize(160, 32))) {
                g_calib.centerX = g_calib.rawX;
                g_calib.centerY = g_calib.rawY;
                g_calib.step = 1;
            }
        } else if (g_calib.step == 1) {
            ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "Center captured: %d, %d", g_calib.centerX, g_calib.centerY);
            ImGui::Spacing();
            ImGui::TextWrapped("Step 2: Slowly rotate the stick all the way around in a full circle to capture the extents.\n"
                               "Click Start Capture, rotate, then click Done.");
            ImGui::Spacing();
            if (!g_calib.capturing) {
                if (ImGui::Button("Start Capturing Extents", UiSize(200, 32))) {
                    g_calib.minX=4095; g_calib.maxX=0; g_calib.minY=4095; g_calib.maxY=0;
                    g_calib.captureFrames=0; g_calib.capturing=true;
                }
            } else {
                ImGui::TextColored({1.f,0.5f,0.1f,1.f}, "Capturing... rotate the stick fully!");
                ImGui::Text("Frames: %d   MinX:%d MaxX:%d MinY:%d MaxY:%d",
                    g_calib.captureFrames, g_calib.minX, g_calib.maxX, g_calib.minY, g_calib.maxY);
                if (ImGui::Button("Done Rotating", UiSize(160, 32))) {
                    g_calib.capturing = false;
                    g_calib.step = 2;
                }
            }
        } else if (g_calib.step == 2) {
            ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "Center: %d, %d", g_calib.centerX, g_calib.centerY);
            ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "X Range: %d – %d", g_calib.minX, g_calib.maxX);
            ImGui::TextColored({0.3f,1.f,0.3f,1.f}, "Y Range: %d – %d", g_calib.minY, g_calib.maxY);
            ImGui::Spacing();
            ImGui::TextWrapped("Review the values above. Click Apply to save, or Redo to recapture.");
            ImGui::Spacing();
            if (ImGui::Button("Apply", UiSize(100, 32))) {
                if (g_calib.minX >= g_calib.maxX || g_calib.minY >= g_calib.maxY
                    || g_calib.captureFrames < 10) {
                    AppLog("Calibration failed: rotate the stick fully before applying.");
                    g_calib.step = 1;
                } else {
                    CalibrationProfile updated = GetActiveCalibration();
                    auto& sc = g_calib.isLeft ? updated.leftStick : updated.rightStick;
                    sc.centerX = g_calib.centerX; sc.centerY = g_calib.centerY;
                    sc.minX = g_calib.minX;       sc.maxX = g_calib.maxX;
                    sc.minY = g_calib.minY;       sc.maxY = g_calib.maxY;
                    int idx = GetActiveCalibrationIndex();
                    AddCalibrationProfile(updated);
                    DeleteCalibrationProfile(idx);
                    SetActiveCalibrationIndex((int)GetCalibrationProfiles().size()-1);
                    SaveCalibrationProfiles("calibration.json");
                    AppLog(std::string("Calibration applied for ") + stickName);
                    g_calib.active = false;
                }
            }
            ImGui::SameLine();
            if (ImGui::Button("Redo", UiSize(100, 32))) { g_calib.step=0; }
        }

        ImGui::Spacing(); ImGui::Separator();
        if (ImGui::Button("Cancel")) g_calib.active=false;
        ImGui::EndPopup();
    }
}

static void DrawLayoutManager() {
    if (!g_showLayoutManager) return;
    ImGui::OpenPopup("GL/GR Layout Manager");
    ImVec2 center = ImGui::GetMainViewport()->GetCenter();
    ImGui::SetNextWindowPos(center, ImGuiCond_Always, {0.5f,0.5f});
    ImGui::SetNextWindowSize(UiSize(500, 400), ImGuiCond_Always);

    if (ImGui::BeginPopupModal("GL/GR Layout Manager", &g_showLayoutManager)) {
        std::lock_guard lock(g_proConfigMutex);
        ImGui::Text("Active: %s", g_proConfig.layouts[g_proConfig.activeLayoutIndex].name);
        ImGui::Separator(); ImGui::Spacing();

        for (int i = 0; i < (int)g_proConfig.layouts.size(); ++i) {
            ImGui::PushID(i);
            auto& lay = g_proConfig.layouts[i];
            bool isActive = (i == g_proConfig.activeLayoutIndex);
            if (isActive) ImGui::PushStyleColor(ImGuiCol_ChildBg, ImVec4(0.15f,0.3f,0.15f,1.f));
            ImGui::BeginChild(ImGui::GetID("##lay"), {-1, UiPixels(80)}, true);
            ImGui::InputText("##name", lay.name, 64);
            ImGui::SameLine();
            if (isActive) ImGui::TextColored({0.3f,1.f,0.3f,1.f},"[ACTIVE]");
            int gl=(int)lay.glMapping, gr=(int)lay.grMapping;
            ImGui::SetNextItemWidth(UiPixels(140)); ImGui::Combo("GL##g", &gl, BtnMapNames, 17); lay.glMapping=(ButtonMapping)gl;
            ImGui::SameLine();
            ImGui::SetNextItemWidth(UiPixels(140)); ImGui::Combo("GR##r", &gr, BtnMapNames, 17); lay.grMapping=(ButtonMapping)gr;
            ImGui::SameLine();
            if (!isActive && ImGui::SmallButton("Set Active")) { g_proConfig.activeLayoutIndex=i; SaveProConfig(); }
            ImGui::SameLine();
            if (g_proConfig.layouts.size()>1 && ImGui::SmallButton("Del")) {
                g_proConfig.layouts.erase(g_proConfig.layouts.begin()+i);
                if (g_proConfig.activeLayoutIndex>=(int)g_proConfig.layouts.size())
                    g_proConfig.activeLayoutIndex=(int)g_proConfig.layouts.size()-1;
                SaveProConfig(); ImGui::EndChild(); if (isActive) ImGui::PopStyleColor(); ImGui::PopID(); break;
            }
            ImGui::EndChild();
            if (isActive) ImGui::PopStyleColor();
            ImGui::PopID();
        }

        ImGui::Spacing();
        if (ImGui::Button("+ New Layout")) {
            GLGRLayout nl; snprintf(nl.name,64,"Layout %d",(int)g_proConfig.layouts.size()+1);
            g_proConfig.layouts.push_back(nl); SaveProConfig();
        }
        ImGui::SameLine();
        if (ImGui::Button("Close")) { g_showLayoutManager=false; SaveProConfig(); }
        ImGui::EndPopup();
    }
}

static void DrawRunningScreen() {
    ImGuiIO& io = ImGui::GetIO();
    ImGui::SetNextWindowPos({0,0}); ImGui::SetNextWindowSize(io.DisplaySize);
    ImGui::Begin("##running", nullptr,
        ImGuiWindowFlags_NoTitleBar|ImGuiWindowFlags_NoResize|ImGuiWindowFlags_NoMove);

    ImGui::TextColored({0.4f,0.8f,1.f,1.f}, "joycon2cpp — Running");
    ImGui::TextDisabled("Output: %s", g_opts.outputType == Xbox360Wired ? "Xbox 360" : "DualShock 4");
    ImGui::SameLine(std::max(ImGui::GetCursorPosX(), io.DisplaySize.x - UiPixels(152)));
    ImGui::PushStyleColor(ImGuiCol_Button,{0.6f,0.2f,0.2f,1.f});
    ImGui::PushStyleColor(ImGuiCol_ButtonHovered,{0.75f,0.3f,0.3f,1.f});
    ImGui::PushStyleColor(ImGuiCol_ButtonActive,{0.5f,0.15f,0.15f,1.f});
    if (ImGui::Button("Disconnect & Exit", UiSize(130, 0))) {
        RequestImmediateExit();
    }
    ImGui::PopStyleColor(3);
    ImGui::Separator(); ImGui::Spacing();

    const auto controllers = GetConnectedControllers();
    if (ImGui::CollapsingHeader("Connected Controllers", ImGuiTreeNodeFlags_DefaultOpen)) {
        ImGui::Indent(UiPixels(10));
        for (const auto& label : controllers.labels)
            ImGui::BulletText("%s", label.c_str());
        ImGui::Unindent(UiPixels(10)); ImGui::Spacing();
    }

    if (ImGui::CollapsingHeader("Stick Calibration")) {
        ImGui::Indent(UiPixels(10));
        ImGui::TextDisabled("Connect a JoyCon first, then calibrate below.");
        ImGui::Spacing();

        const bool hasAny = !controllers.labels.empty();
        if (!hasAny) {
            ImGui::TextColored({1.f,0.6f,0.2f,1.f},"No controllers connected.");
        } else {
            ImGui::Text("Stick to calibrate:");
            ImGui::SameLine();
            if (ImGui::Button("Left Stick##cal")) ResetCalib(true);
            ImGui::SameLine();
            if (ImGui::Button("Right Stick##cal")) ResetCalib(false);
        }

        const auto& cal=GetActiveCalibration();
        ImGui::Spacing();
        ImGui::Text("Left:  center(%d,%d)  X[%d-%d]  Y[%d-%d]",
            cal.leftStick.centerX,cal.leftStick.centerY,
            cal.leftStick.minX,cal.leftStick.maxX,cal.leftStick.minY,cal.leftStick.maxY);
        ImGui::Text("Right: center(%d,%d)  X[%d-%d]  Y[%d-%d]",
            cal.rightStick.centerX,cal.rightStick.centerY,
            cal.rightStick.minX,cal.rightStick.maxX,cal.rightStick.minY,cal.rightStick.maxY);
        ImGui::Unindent(UiPixels(10)); ImGui::Spacing();
    }

    const bool hasProActive = controllers.hasProOrGameCube;
    if (hasProActive && ImGui::CollapsingHeader("GL/GR Layouts")) {
        std::lock_guard lock(g_proConfigMutex);
        ImGui::Indent(UiPixels(10));
        ImGui::Text("Active: %s  (GL: %s, GR: %s)",
            g_proConfig.layouts[g_proConfig.activeLayoutIndex].name,
            BtnMapStr(g_proConfig.layouts[g_proConfig.activeLayoutIndex].glMapping),
            BtnMapStr(g_proConfig.layouts[g_proConfig.activeLayoutIndex].grMapping));
        ImGui::SameLine();
        if (ImGui::Button("Manage Layouts")) g_showLayoutManager = true;
        ImGui::SameLine();
        if (ImGui::Button("Next Layout")) {
            g_proConfig.activeLayoutIndex = (g_proConfig.activeLayoutIndex+1) % (int)g_proConfig.layouts.size();
            SaveProConfig();
        }
        ImGui::Unindent(UiPixels(10)); ImGui::Spacing();
    }

    if (ImGui::CollapsingHeader("Settings")) {
        ImGui::Indent(UiPixels(10));
        DrawUiScale();
        const char* policies[]={"Low Latency","Balanced 120Hz","Legacy 60Hz"};
        int pol=(int)g_opts.updatePolicy.load();
        ImGui::SetNextItemWidth(UiPixels(200));
        if (ImGui::Combo("Update Policy##run",&pol,policies,3))
            g_opts.updatePolicy=(UpdatePolicy)pol;

        DrawSwapCheckbox("Swap A/B and X/Y buttons##run");
        ImGui::SameLine(); HelpMarker("Swaps Nintendo A<->B and X<->Y for every connected controller. Takes effect immediately.");

        DrawGyroAxisMapUI();

        ImGui::Unindent(UiPixels(10)); ImGui::Spacing();
    }

    if (ImGui::CollapsingHeader("Log", ImGuiTreeNodeFlags_DefaultOpen))
    {
        auto logBuffer = GetAppLogText();

        if (ImGui::Button("Copy Log"))
        {
            ImGui::SetClipboardText(logBuffer.c_str());
        }
    
        ImGui::InputTextMultiline(
            "##log",
            logBuffer.data(),
            logBuffer.size() + 1,
            ImVec2(-FLT_MIN, UiPixels(150)),
            ImGuiInputTextFlags_ReadOnly
        );
    }

    if (ConsumeLayoutManagerRequest()) g_showLayoutManager = true;

    DrawCalibWizard();
    DrawLayoutManager();

    ImGui::End();
}

void InitializeUi() {
    if (g_playerConfigs.empty()) g_playerConfigs.push_back({g_lastControllerType});
}

void DrawUi() {
    switch (g_screen) {
        case AppScreen::Setup:      DrawSetupScreen();      break;
        case AppScreen::Connecting: DrawConnectingScreen(); break;
        case AppScreen::Running:    DrawRunningScreen();    break;
    }
}
