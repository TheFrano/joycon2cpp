#pragma once

#include "JoyConDecoder.h"

#include <atomic>
#include <mutex>

enum class UpdatePolicy { LowLatency, Balanced120Hz, Legacy60Hz };
enum ControllerType { SingleJoyCon = 1, DualJoyCon = 2, ProController = 3, NSOGCController = 4 };

enum class ButtonMapping {
    NONE, L3, R3, L1, R1, L2, R2,
    CROSS, CIRCLE, SQUARE, TRIANGLE,
    SHARE, OPTIONS,
    DPAD_UP, DPAD_DOWN, DPAD_LEFT, DPAD_RIGHT
};

struct GLGRLayout {
    char name[64] = "Layout 1";
    ButtonMapping glMapping = ButtonMapping::NONE;
    ButtonMapping grMapping = ButtonMapping::NONE;
};

struct ProControllerConfig {
    std::vector<GLGRLayout> layouts;
    int activeLayoutIndex = 0;
};

inline constexpr int UiScalePercents[] = {0, 100, 125, 150, 175, 200};

struct RuntimeOptions {
    int uiScalePercent = 0; // Zero follows the display.
    bool latencyMetrics = false;
    std::atomic<UpdatePolicy> updatePolicy{UpdatePolicy::LowLatency};
    char latencyCsvPath[256] = "latency_benchmark.csv";
    std::atomic<bool> swapABXY{false};
    bool gcTriggersAsShoulders = false;
    VIGEM_TARGET_TYPE outputType = DualShock4Wired;
};

struct PlayerConfig {
    ControllerType controllerType = SingleJoyCon;
    JoyConSide     joyconSide        = JoyConSide::Left;
    JoyConOrientation joyconOrientation = JoyConOrientation::Upright;
    GyroSource     gyroSource        = GyroSource::Both;
    GyroMode       gyroMode          = GyroMode::Raw;
    bool           mouseEnabled      = true;  
    DpadMode       dpadMode          = DpadMode::On; 
    RemapSideways  remapSideways     = RemapSideways::No; 
};

extern RuntimeOptions g_opts;
extern ControllerType g_lastControllerType;
extern ProControllerConfig g_proConfig;
extern std::mutex g_proConfigMutex;

extern const char* const BtnMapNames[17];
const char* BtnMapStr(ButtonMapping mapping);
void LoadInputSettings();
void SaveInputSettings();
void LoadProConfig();
void SaveProConfig();
void LoadGyroAxisMap();
void SaveGyroAxisMap();
