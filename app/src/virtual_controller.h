#pragma once

#include "JoyConDecoder.h"

#include <optional>

struct VirtualController {
    PVIGEM_TARGET handle = nullptr;
    VIGEM_TARGET_TYPE type = DualShock4Wired;
};

bool InitViGEm();
void ShutdownViGEm();
VirtualController AddVirtualController(VIGEM_TARGET_TYPE type);
void RemoveVirtualController(const VirtualController& controller);
void SubmitInput(const VirtualController& controller, const DS4_REPORT_EX& report, bool homePressed = false);
std::optional<float> ReadRumble(const VirtualController& controller);
