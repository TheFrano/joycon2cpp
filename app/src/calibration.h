#pragma once

#include <cstdint>
#include <mutex>
#include <optional>
#include <vector>

struct CalibWizard {
    bool active   = false;
    int  step     = 0;
    bool isLeft   = true;
    int rawX = 2048, rawY = 2048;
    int centerX = 2048, centerY = 2048;
    int minX = 4095, maxX = 0, minY = 4095, maxY = 0;
    bool capturing = false;
    int  captureFrames = 0;
    std::vector<uint8_t> lastBuf;
};
extern CalibWizard g_calib;
extern std::mutex g_calibBufMutex;

void ResetCalib(bool isLeft);
void FeedCalibBuffer(const std::vector<uint8_t>& buffer, std::optional<bool> isLeftSide = std::nullopt);
// The UI holds g_calibBufMutex while reading and updating capture state.
void UpdateCalibLiveValues();
