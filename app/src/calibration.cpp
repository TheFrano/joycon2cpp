#include "calibration.h"

#include "JoyConDecoder.h"

#include <algorithm>

CalibWizard g_calib;
std::mutex g_calibBufMutex;

void ResetCalib(bool isLeft) {
    std::lock_guard lock(g_calibBufMutex);
    g_calib.active        = true;
    g_calib.step          = 0;
    g_calib.isLeft        = isLeft;
    g_calib.rawX          = 2048;
    g_calib.rawY          = 2048;
    g_calib.centerX       = 2048;
    g_calib.centerY       = 2048;
    g_calib.minX          = 4095;
    g_calib.maxX          = 0;
    g_calib.minY          = 4095;
    g_calib.maxY          = 0;
    g_calib.capturing     = false;
    g_calib.captureFrames = 0;
    g_calib.lastBuf.clear();
}

void FeedCalibBuffer(const std::vector<uint8_t>& buf, std::optional<bool> isLeftSide) {
    std::lock_guard lock(g_calibBufMutex);
    if (!g_calib.active || (isLeftSide && g_calib.isLeft != *isLeftSide)) return;
    g_calib.lastBuf = buf;
}

void UpdateCalibLiveValues() {
    if (g_calib.lastBuf.size() < 16) return;
    ExtractRawStick(g_calib.lastBuf, g_calib.isLeft, g_calib.rawX, g_calib.rawY);
    if (g_calib.capturing) {
        g_calib.minX = std::min(g_calib.minX, g_calib.rawX);
        g_calib.maxX = std::max(g_calib.maxX, g_calib.rawX);
        g_calib.minY = std::min(g_calib.minY, g_calib.rawY);
        g_calib.maxY = std::max(g_calib.maxY, g_calib.rawY);
        ++g_calib.captureFrames;
    }
}
