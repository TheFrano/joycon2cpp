#pragma once
#include <vector>
#include <utility>
#include <cstdint>
#include <string>
#include "ControllerReports.h"
#include "MotionRemap.h"

enum class JoyConSide { Left, Right };
enum class JoyConOrientation { Upright, Sideways };
enum class GyroSource { Both, Left, Right };
enum class GyroMode { Raw, DsuUdp };
enum class DpadMode { Off, On };
enum class RemapSideways { Yes, No };

struct StickData {
    int16_t x;
    int16_t y;
    BYTE rx;
    BYTE ry;
};

struct MotionData {
    SHORT gyroX, gyroY, gyroZ;
    SHORT accelX, accelY, accelZ;
};

struct StickCalibration {
    int centerX = 2048;
    int centerY = 2048;
    int minX = 0;
    int maxX = 4095;
    int minY = 0;
    int maxY = 4095;
};

struct CalibrationProfile {
    std::string name;
    StickCalibration leftStick;
    StickCalibration rightStick;
};

void LoadCalibrationProfiles(const std::string& path);
void SaveCalibrationProfiles(const std::string& path);
void ExtractRawStick(const std::vector<uint8_t>& buffer, bool isLeft, int& outX, int& outY);
const std::vector<CalibrationProfile>& GetCalibrationProfiles();
void AddCalibrationProfile(const CalibrationProfile& profile);
void DeleteCalibrationProfile(int index);
int GetActiveCalibrationIndex();
void SetActiveCalibrationIndex(int index);
CalibrationProfile GetActiveCalibration();

DS4_REPORT_EX GenerateDS4Report(const std::vector<uint8_t>& buffer, JoyConSide side, JoyConOrientation orientation, DpadMode dpadMode = DpadMode::On, RemapSideways remapSideways = RemapSideways::No, bool swapABXY = false);
DS4_REPORT_EX GenerateDualJoyConDS4Report(const std::vector<uint8_t>& leftBuffer, const std::vector<uint8_t>& rightBuffer, GyroSource gyroSource, DpadMode leftDpadMode = DpadMode::On, bool swapABXY = false);
DS4_REPORT_EX GenerateProControllerReport(const std::vector<uint8_t>& buffer, bool swapABXY = false);
DS4_REPORT_EX GenerateNSOGCReport(const std::vector<uint8_t>& buffer, bool triggersAsShoulders = false, bool swapABXY = false);
XUSB_REPORT ConvertToXbox360Report(const DS4_REPORT_EX& source, bool homePressed = false);
void ApplySwapABXY(DS4_REPORT_EX& report);
uint32_t ExtractButtonState(const std::vector<uint8_t>& buffer);
std::pair<int16_t, int16_t> GetRawOpticalMouse(const std::vector<uint8_t>& buffer);
StickData DecodeJoystick(const std::vector<uint8_t>& buffer, JoyConSide side, JoyConOrientation orientation);
MotionData DecodeMotionRaw(const std::vector<uint8_t>& buffer);

MotionAxisMap GetMotionAxisMap();
void SetMotionAxisMap(const MotionAxisMap& map);
