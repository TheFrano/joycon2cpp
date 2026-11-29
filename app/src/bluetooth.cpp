#include "bluetooth.h"

#include "app_log.h"
#include "controller_session.h"

#include <winrt/Windows.Devices.Bluetooth.Advertisement.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Storage.Streams.h>

#include <algorithm>
#include <chrono>
#include <condition_variable>
#include <iomanip>
#include <memory>
#include <mutex>
#include <optional>
#include <sstream>
#include <stdexcept>
#include <thread>

using namespace winrt;
using namespace Windows::Devices::Bluetooth;
using namespace Windows::Devices::Bluetooth::Advertisement;
using namespace Windows::Devices::Bluetooth::GenericAttributeProfile;
using namespace Windows::Storage::Streams;
using namespace Windows::Foundation;

constexpr uint16_t JOYCON_MANUFACTURER_ID = 1363;
const wchar_t* GAMECUBE_ENABLE_UUID = L"00c5af5d-1964-4e30-8f51-1956f96bd282";
const wchar_t* INPUT_REPORT_UUID  = L"ab7de9be-89fe-49ad-828f-118f09df7fd2";
const wchar_t* WRITE_COMMAND_UUID = L"649d4ac9-8eb7-4e6c-af44-1ea54fe5f005";


const wchar_t* CMD_RESPONSE_UUID_BASIC = L"c765a961-d9d8-4d36-a20a-5315b111836a";
const wchar_t* CMD_RESPONSE_UUID_L     = L"63a3810f-aec7-474b-9010-3d52403cb996";
const wchar_t* CMD_RESPONSE_UUID_R     = L"640ca58e-0e88-410c-a7f3-426faf2b690b";
const wchar_t* CMD_RESPONSE_UUID_PRO   = L"506d9f7d-4278-4e95-a549-326ba77657e0";
const wchar_t* CMD_RESPONSE_UUID_GC    = L"46f6ad29-cdaf-4569-a2fe-339020b94604";

const wchar_t* RUMBLE_CHAR_UUID_L   = L"ce49a830-dced-48ae-931e-c8cf88aadbea";
const wchar_t* RUMBLE_CHAR_UUID_R   = L"65a724b3-f1e7-4a61-8078-a342376b27ff";
const wchar_t* RUMBLE_CHAR_UUID_PRO = L"3dacbc7e-6955-40b5-8eaf-6f9809e8b379";
const wchar_t* RUMBLE_CHAR_UUID_GC  = L"af95885e-44b3-4a24-9cf0-483cc129469a";

const wchar_t* VIBRATION_CHAR_UUID_L = L"289326cb-a471-485d-a8f4-240c14f18241";
const wchar_t* VIBRATION_CHAR_UUID_R = L"fa19b0fb-cd1f-46a7-84a1-bbb09e00c149";
const wchar_t* VIBRATION_CHAR_UUID_PRO = L"cc483f51-9258-427d-a939-630c31f72b05";
const wchar_t* VIBRATION_CHAR_UUID_GC  = L"3f8fb670-ab25-45bf-b540-38c72834d064";

static std::string HexBytes(const std::vector<uint8_t>& bytes) {
    std::string hex;
    hex.reserve(bytes.size() * 3);
    for (auto b : bytes) {
        char buf[4];
        sprintf_s(buf, "%02X ", b);
        hex += buf;
    }
    return hex;
}

static void AttachCommandResponseLogger(
    GattCharacteristic const& ch,
    const std::string& name,
    GattClientCharacteristicConfigurationDescriptorValue cccValue =
        GattClientCharacteristicConfigurationDescriptorValue::Notify)
{
    if (!ch) {
        return;
    }

    ch.ValueChanged([name](GattCharacteristic const&, GattValueChangedEventArgs const& args) {
        if (IsControllerShutdownRequested()) return;
        auto rdr = DataReader::FromBuffer(args.CharacteristicValue());
        std::vector<uint8_t> buf(rdr.UnconsumedBufferLength());
        rdr.ReadBytes(buf);


        if (buf.size() >= 8) {
            char tmp[160];
            sprintf_s(tmp,"[CMDRESP] parsed cmd=0x%02X sub=0x%02X ack0=0x%02X ack1=0x%02X transport=0x%02X",buf[0], buf[3], buf[4], buf[5], buf[2]);
        }
    });

    try {
        auto status = ch.WriteClientCharacteristicConfigurationDescriptorAsync(cccValue).get();
    } catch (...) { }
}

void SendGenericCommand(GattCharacteristic const& ch, uint8_t cmdId, uint8_t subId, const std::vector<uint8_t>& data) {
    if (IsControllerShutdownRequested()) return;
    if (!ch) {
        return;
    }

    std::vector<uint8_t> pkt;
    pkt.reserve(8 + data.size());
    pkt.push_back(cmdId);
    pkt.push_back(0x91);
    pkt.push_back(0x01); 
    pkt.push_back(subId);
    pkt.push_back(0x00);
    pkt.push_back((uint8_t)data.size());
    pkt.push_back(0x00);
    pkt.push_back(0x00);
    pkt.insert(pkt.end(), data.begin(), data.end());

    DataWriter w;
    w.WriteBytes(pkt);
    try {
        auto status = ch.WriteValueAsync(
            w.DetachBuffer(),
            GattWriteOption::WriteWithoutResponse
        ).get();
    } catch (...) {
        return;
    }
    std::this_thread::sleep_for(std::chrono::milliseconds(50));
}
void SetPlayerLEDs(GattCharacteristic const& ch, uint8_t pat) {
    std::vector<uint8_t> d(8, 0); d[0] = pat;
    SendGenericCommand(ch, 0x09, 0x07, d);
}

static void SendVibrationSample(GattCharacteristic const& ch, uint8_t sampleId);

void EmitSound(GattCharacteristic const& ch) {
    SendVibrationSample(ch, 0x04);
}

static void Send0016Command(GattCharacteristic const& ch, const std::vector<uint8_t>& cmd,
                             int prefixSize = 17)
{
    if (!ch || IsControllerShutdownRequested()) return;

    std::vector<uint8_t> pkt(prefixSize, 0x00);
    pkt.insert(pkt.end(), cmd.begin(), cmd.end());

    DataWriter w;
    w.WriteBytes(pkt);
    ch.WriteValueAsync(w.DetachBuffer(), GattWriteOption::WriteWithoutResponse);
}


void SendJoyCon2OfficialInit(GattCharacteristic const& ch)
{
    if (!ch || IsControllerShutdownRequested()) return;

    std::vector<std::vector<uint8_t>> cmds = {
        {0x07,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x00,0x30,0x01,0x00},
        {0x10,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x16,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x0A,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x03,0x00,0x00,0x00},                     
        {0x09,0x91,0x01,0x07,0x00,0x08,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00}, 
        {0x0C,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x37,0x00,0x00,0x00},                     
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x80,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x40,0xC0,0x1F,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x10,0x7E,0x00,0x00,0x40,0x30,0x01,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x18,0x7E,0x00,0x00,0x00,0x31,0x01,0x00},
        {0x11,0x91,0x01,0x03,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x20,0x7E,0x00,0x00,0x60,0x30,0x01,0x00}, 
        {0x0A,0x91,0x01,0x08,0x00,0x14,0x00,0x00,
         0x01,0x59,0x09,0x00,0x00,0xFF,0xFF,0xFF,0xFF,0x35,0x00,0x46,
         0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00},                                        
        {0x11,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x0C,0x91,0x01,0x04,0x00,0x04,0x00,0x00,0x37,0x00,0x00,0x00},                   
    };

    for (auto& cmd : cmds) {
        Send0016Command(ch, cmd, 17); 
        std::this_thread::sleep_for(std::chrono::milliseconds(80));
    }
}

void SendProCon2OfficialInit(GattCharacteristic const& ch)
{
    if (!ch || IsControllerShutdownRequested()) return;

    std::vector<std::vector<uint8_t>> cmds = {
        {0x07,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x00,0x30,0x01,0x00},
        {0x16,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x0A,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x03,0x00,0x00,0x00},                     
        {0x09,0x91,0x01,0x07,0x00,0x08,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00},  
        {0x0C,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x2F,0x00,0x00,0x00},                 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x80,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0xC0,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x40,0xC0,0x1F,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x10,0x7E,0x00,0x00,0x40,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x18,0x7E,0x00,0x00,0x00,0x31,0x01,0x00}, 
        {0x11,0x91,0x01,0x03,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x20,0x7E,0x00,0x00,0x60,0x30,0x01,0x00},
        {0x0A,0x91,0x01,0x08,0x00,0x14,0x00,0x00,
         0x01,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0x35,0x00,0x46,
         0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00},                                         
        {0x0C,0x91,0x01,0x04,0x00,0x04,0x00,0x00,0x2F,0x00,0x00,0x00},                 
    };

    for (auto& cmd : cmds) {
        Send0016Command(ch, cmd, 33);
        std::this_thread::sleep_for(std::chrono::milliseconds(80));
    }
}


void SendNSOGCOfficialInit(GattCharacteristic const& ch)
{
    if (!ch || IsControllerShutdownRequested()) return;

    std::vector<std::vector<uint8_t>> cmds = {
        {0x07,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x00,0x30,0x01,0x00}, 
        {0x10,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x16,0x91,0x01,0x01,0x00,0x00,0x00,0x00},
        {0x0A,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x03,0x00,0x00,0x00},                    
        {0x09,0x91,0x01,0x07,0x00,0x08,0x00,0x00,0x01,0x00,0x00,0x00,0x00,0x00,0x00,0x00},
        {0x0C,0x91,0x01,0x02,0x00,0x04,0x00,0x00,0x27,0x00,0x00,0x00},                    
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x80,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0xC0,0x30,0x01,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x40,0x7E,0x00,0x00,0x40,0xC0,0x1F,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x10,0x7E,0x00,0x00,0x40,0x30,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x18,0x7E,0x00,0x00,0x00,0x31,0x01,0x00}, 
        {0x11,0x91,0x01,0x03,0x00,0x00,0x00,0x00},
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x02,0x7E,0x00,0x00,0x40,0x31,0x01,0x00}, 
        {0x02,0x91,0x01,0x04,0x00,0x08,0x00,0x00,0x20,0x7E,0x00,0x00,0x60,0x30,0x01,0x00},
        {0x0A,0x91,0x01,0x08,0x00,0x14,0x00,0x00,
         0x01,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0xFF,0x35,0x00,0x46,
         0x00,0x00,0x00,0x00,0x00,0x00,0x00,0x00},                                        
        {0x0C,0x91,0x01,0x04,0x00,0x04,0x00,0x00,0x27,0x00,0x00,0x00},                    
    };

    for (auto& cmd : cmds) {
        Send0016Command(ch, cmd, 13); 
        std::this_thread::sleep_for(std::chrono::milliseconds(80));
    }
}

void SendRumble(GattCharacteristic const& ch, float amp, uint8_t& counter)
{
    if (!ch || IsControllerShutdownRequested()) return;


    std::vector<uint8_t> pkt(42, 0x00);
    pkt[0] = 0x00;

    if (amp >= 0.01f) {
        pkt[1] = 0x50 | (counter & 0x0F);

        const uint8_t strong[5] = {0x93, 0x35, 0x36, 0x1C, 0x0D};
        const uint8_t weak[5]   = {0x4B, 0x7D, 0x80, 0x5A, 0x02};

        const uint8_t* p = amp > 0.5f ? strong : weak;
        memcpy(pkt.data() + 2, p, 5);

        counter = (counter + 1) & 0x0F;
    }

    DataWriter w;
    w.WriteBytes(pkt);
    ch.WriteValueAsync(w.DetachBuffer(), GattWriteOption::WriteWithoutResponse);
}


void SendGCRumble(GattCharacteristic const& ch, float amp)
{
    if (!ch || IsControllerShutdownRequested()) return;
    std::vector<uint8_t> pkt(5, 0x00);
    if (amp >= 0.01f) {
        pkt[1] = 0x01;
        pkt[2] = static_cast<uint8_t>(std::min(amp * 255.f, 255.f));
    }
    DataWriter w;
    w.WriteBytes(pkt);
    ch.WriteValueAsync(w.DetachBuffer(), GattWriteOption::WriteWithoutResponse);
}

void SendProRumble(GattCharacteristic const& ch, float amp, uint8_t& counter)
{
    if (!ch || IsControllerShutdownRequested()) return;
    std::vector<uint8_t> pkt(58, 0x00);
    if (amp >= 0.01f) {
        const uint8_t strong[5] = {0x93, 0x35, 0x36, 0x1C, 0x0D};
        const uint8_t weak[5]   = {0x4B, 0x7D, 0x80, 0x5A, 0x02};
        const uint8_t* p = amp > 0.5f ? strong : weak;
        pkt[1] = 0x50 | (counter & 0x0F);
        memcpy(pkt.data() + 2, p, 5); 
        pkt[17] = 0x50 | (counter & 0x0F);
        memcpy(pkt.data() + 18, p, 5); 
        counter = (counter + 1) & 0x0F;
    }
    DataWriter w;
    w.WriteBytes(pkt);
    ch.WriteValueAsync(w.DetachBuffer(), GattWriteOption::WriteWithoutResponse);
}

static void SendVibrationSample(GattCharacteristic const& ch, uint8_t sampleId)
{
    std::vector<uint8_t> data(4, 0);
    data[0] = sampleId;
    SendGenericCommand(ch, 0x0A, 0x02, data);
}
static bool TryParseSwitch2ControllerAd(const std::vector<uint8_t>& d, uint16_t& productId)
{
    if (d.size() < 7) return false;
    if (d[0] != 0x01 || d[1] != 0x00 || d[2] != 0x03) return false;
    if (d[3] != 0x7E || d[4] != 0x05) return false;

    productId = static_cast<uint16_t>(d[5] | (static_cast<uint16_t>(d[6]) << 8));
    return productId >= 0x2060;
}

ConnectedJoyCon BleConnect(const std::function<void(const std::string&)>& statusCb, bool& outSuccess,
                           uint16_t expectedProductId, const std::vector<uint64_t>& connectedAddresses,
                           JoyConSide side) {
    outSuccess = false;
    ConnectedJoyCon cj{};
    BluetoothLEDevice device = nullptr;

    struct ScanResult {
        std::mutex mutex;
        std::condition_variable cv;
        std::optional<uint64_t> address;
        int16_t rssi = 0;
    };
    auto result = std::make_shared<ScanResult>();
    BluetoothLEAdvertisementWatcher watcher;
    watcher.ScanningMode(BluetoothLEScanningMode::Passive);
    auto token = watcher.Received([result, expectedProductId, connectedAddresses]
                                  (auto const&, auto const& args) {
        if (IsControllerShutdownRequested()) return;

        try {
            const uint64_t address = args.BluetoothAddress();
            if (std::find(connectedAddresses.begin(), connectedAddresses.end(), address) != connectedAddresses.end())
                return;

            for (const auto& section : args.Advertisement().ManufacturerData()) {
                if (section.CompanyId() != JOYCON_MANUFACTURER_ID) continue;
                auto reader = DataReader::FromBuffer(section.Data());
                std::vector<uint8_t> data(reader.UnconsumedBufferLength());
                reader.ReadBytes(data);

                uint16_t productId = 0;
                if (!TryParseSwitch2ControllerAd(data, productId) || productId != expectedProductId)
                    continue;
                const auto rssi = args.RawSignalStrengthInDBm();
                {
                    std::lock_guard lock(result->mutex);
                    if (result->address) return;
                    result->address = address;
                    result->rssi = rssi;
                }
                result->cv.notify_one();
                return;
            }
        } catch (const hresult_error&) {
            // Ignore an advertisement whose data could not be read.
        }
    });

    statusCb("Scanning... (hold sync button)");
    try {
        watcher.Start();
    } catch (...) {
        statusCb("BLE scan failed to start");
        return cj;
    }

    std::optional<uint64_t> foundAddress;
    int16_t foundRssi = 0;
    {
        std::unique_lock lock(result->mutex);
        result->cv.wait_for(lock, std::chrono::seconds(30), [&] {
            return result->address.has_value() || IsControllerShutdownRequested();
        });
        foundAddress = result->address;
        foundRssi = result->rssi;
    }

    watcher.Received(token);
    watcher.Stop();
    if (IsControllerShutdownRequested()) {
        statusCb("Cancelled");
        return cj;
    }
    if (!foundAddress) {
        statusCb("Timed out waiting for the selected controller");
        return cj;
    }

    char status[160];
    sprintf_s(status, "Found advertisement PID 0x%04X RSSI %d, opening device...",
              static_cast<unsigned>(expectedProductId), static_cast<int>(foundRssi));
    statusCb(status);
    try {
        device = BluetoothLEDevice::FromBluetoothAddressAsync(*foundAddress).get();
    } catch (...) {
        statusCb("Failed to open BLE device");
        return cj;
    }

    if (!device) {
        statusCb("BLE device opened as null");
        return cj;
    }

    statusCb("Device opened, fetching GATT services...");
    cj.device = device;
    cj.address = *foundAddress;

    GattDeviceServicesResult sr = nullptr;
    for (int att = 1; att <= 10; ++att) {
        sr = device.GetGattServicesAsync(BluetoothCacheMode::Uncached).get();
        if (sr.Status() == GattCommunicationStatus::Success) break;
        statusCb("Retrying GATT (" + std::to_string(att) + "/10)...");
        std::this_thread::sleep_for(std::chrono::milliseconds(500));
    }
    if (!sr || sr.Status() != GattCommunicationStatus::Success) {
        statusCb("Failed to get GATT services. Re-pair/forget the device.");
        return cj;
    }
    GattCharacteristic gcEnable = nullptr;
    for (auto svc : sr.Services()) {
        auto cr = svc.GetCharacteristicsAsync().get();
        if (cr.Status() != GattCommunicationStatus::Success) continue;
        for (auto ch : cr.Characteristics()) {
            if (ch.Uuid() == guid(GAMECUBE_ENABLE_UUID)) gcEnable = ch;
            if (ch.Uuid() == guid(INPUT_REPORT_UUID))  cj.inputChar  = ch;
            if (ch.Uuid() == guid(WRITE_COMMAND_UUID)) cj.writeChar  = ch;
            if (ch.Uuid() == guid(CMD_RESPONSE_UUID_BASIC)) cj.cmdRespBasicChar = ch;
            if (ch.Uuid() == guid(CMD_RESPONSE_UUID_L))   { if (side == JoyConSide::Left)  cj.cmdRespExtChar = ch; }
            if (ch.Uuid() == guid(CMD_RESPONSE_UUID_R))   { if (side == JoyConSide::Right) cj.cmdRespExtChar = ch; }
            if (ch.Uuid() == guid(CMD_RESPONSE_UUID_PRO)) cj.cmdRespExtChar = ch;
            if (ch.Uuid() == guid(CMD_RESPONSE_UUID_GC))  cj.cmdRespExtChar = ch; 
            if (ch.Uuid() == guid(RUMBLE_CHAR_UUID_L))   { if (side == JoyConSide::Left)  cj.rumbleChar = ch; }
            if (ch.Uuid() == guid(RUMBLE_CHAR_UUID_R))   { if (side == JoyConSide::Right) cj.rumbleChar = ch; }
            if (ch.Uuid() == guid(RUMBLE_CHAR_UUID_PRO)) cj.rumbleChar = ch;
            if (ch.Uuid() == guid(RUMBLE_CHAR_UUID_GC))  cj.rumbleChar = ch;
            if (ch.Uuid() == guid(VIBRATION_CHAR_UUID_L)) {
                cj.vibrationCharLeft = ch;
                if (side == JoyConSide::Left) cj.vibrationChar = ch;
            }
            if (ch.Uuid() == guid(VIBRATION_CHAR_UUID_R)) {
                cj.vibrationCharRight = ch;
                if (side == JoyConSide::Right) cj.vibrationChar = ch;
            }
            if (ch.Uuid() == guid(VIBRATION_CHAR_UUID_PRO)) {
                cj.vibrationChar = ch;
            }
            if (ch.Uuid() == guid(VIBRATION_CHAR_UUID_GC)) {
                cj.vibrationChar = ch;
            }
        }
    }
    if (!cj.inputChar || !cj.writeChar) {
        statusCb("Required GATT characteristics not found. Re-pair/forget the device.");
        return cj;
    }

    if (expectedProductId == GAMECUBE_CONTROLLER_PID && gcEnable) {
        DataWriter writer;
        writer.WriteUInt16(1);
        auto status = gcEnable.WriteValueAsync(writer.DetachBuffer(), GattWriteOption::WriteWithResponse).get();
        if (status != GattCommunicationStatus::Success) {
            statusCb("Could not enable the GameCube controller service. Check Windows Bluetooth pairing.");
            return cj;
        }
        std::this_thread::sleep_for(std::chrono::milliseconds(200));
    }

    AttachCommandResponseLogger(cj.cmdRespBasicChar, "basic 0x001A");
    AttachCommandResponseLogger(cj.cmdRespExtChar, "extended 0x001E");
    try {
        cj.device.RequestPreferredConnectionParameters(BluetoothLEPreferredConnectionParameters::ThroughputOptimized());
    } catch(...) {}
    outSuccess = true;
    statusCb("Connected!");
    return cj;
}

struct InputSubscription {
    GattCharacteristic characteristic;
    winrt::event_token token;
    struct State {
        std::mutex mutex;
        bool active = true;
    };
    std::shared_ptr<State> state;
};
static std::vector<InputSubscription> g_inputSubscriptions;

void SubscribeInput(const GattCharacteristic& characteristic, InputHandler handler) {
    auto state = std::make_shared<InputSubscription::State>();
    auto token = characteristic.ValueChanged([state, handler = std::move(handler)](
        const GattCharacteristic& sender, const GattValueChangedEventArgs& args) {
        std::lock_guard lock(state->mutex);
        if (!state->active || IsControllerShutdownRequested()) return;
        try {
            handler(sender, args);
        } catch (const hresult_error& e) {
            AppLog("[ERROR] BLE input: " + to_string(e.message()));
        }
    });
    g_inputSubscriptions.push_back({characteristic, token, state});
    auto status = characteristic.WriteClientCharacteristicConfigurationDescriptorAsync(
        GattClientCharacteristicConfigurationDescriptorValue::Notify).get();
    if (status != GattCommunicationStatus::Success)
        throw std::runtime_error("Could not enable BLE input notifications");
}

void ReserveInputSubscriptions(size_t count) {
    g_inputSubscriptions.reserve(count);
}

void UnsubscribeInputs() {
    for (const auto& input : g_inputSubscriptions) {
        {
            std::lock_guard lock(input.state->mutex);
            input.state->active = false;
        }
        try { input.characteristic.ValueChanged(input.token); }
        catch (const hresult_error&) {}
    }
    g_inputSubscriptions.clear();
}
