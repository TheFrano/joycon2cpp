#pragma once

#include "JoyConDecoder.h"

#include <winrt/Windows.Devices.Bluetooth.h>
#include <winrt/Windows.Devices.Bluetooth.GenericAttributeProfile.h>

#include <functional>

constexpr uint16_t JOYCON_LEFT_PID = 0x2067;
constexpr uint16_t JOYCON_RIGHT_PID = 0x2066;
constexpr uint16_t PRO_CONTROLLER_PID = 0x2069;
constexpr uint16_t GAMECUBE_CONTROLLER_PID = 0x2073;

struct ConnectedJoyCon {
    winrt::Windows::Devices::Bluetooth::BluetoothLEDevice      device    = nullptr;
    uint64_t               address   = 0;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     inputChar = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     writeChar = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     rumbleChar = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     vibrationChar = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     vibrationCharLeft = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     vibrationCharRight = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     cmdRespBasicChar = nullptr;
    winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic     cmdRespExtChar = nullptr;
};

using InputHandler = std::function<void(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic&, const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattValueChangedEventArgs&)>;

ConnectedJoyCon BleConnect(const std::function<void(const std::string&)>& status, bool& success,
                           uint16_t expectedProductId, const std::vector<uint64_t>& connectedAddresses,
                           JoyConSide side);
void SubscribeInput(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& characteristic, InputHandler handler);
void ReserveInputSubscriptions(size_t count);
void UnsubscribeInputs();
void SendGenericCommand(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch, uint8_t command, uint8_t subcommand,
                        const std::vector<uint8_t>& data);
void SetPlayerLEDs(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch, uint8_t pattern);
void EmitSound(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch);

void SendJoyCon2OfficialInit(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch);
void SendProCon2OfficialInit(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch);
void SendNSOGCOfficialInit(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch);
void SendRumble(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch, float amplitude, uint8_t& counter);
void SendProRumble(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch, float amplitude, uint8_t& counter);
void SendGCRumble(const winrt::Windows::Devices::Bluetooth::GenericAttributeProfile::GattCharacteristic& ch, float amplitude);
