#include "controller_session.h"

#include "DsuServer.h"
#include "app_log.h"
#include "bluetooth.h"
#include "calibration.h"
#include "virtual_controller.h"

#include <winrt/Windows.Storage.Streams.h>

#include <algorithm>
#include <chrono>
#include <condition_variable>
#include <fstream>
#include <iomanip>
#include <memory>
#include <stdexcept>
#include <thread>

using namespace winrt;
using namespace Windows::Devices::Bluetooth::GenericAttributeProfile;
using namespace Windows::Storage::Streams;

using SteadyClock = std::chrono::steady_clock;
using TimePoint   = SteadyClock::time_point;

struct LatencyTracker {
    TimePoint lastBleTime{};
    TimePoint lastEmitTime{};
    uint64_t  eventIndex = 0;
};

struct TimedInputBuffer {
    std::vector<uint8_t> buffer;
    TimePoint  receivedAt{};
    double     bleDeltaMs = -1.0;
    uint64_t   sequence   = 0;
};

struct DualJoyConSharedState {
    std::mutex              mutex;
    std::condition_variable cv;
    TimedInputBuffer        left, right;
    TimePoint               lastLeftBleTime{}, lastRightBleTime{}, lastEmitTime{};
    uint64_t                sequence = 0, eventIndex = 0;
};

struct SingleJoyConPlayer {
    ConnectedJoyCon joycon;
    VirtualController virtualController;
    JoyConSide      side;
    JoyConOrientation orientation;
    bool            mouseEnabled   = true;
    DpadMode        dpadMode       = DpadMode::On;
    RemapSideways   remapSideways  = RemapSideways::No;
    int             mouseMode      = 0;
    bool            wasChatPressed = false;
    int16_t         lastOpticalX   = 0, lastOpticalY = 0;
    bool            firstOpticalRead = true;
    float           scrollAccumulator = 0.f;
    bool            mb4Pressed = false, mb5Pressed = false;
    bool            leftBtnPressed = false, rightBtnPressed = false, middleBtnPressed = false;
    LatencyTracker  latency;
};

struct DualJoyConPlayer {
    ConnectedJoyCon leftJoyCon, rightJoyCon;
    GyroSource      gyroSource;
    GyroMode        gyroMode;
    DpadMode        leftDpadMode = DpadMode::On;
    uint8_t         dsuSlot = 0;
    VirtualController virtualController;
    std::atomic<bool> running{false};
    std::thread     updateThread;
    std::shared_ptr<DualJoyConSharedState> sharedState;
};

struct ProControllerPlayer {
    ConnectedJoyCon controller;
    VirtualController virtualController;
    LatencyTracker  latency;
};

enum class RumbleMode { JoyCon, Pro, GC };

struct SingleRumbleCtx {
    GattCharacteristic  vibrationChar;
    VirtualController   target;
    GattCharacteristic  secondaryVibrationChar = nullptr;
    RumbleMode          mode      = RumbleMode::JoyCon;
    std::atomic<bool>   running{true};
    std::thread         thread;
};
struct DualRumbleCtx {
    GattCharacteristic  leftVibration;
    GattCharacteristic  rightVibration;
    VirtualController   target;
    std::atomic<bool>   running{true};
    std::thread         thread;
};

static DsuServer              g_dsuServer;
static std::vector<std::unique_ptr<SingleJoyConPlayer>> g_singlePlayers;
static std::vector<std::unique_ptr<DualJoyConPlayer>> g_dualPlayers;
static std::vector<ProControllerPlayer>             g_proPlayers;

static std::vector<SingleRumbleCtx*> g_singleRumbleCtxs;
static std::vector<DualRumbleCtx*>   g_dualRumbleCtxs;
static std::vector<SingleRumbleCtx*> g_proRumbleCtxs;

static std::vector<ConnectionTask>  g_connectionTasks;
static std::mutex                   g_connectionMutex;
static std::thread                  g_connectionWorker;
static bool                         g_connectionDone      = false;
static std::string                  g_connectionError;

static bool g_screenshotButtonPressed = false;
static bool g_cButtonPressed          = false;
static bool g_comboPressed            = false;
static std::atomic<bool> g_openLayoutManager{false};
static std::atomic<bool> g_shuttingDown{false};

class LatencyCsvLogger {
public:
    bool Start(const std::string& path) {
        std::lock_guard<std::mutex> lk(m_mutex);
        m_file.open(path, std::ios::out | std::ios::trunc);
        if (!m_file.is_open()) return false;
        m_file << "mode,controller_type,event_index,ble_delta_ms,buffer_age_left_ms,buffer_age_right_ms,decode_to_vigem_us,total_pipeline_us\n";
        m_enabled = true;
        return true;
    }
    void Stop() {
        std::lock_guard lock(m_mutex);
        m_enabled = false;
        if (m_file.is_open()) m_file.close();
        m_file.clear();
    }
    bool Enabled() const { return m_enabled.load(std::memory_order_acquire); }
    void Record(UpdatePolicy pol, const char* ct, uint64_t idx,
                double bleDelta, double ageL, double ageR, double decUs, double totUs) {
        if (!Enabled()) return;
        std::lock_guard<std::mutex> lk(m_mutex);
        if (!m_file.is_open()) return;
        m_file << PolicyName(pol) << ',' << ct << ',' << idx << ','
               << std::fixed << std::setprecision(3)
               << bleDelta << ',' << ageL << ',' << ageR << ','
               << std::setprecision(1) << decUs << ',' << totUs << '\n';
    }
    static const char* PolicyName(UpdatePolicy p) {
        switch(p) {
            case UpdatePolicy::LowLatency:    return "LowLatency";
            case UpdatePolicy::Balanced120Hz: return "Balanced120Hz";
            case UpdatePolicy::Legacy60Hz:    return "Legacy60Hz";
            default: return "Unknown";
        }
    }
private:
    std::atomic<bool> m_enabled{false};
    std::mutex        m_mutex;
    std::ofstream     m_file;
};
static LatencyCsvLogger g_latencyLogger;

static double MsBetween(TimePoint a, TimePoint b) {
    if (a == TimePoint{}) return -1.0;
    return std::chrono::duration<double, std::milli>(b - a).count();
}
static double UsBetween(TimePoint a, TimePoint b) {
    return std::chrono::duration<double, std::micro>(b - a).count();
}
static std::chrono::microseconds PolicyInterval(UpdatePolicy p) {
    switch(p) {
        case UpdatePolicy::Balanced120Hz: return std::chrono::microseconds(8333);
        case UpdatePolicy::Legacy60Hz:    return std::chrono::microseconds(16667);
        default:                          return std::chrono::microseconds(0);
    }
}
static bool ShouldEmit(UpdatePolicy p, TimePoint& last, TimePoint now) {
    auto iv = PolicyInterval(p);
    if (iv.count() == 0 || last == TimePoint{} || now - last >= iv) { last = now; return true; }
    return false;
}
static const char* CtrlTypeName(int t) {
    switch(t) {
        case 1: return "SingleJoyCon";
        case 2: return "DualJoyCon";
        case 3: return "ProController";
        case 4: return "NSOGCController";
        default: return "Unknown";
    }
}

static void StartSingleRumbleThread(SingleRumbleCtx* ctx) {
    ctx->thread = std::thread([ctx]() {
        init_apartment();
        uint8_t counter = 0, secondaryCounter = 0;
        bool wasRumbling = true;
        while (ctx->running.load() && !g_shuttingDown.load()) {
            if (const auto amplitude = ReadRumble(ctx->target)) {
                try {
                    const float amp = *amplitude;
                    if (amp >= 0.01f) {
                        if (ctx->mode == RumbleMode::GC) {
                            SendGCRumble(ctx->vibrationChar, amp);
                        } else if (ctx->mode == RumbleMode::Pro) {
                            SendProRumble(ctx->vibrationChar, amp, counter);
                        } else {
                            SendRumble(ctx->vibrationChar, amp, counter);
                            if (ctx->secondaryVibrationChar)
                                SendRumble(ctx->secondaryVibrationChar, amp, secondaryCounter);
                        }
                        wasRumbling = true;
                    } else {
                        if (wasRumbling) {
                            if (ctx->mode == RumbleMode::GC) {
                                SendGCRumble(ctx->vibrationChar, 0.0f);
                            } else if (ctx->mode == RumbleMode::Pro) {
                                SendProRumble(ctx->vibrationChar, 0.0f, counter);
                            } else {
                                SendRumble(ctx->vibrationChar, 0.0f, counter);
                                if (ctx->secondaryVibrationChar)
                                    SendRumble(ctx->secondaryVibrationChar, 0.0f, secondaryCounter);
                            }
                        }
                        wasRumbling = false;
                    }
                } catch (const hresult_error&) {
                    // The controller may disconnect while a rumble write is queued.
                    break;
                }
            }
            std::this_thread::sleep_for(std::chrono::milliseconds(4));
        }
        uninit_apartment();
    });
}

static void StartDualRumbleThread(DualRumbleCtx* ctx) {
    ctx->thread = std::thread([ctx]() {
        init_apartment();
        uint8_t counter = 0, secondaryCounter = 0;
        bool wasRumbling = true;
        while (ctx->running.load() && !g_shuttingDown.load()) {
            if (const auto amplitude = ReadRumble(ctx->target)) {
                try {
                    const float amp = *amplitude;
                    if (amp >= 0.01f) {
                        SendRumble(ctx->leftVibration, amp, counter);
                        SendRumble(ctx->rightVibration, amp, secondaryCounter);
                        wasRumbling = true;
                    } else {
                        if (wasRumbling) {
                            SendRumble(ctx->leftVibration, 0.0f, counter);
                            SendRumble(ctx->rightVibration, 0.0f, secondaryCounter);
                        }
                        wasRumbling = false;
                    }
                } catch (const hresult_error&) {
                    // The controller may disconnect while a rumble write is queued.
                    break;
                }
            }
            std::this_thread::sleep_for(std::chrono::milliseconds(4));
        }
        uninit_apartment();
    });
}

static void StopControllers() {
    UnsubscribeInputs();

    auto stopRumble = [](auto& contexts) {
        for (auto* ctx : contexts) ctx->running = false;
        for (auto* ctx : contexts) {
            if (ctx->thread.joinable()) ctx->thread.join();
            delete ctx;
        }
        contexts.clear();
    };
    stopRumble(g_singleRumbleCtxs);
    stopRumble(g_dualRumbleCtxs);
    stopRumble(g_proRumbleCtxs);

    for (const auto& player : g_dualPlayers) {
        player->running = false;
        if (player->sharedState) player->sharedState->cv.notify_all();
        if (player->updateThread.joinable()) player->updateThread.join();
    }

    for (const auto& player : g_singlePlayers) RemoveVirtualController(player->virtualController);
    for (const auto& player : g_dualPlayers) RemoveVirtualController(player->virtualController);
    for (const auto& player : g_proPlayers) RemoveVirtualController(player.virtualController);
    g_singlePlayers.clear();
    g_dualPlayers.clear();
    g_proPlayers.clear();

    g_latencyLogger.Stop();
    for (uint8_t slot = 0; slot < 4; ++slot) g_dsuServer.SetControllerConnected(slot, false);
    g_dsuServer.Stop();
}

static void ApplyBtnMapping(DS4_REPORT_EX& r, ButtonMapping m) {
    switch(m) {
        case ButtonMapping::L3:       r.Report.wButtons |= DS4_BUTTON_THUMB_LEFT;    break;
        case ButtonMapping::R3:       r.Report.wButtons |= DS4_BUTTON_THUMB_RIGHT;   break;
        case ButtonMapping::L1:       r.Report.wButtons |= DS4_BUTTON_SHOULDER_LEFT; break;
        case ButtonMapping::R1:       r.Report.wButtons |= DS4_BUTTON_SHOULDER_RIGHT;break;
        case ButtonMapping::L2:       r.Report.bTriggerL = 255;                      break;
        case ButtonMapping::R2:       r.Report.bTriggerR = 255;                      break;
        case ButtonMapping::CROSS:    r.Report.wButtons |= DS4_BUTTON_CROSS;         break;
        case ButtonMapping::CIRCLE:   r.Report.wButtons |= DS4_BUTTON_CIRCLE;        break;
        case ButtonMapping::SQUARE:   r.Report.wButtons |= DS4_BUTTON_SQUARE;        break;
        case ButtonMapping::TRIANGLE: r.Report.wButtons |= DS4_BUTTON_TRIANGLE;      break;
        case ButtonMapping::SHARE:    r.Report.wButtons |= DS4_BUTTON_SHARE;         break;
        case ButtonMapping::OPTIONS:  r.Report.wButtons |= DS4_BUTTON_OPTIONS;       break;
        case ButtonMapping::DPAD_UP:    DS4_SET_DPAD(reinterpret_cast<PDS4_REPORT>(&r.Report), DS4_BUTTON_DPAD_NORTH); break;
        case ButtonMapping::DPAD_DOWN:  DS4_SET_DPAD(reinterpret_cast<PDS4_REPORT>(&r.Report), DS4_BUTTON_DPAD_SOUTH); break;
        case ButtonMapping::DPAD_LEFT:  DS4_SET_DPAD(reinterpret_cast<PDS4_REPORT>(&r.Report), DS4_BUTTON_DPAD_WEST);  break;
        case ButtonMapping::DPAD_RIGHT: DS4_SET_DPAD(reinterpret_cast<PDS4_REPORT>(&r.Report), DS4_BUTTON_DPAD_EAST);  break;
        default: break;
    }
}
static void ApplyGLGR(DS4_REPORT_EX& r, const std::vector<uint8_t>& buf) {
    if (buf.size() < 9 || g_proConfig.layouts.empty()) return;
    int li = g_proConfig.activeLayoutIndex;
    if (li < 0 || li >= (int)g_proConfig.layouts.size()) li = 0;
    auto& lay = g_proConfig.layouts[li];
    uint64_t st = 0;
    for (int i = 3; i <= 8; ++i) st = (st << 8) | buf[i];
    if (st & 0x000000000200ULL) ApplyBtnMapping(r, lay.glMapping);
    if (st & 0x000000000100ULL) ApplyBtnMapping(r, lay.grMapping);
}
static void HandleSpecialProButtons(const std::vector<uint8_t>& buf) {
    if (buf.size() < 9) return;
    uint64_t st = 0;
    for (int i = 3; i <= 8; ++i) st = (st << 8) | buf[i];
    constexpr uint64_t SCREENSHOT = 0x000020000000;
    constexpr uint64_t CBTN       = 0x000040000000;
    constexpr uint64_t GL         = 0x000000000200;
    constexpr uint64_t GR         = 0x000000000100;
    constexpr uint64_t ZL         = 0x000000800000;
    constexpr uint64_t ZR         = 0x008000000000;

    bool combo = (st & ZL) && (st & ZR) && (st & GL) && (st & GR);
    if (combo && !g_comboPressed) { g_openLayoutManager.store(true); g_comboPressed = true; }
    else if (!combo) g_comboPressed = false;

    bool screenshot = (st & SCREENSHOT) != 0;
    if (screenshot && !g_screenshotButtonPressed) { INPUT ip{}; ip.type=INPUT_KEYBOARD; ip.ki.wVk=VK_F12; SendInput(1,&ip,sizeof(ip)); g_screenshotButtonPressed=true; }
    else if (!screenshot && g_screenshotButtonPressed) { INPUT ip{}; ip.type=INPUT_KEYBOARD; ip.ki.wVk=VK_F12; ip.ki.dwFlags=KEYEVENTF_KEYUP; SendInput(1,&ip,sizeof(ip)); g_screenshotButtonPressed=false; }

    bool cBtn = (st & CBTN) != 0;
    if (cBtn && !g_cButtonPressed) {
        if (!g_proConfig.layouts.empty()) {
            g_proConfig.activeLayoutIndex = (g_proConfig.activeLayoutIndex + 1) % (int)g_proConfig.layouts.size();
            SaveProConfig();
            AppLog(std::string("Layout -> ") + g_proConfig.layouts[g_proConfig.activeLayoutIndex].name);
        }
        g_cButtonPressed = true;
    } else if (!cBtn) g_cButtonPressed = false;
}

static void AttachSingleJoyConHandler(SingleJoyConPlayer& player, GyroMode gyroMode, uint8_t dsuSlot) {
    SubscribeInput(player.joycon.inputChar,
        [&player, gyroMode, dsuSlot]
        (GattCharacteristic const&, GattValueChangedEventArgs const& args)
    {
        if (g_shuttingDown.load()) return;
        const auto now = SteadyClock::now();
        auto rdr = DataReader::FromBuffer(args.CharacteristicValue());
        std::vector<uint8_t> buf(rdr.UnconsumedBufferLength());
        rdr.ReadBytes(buf);
        if (buf.size() < 0x3C) return;

        FeedCalibBuffer(buf, player.side == JoyConSide::Left);

        const double bleDelta = MsBetween(player.latency.lastBleTime, now);
        player.latency.lastBleTime = now;

        if (player.side == JoyConSide::Right && player.mouseEnabled) {
            uint32_t btnState = ExtractButtonState(buf);
            bool chatPressed = (btnState & 0x000040) != 0;
            if (chatPressed && !player.wasChatPressed) {
                player.mouseMode = (player.mouseMode + 1) % 4;
                const char* names[] = {"OFF","FAST","NORMAL","SLOW"};
                uint8_t leds[] = {0x01, 0x02, 0x04, 0x08};
                AppLog(std::string("Mouse mode: ") + names[player.mouseMode]);
                SetPlayerLEDs(player.joycon.writeChar, leds[player.mouseMode]);
                EmitSound(player.joycon.writeChar);
            }
            player.wasChatPressed = chatPressed;

            if (player.mouseMode > 0) {
                auto [rx, ry] = GetRawOpticalMouse(buf);
                if (player.firstOpticalRead) { player.lastOpticalX=rx; player.lastOpticalY=ry; player.firstOpticalRead=false; }
                else {
                    int16_t dx=rx-player.lastOpticalX, dy=ry-player.lastOpticalY;
                    player.lastOpticalX=rx; player.lastOpticalY=ry;
                    if (dx||dy) {
                        float s = player.mouseMode==1?1.f:player.mouseMode==2?0.6f:0.3f;
                        INPUT ip{}; ip.type=INPUT_MOUSE; ip.mi.dx=(int)(dx*s); ip.mi.dy=(int)(dy*s); ip.mi.dwFlags=MOUSEEVENTF_MOVE;
                        SendInput(1,&ip,sizeof(ip));
                    }
                }
                bool R=(btnState&0x004000)!=0, ZR=(btnState&0x008000)!=0, ST=(btnState&0x000004)!=0;
                auto mkMouse=[](DWORD f){INPUT ip{}; ip.type=INPUT_MOUSE; ip.mi.dwFlags=f; SendInput(1,&ip,sizeof(ip));};
                if (R&&!player.leftBtnPressed)   mkMouse(MOUSEEVENTF_LEFTDOWN);
                if (!R&&player.leftBtnPressed)   mkMouse(MOUSEEVENTF_LEFTUP);
                player.leftBtnPressed=R;
                if (ZR&&!player.rightBtnPressed) mkMouse(MOUSEEVENTF_RIGHTDOWN);
                if (!ZR&&player.rightBtnPressed) mkMouse(MOUSEEVENTF_RIGHTUP);
                player.rightBtnPressed=ZR;
                if (ST&&!player.middleBtnPressed) mkMouse(MOUSEEVENTF_MIDDLEDOWN);
                if (!ST&&player.middleBtnPressed) mkMouse(MOUSEEVENTF_MIDDLEUP);
                player.middleBtnPressed=ST;

                auto sd = DecodeJoystick(buf, player.side, player.orientation);
                const int SZ=4000, BT=28000;
                if (abs(sd.y)>SZ) {
                    float inten=(abs(sd.y)-SZ)/(32767.f-SZ);
                    float spd=inten*40.f;
                    player.scrollAccumulator += sd.y>0 ? -spd : spd;
                    if (abs(player.scrollAccumulator)>=120.f) {
                        int clicks=(int)(player.scrollAccumulator/120.f);
                        player.scrollAccumulator-=clicks*120.f;
                        INPUT ip{}; ip.type=INPUT_MOUSE; ip.mi.mouseData=clicks*120; ip.mi.dwFlags=MOUSEEVENTF_WHEEL;
                        SendInput(1,&ip,sizeof(ip));
                    }
                } else player.scrollAccumulator=0.f;
                auto mkX=[](DWORD xb, DWORD f){INPUT ip{}; ip.type=INPUT_MOUSE; ip.mi.mouseData=xb; ip.mi.dwFlags=f; SendInput(1,&ip,sizeof(ip));};
                if (sd.x<-BT&&!player.mb4Pressed) { mkX(XBUTTON1,MOUSEEVENTF_XDOWN); mkX(XBUTTON1,MOUSEEVENTF_XUP); player.mb4Pressed=true; }
                else if (sd.x>=-BT) player.mb4Pressed=false;
                if (sd.x>BT&&!player.mb5Pressed) { mkX(XBUTTON2,MOUSEEVENTF_XDOWN); mkX(XBUTTON2,MOUSEEVENTF_XUP); player.mb5Pressed=true; }
                else if (sd.x<=BT) player.mb5Pressed=false;
                buf[4]&=~0x40; buf[4]&=~0x80; buf[5]&=~0x04;
                if (buf.size()>=16){buf[13]=0x00;buf[14]=0x08;buf[15]=0x80;}
            } else player.firstOpticalRead=true;
        }

        if (!ShouldEmit(g_opts.updatePolicy, player.latency.lastEmitTime, SteadyClock::now())) return;
        const auto ds = SteadyClock::now();
        DS4_REPORT_EX report = GenerateDS4Report(buf, player.side, player.orientation, player.dpadMode, player.remapSideways);
        if (g_opts.swapABXY) ApplySwapABXY(report);
        if (gyroMode==GyroMode::DsuUdp && g_dsuServer.IsRunning()) {
            g_dsuServer.UpdateController(dsuSlot, report); 
        }
        const bool homePressed = player.side == JoyConSide::Right && (ExtractButtonState(buf) & 0x10);
        SubmitInput(player.virtualController, report, homePressed);
        const auto vc = SteadyClock::now();
        g_latencyLogger.Record(g_opts.updatePolicy, CtrlTypeName(1), ++player.latency.eventIndex,
                               bleDelta, 0.0, -1.0, UsBetween(ds,vc), UsBetween(now,vc));
    });
}

static ConnectedJoyCon ConnectController(const std::function<void(const std::string&)>& status,
                                        bool& success, uint16_t productId,
                                        JoyConSide side = JoyConSide::Left) {
    std::vector<uint64_t> connectedAddresses;
    for (const auto& player : g_singlePlayers) connectedAddresses.push_back(player->joycon.address);
    for (const auto& player : g_dualPlayers) {
        connectedAddresses.push_back(player->leftJoyCon.address);
        connectedAddresses.push_back(player->rightJoyCon.address);
    }
    for (const auto& player : g_proPlayers) connectedAddresses.push_back(player.controller.address);
    return BleConnect(status, success, productId, connectedAddresses, side);
}

void StartControllerSession(const std::vector<PlayerConfig>& players) {
    g_connectionTasks.clear();
    for (int i = 0; i < (int)players.size(); ++i) {
        auto& pc = players[i];
        if (pc.controllerType == SingleJoyCon) {
            std::string side = (pc.joyconSide==JoyConSide::Left)?"Left":"Right";
            g_connectionTasks.push_back({"Player " + std::to_string(i+1) + " — " + side + " JoyCon"});
        } else if (pc.controllerType == DualJoyCon) {
            g_connectionTasks.push_back({"Player " + std::to_string(i+1) + " — RIGHT JoyCon"});
            g_connectionTasks.push_back({"Player " + std::to_string(i+1) + " — LEFT JoyCon"});
        } else if (pc.controllerType == ProController) {
            g_connectionTasks.push_back({"Player " + std::to_string(i+1) + " — Pro Controller"});
        } else {
            g_connectionTasks.push_back({"Player " + std::to_string(i+1) + " — NSO GC Controller"});
        }
    }
    g_connectionDone      = false;
    g_connectionError     = "";

    bool needsDsu = false;
    for (auto& pc : players) if (pc.gyroMode==GyroMode::DsuUdp) { needsDsu=true; break; }
    if (needsDsu) g_dsuServer.Start();
    if (g_opts.latencyMetrics)
        g_latencyLogger.Start(g_opts.latencyCsvPath);

    g_connectionWorker = std::thread([configs = players, outputType = g_opts.outputType,
                                      gcShoulders = g_opts.gcTriggersAsShoulders] {
        int taskIdx = 0;
        auto setStatus = [&](const std::string& status) {
            std::lock_guard lock(g_connectionMutex);
            g_connectionTasks[taskIdx].statusMsg = status;
        };
        auto markDone = [&] {
            std::lock_guard lock(g_connectionMutex);
            g_connectionTasks[taskIdx].done = true;
            ++taskIdx;
        };
        std::string error;
        try {
            init_apartment();
            struct Apartment { ~Apartment() { uninit_apartment(); } } apartment;
            try {
                ReserveInputSubscriptions(configs.size() * 2);
                g_singlePlayers.reserve(configs.size());
                g_dualPlayers.reserve(configs.size());
                g_proPlayers.reserve(configs.size());
                g_singleRumbleCtxs.reserve(configs.size());
                g_dualRumbleCtxs.reserve(configs.size());
                g_proRumbleCtxs.reserve(configs.size());
                if (!InitViGEm())
                    throw std::runtime_error("Could not connect to ViGEmBus");
                int dsuSlot = 0;
                for (int pi = 0; pi < (int)configs.size(); ++pi) {
                    auto& pc = configs[pi];

                    if (pc.controllerType == SingleJoyCon) {
                        setStatus("Scanning...");
                        bool ok = false;
                        auto cj = ConnectController(setStatus, ok, pc.joyconSide == JoyConSide::Left ? JOYCON_LEFT_PID : JOYCON_RIGHT_PID, pc.joyconSide);
                        if (!ok) throw std::runtime_error("Controller discovery failed. Check pairing and try again.");
                        if (cj.rumbleChar) { SendJoyCon2OfficialInit(cj.rumbleChar); }
                        auto sp = std::make_unique<SingleJoyConPlayer>();
                        auto t = AddVirtualController(outputType);
                        sp->joycon = cj;
                        sp->virtualController = t;
                        sp->side = pc.joyconSide;
                        sp->orientation = pc.joyconOrientation;
                        sp->mouseEnabled = pc.mouseEnabled;
                        sp->dpadMode = pc.dpadMode;
                        sp->remapSideways = pc.remapSideways;
                        g_singlePlayers.push_back(std::move(sp));
                        auto& player = *g_singlePlayers.back();
                        if (pc.gyroMode==GyroMode::DsuUdp && g_dsuServer.IsRunning()) g_dsuServer.SetControllerConnected(dsuSlot);
                        AttachSingleJoyConHandler(player, pc.gyroMode, dsuSlot);

                        auto* rctx = new SingleRumbleCtx{ cj.vibrationChar, t };
                        g_singleRumbleCtxs.push_back(rctx);
                        StartSingleRumbleThread(rctx);

                        AppLog("Player " + std::to_string(pi+1) + " Single JoyCon connected");
                        markDone();
                        ++dsuSlot;

                    } else if (pc.controllerType == DualJoyCon) {
                        setStatus("Scanning...");
                        bool okR = false;
                        auto rjc = ConnectController(setStatus, okR, JOYCON_RIGHT_PID, JoyConSide::Right);
                        if (!okR) throw std::runtime_error("Controller discovery failed. Check pairing and try again.");
                        if (rjc.rumbleChar) { SendJoyCon2OfficialInit(rjc.rumbleChar); }
                        markDone();

                        setStatus("Scanning...");
                        bool okL = false;
                        auto ljc = ConnectController(setStatus, okL, JOYCON_LEFT_PID, JoyConSide::Left);
                        if (!okL) throw std::runtime_error("Controller discovery failed. Check pairing and try again.");
                        if (ljc.rumbleChar) { SendJoyCon2OfficialInit(ljc.rumbleChar); }

                        auto dp = std::make_unique<DualJoyConPlayer>();
                        dp->leftJoyCon=ljc; dp->rightJoyCon=rjc;
                        dp->gyroSource=pc.gyroSource; dp->gyroMode=pc.gyroMode; dp->leftDpadMode=pc.dpadMode;
                        dp->dsuSlot=dsuSlot;
                        dp->sharedState=std::make_shared<DualJoyConSharedState>();
                        auto* dpptr = dp.get();
                        g_dualPlayers.push_back(std::move(dp));
                        dpptr->virtualController=AddVirtualController(outputType);
                        dpptr->running = true;
                        if (dpptr->gyroMode==GyroMode::DsuUdp&&g_dsuServer.IsRunning()) g_dsuServer.SetControllerConnected(dsuSlot);
                        auto ss=dpptr->sharedState;
                        SubscribeInput(ljc.inputChar, [ss](GattCharacteristic const&, GattValueChangedEventArgs const& a){
                            if (g_shuttingDown.load()) return;
                            auto now=SteadyClock::now(); auto rdr=DataReader::FromBuffer(a.CharacteristicValue());
                            std::vector<uint8_t> buf(rdr.UnconsumedBufferLength()); rdr.ReadBytes(buf);
                            if (buf.size() < 0x3c) return;
                            FeedCalibBuffer(buf, true);
                            std::lock_guard<std::mutex> lk(ss->mutex);
                            ss->left.bleDeltaMs=MsBetween(ss->lastLeftBleTime,now); ss->lastLeftBleTime=now;
                            ss->left.buffer=std::move(buf); ss->left.receivedAt=now; ss->left.sequence=++ss->sequence;
                            ss->cv.notify_one();
                        });
                        SubscribeInput(rjc.inputChar, [ss](GattCharacteristic const&, GattValueChangedEventArgs const& a){
                            if (g_shuttingDown.load()) return;
                            auto now=SteadyClock::now(); auto rdr=DataReader::FromBuffer(a.CharacteristicValue());
                            std::vector<uint8_t> buf(rdr.UnconsumedBufferLength()); rdr.ReadBytes(buf);
                            if (buf.size() < 0x3c) return;
                            FeedCalibBuffer(buf, false);
                            std::lock_guard<std::mutex> lk(ss->mutex);
                            ss->right.bleDeltaMs=MsBetween(ss->lastRightBleTime,now); ss->lastRightBleTime=now;
                            ss->right.buffer=std::move(buf); ss->right.receivedAt=now; ss->right.sequence=++ss->sequence;
                            ss->cv.notify_one();
                        });
                        dpptr->updateThread=std::thread([dpptr,ss](){
                            uint64_t lastSeq=0;
                            while (dpptr->running.load(std::memory_order_acquire) && !g_shuttingDown.load()) {
                                TimedInputBuffer ls,rs;
                                {
                                    std::unique_lock<std::mutex> lk(ss->mutex);
                                    ss->cv.wait_for(lk,std::chrono::milliseconds(1),[&]{ return !dpptr->running.load()||ss->sequence!=lastSeq; });
                                    if (!dpptr->running.load()) break;
                                    if (ss->left.buffer.size() < 0x3c || ss->right.buffer.size() < 0x3c ||
                                        ss->sequence == lastSeq) continue;
                                    auto now=SteadyClock::now();
                                    if (!ShouldEmit(g_opts.updatePolicy,ss->lastEmitTime,now)){lastSeq=ss->sequence;continue;}
                                    ls=ss->left; rs=ss->right; lastSeq=ss->sequence;
                                }
                                auto report=GenerateDualJoyConDS4Report(ls.buffer,rs.buffer,dpptr->gyroSource,dpptr->leftDpadMode);
                                if (g_opts.swapABXY) ApplySwapABXY(report);
                                if (dpptr->gyroMode==GyroMode::DsuUdp&&g_dsuServer.IsRunning()) {
                                    g_dsuServer.UpdateController(dpptr->dsuSlot,report);
                                }
                                if (g_shuttingDown.load()) break;
                                SubmitInput(dpptr->virtualController, report, (ExtractButtonState(rs.buffer) & 0x10) != 0);
                            }
                        });

                        auto* rctx = new DualRumbleCtx{ ljc.vibrationChar, rjc.vibrationChar, dpptr->virtualController };
                        g_dualRumbleCtxs.push_back(rctx);
                        StartDualRumbleThread(rctx);

                        AppLog("Player " + std::to_string(pi+1) + " Dual JoyCon connected");
                        markDone();
                        ++dsuSlot;

                    } else if (pc.controllerType == ProController) {
                        setStatus("Scanning...");
                        bool ok = false;
                        auto cj = ConnectController(setStatus, ok, PRO_CONTROLLER_PID, JoyConSide::Right);
                        if (!ok) throw std::runtime_error("Controller discovery failed. Check pairing and try again.");
                        if (cj.rumbleChar) { SendProCon2OfficialInit(cj.rumbleChar); }
                        g_proPlayers.push_back({cj});
                        auto tgt=AddVirtualController(outputType);
                        g_proPlayers.back().virtualController = tgt;
                        auto latPtr=std::make_shared<LatencyTracker>();
                        auto gm=pc.gyroMode; uint8_t ds=(uint8_t)dsuSlot;
                        SubscribeInput(cj.inputChar, [tgt,gm,ds,latPtr](GattCharacteristic const&, GattValueChangedEventArgs const& a) {
                            if (g_shuttingDown.load()) return;
                            auto now=SteadyClock::now(); auto rdr=DataReader::FromBuffer(a.CharacteristicValue());
                            std::vector<uint8_t> buf(rdr.UnconsumedBufferLength()); rdr.ReadBytes(buf);
                            if (buf.size() < 0x3c) return;
                            FeedCalibBuffer(buf);
                            double bd=MsBetween(latPtr->lastBleTime,now); latPtr->lastBleTime=now;
                            if (!ShouldEmit(g_opts.updatePolicy,latPtr->lastEmitTime,SteadyClock::now())) return;
                            DS4_REPORT_EX report=GenerateProControllerReport(buf);
                            {
                                std::lock_guard lock(g_proConfigMutex);
                                ApplyGLGR(report,buf);
                                HandleSpecialProButtons(buf);
                            }
                            if (g_opts.swapABXY) ApplySwapABXY(report);
                            if (gm==GyroMode::DsuUdp&&g_dsuServer.IsRunning()) {
                                g_dsuServer.UpdateController(ds,report);
                            }
                            SubmitInput(tgt, report);
                        });
                        if (pc.gyroMode==GyroMode::DsuUdp&&g_dsuServer.IsRunning()) g_dsuServer.SetControllerConnected(dsuSlot);

                        auto* rctx = new SingleRumbleCtx{ cj.rumbleChar, tgt, nullptr, RumbleMode::Pro };
                        g_proRumbleCtxs.push_back(rctx);
                        StartSingleRumbleThread(rctx);

                        // Use the original connection-chirp payload on the command characteristic.
                        SendGenericCommand(cj.writeChar, 0x0A, 0x02, {0x04, 0, 0, 0, 0, 0, 0, 0});
                        AppLog("Player " + std::to_string(pi+1) + " Pro Controller connected");
                        markDone();
                        ++dsuSlot;

                    } else {
                        setStatus("Scanning...");
                        bool ok = false;
                        auto cj = ConnectController(setStatus, ok, GAMECUBE_CONTROLLER_PID);
                        if (!ok) throw std::runtime_error("Controller discovery failed. Check pairing and try again.");
                        if (cj.rumbleChar) { SendNSOGCOfficialInit(cj.rumbleChar); }
                        g_proPlayers.push_back({cj});
                        auto tgt=AddVirtualController(outputType);
                        g_proPlayers.back().virtualController = tgt;
                        SubscribeInput(cj.inputChar, [tgt, gcShoulders](GattCharacteristic const&, GattValueChangedEventArgs const& a) {
                            if (g_shuttingDown.load()) return;
                            auto rdr=DataReader::FromBuffer(a.CharacteristicValue());
                            std::vector<uint8_t> buf(rdr.UnconsumedBufferLength()); rdr.ReadBytes(buf);
                            if (buf.size() < 0x3E) return;
                            DS4_REPORT_EX report=GenerateNSOGCReport(buf, gcShoulders);
                            if (g_opts.swapABXY) ApplySwapABXY(report);
                            SubmitInput(tgt, report);
                        });

                        auto* rctx = new SingleRumbleCtx{ cj.vibrationChar, tgt, nullptr, RumbleMode::GC };
                        g_proRumbleCtxs.push_back(rctx);
                        StartSingleRumbleThread(rctx);

                        AppLog("Player " + std::to_string(pi+1) + " NSO GC connected");
                        markDone();
                        ++dsuSlot;
                    }
                }
            } catch (...) {
                StopControllers();
                throw;
            }
        } catch (const hresult_error& e) {
            error = to_string(e.message());
        } catch (const std::exception& e) {
            error = e.what();
        }

        std::lock_guard lock(g_connectionMutex);
        if (!error.empty() && taskIdx < static_cast<int>(g_connectionTasks.size())) {
            const auto& task = g_connectionTasks[taskIdx];
            error = task.label + ": " + error + " (" + task.statusMsg + ")";
        }
        g_connectionError = std::move(error);
        g_connectionDone = true;
    });
}

ConnectionProgress GetConnectionProgress() {
    ConnectionProgress progress;
    {
        std::lock_guard lock(g_connectionMutex);
        progress = {g_connectionTasks, g_connectionError, g_connectionDone};
    }
    if (progress.done && g_connectionWorker.joinable()) g_connectionWorker.join();
    return progress;
}

ConnectedControllers GetConnectedControllers() {
    ConnectedControllers controllers;
    for (const auto& player : g_singlePlayers) {
        const char* side = player->side == JoyConSide::Left ? "Left" : "Right";
        const char* orientation = player->orientation == JoyConOrientation::Upright ? "Upright" : "Sideways";
        controllers.labels.push_back(std::string("Single JoyCon (") + side + ", " + orientation + ")");
    }
    for (size_t i = 0; i < g_dualPlayers.size(); ++i)
        controllers.labels.emplace_back("Dual JoyCon pair");
    for (size_t i = 0; i < g_proPlayers.size(); ++i)
        controllers.labels.emplace_back("Pro / NSO GC Controller");
    controllers.hasProOrGameCube = !g_proPlayers.empty();
    return controllers;
}

bool ConsumeLayoutManagerRequest() {
    return g_openLayoutManager.exchange(false);
}

bool IsControllerShutdownRequested() {
    return g_shuttingDown.load();
}

void RequestControllerShutdown() {
    g_shuttingDown.store(true);
}

void ShutdownControllerSession() {
    RequestControllerShutdown();
    if (g_connectionWorker.joinable()) g_connectionWorker.join();
    StopControllers();
    ShutdownViGEm();
}
