#include "settings.h"

#include "app_log.h"

#include <algorithm>
#include <cstring>
#include <ranges>
#include <fstream>
#include <sstream>

const std::string CONFIG_FILE = "joycon2cpp_config.json";

RuntimeOptions         g_opts;
ControllerType g_lastControllerType = SingleJoyCon;
ProControllerConfig    g_proConfig;
std::mutex             g_proConfigMutex;

const char* const BtnMapNames[17] = {
    "None","L3","R3","L1","R1","L2","R2",
    "Cross","Circle","Square","Triangle",
    "Share","Options",
    "DPad Up","DPad Down","DPad Left","DPad Right"
};
const char* BtnMapStr(ButtonMapping m) { return BtnMapNames[(int)m]; }
static ButtonMapping BtnMapFromStr(const std::string& s) {
    for (int i = 0; i < 17; i++)
        if (s == BtnMapNames[i]) return (ButtonMapping)i;
    return ButtonMapping::NONE;
}

void LoadInputSettings() {
    std::ifstream file("joycon2cpp_input_settings.txt");
    int swap = 0, controller = SingleJoyCon, gcTriggers = 0, xboxOutput = 0;
    g_opts.outputType = DualShock4Wired;
    g_opts.uiScalePercent = 0;
    if (file >> swap >> controller) {
        g_opts.swapABXY = swap == 1;
        if (controller >= SingleJoyCon && controller <= NSOGCController)
            g_lastControllerType = static_cast<ControllerType>(controller);
        if (file >> gcTriggers) g_opts.gcTriggersAsShoulders = gcTriggers == 1;
        if (file >> xboxOutput) g_opts.outputType = xboxOutput == 1 ? Xbox360Wired : DualShock4Wired;
        int scale = 0;
        if (file >> scale && std::ranges::find(UiScalePercents, scale) != std::end(UiScalePercents))
            g_opts.uiScalePercent = scale;
    }
}

void SaveInputSettings() {
    std::ofstream file("joycon2cpp_input_settings.tmp");
    file << g_opts.swapABXY.load() << ' ' << g_lastControllerType << ' '
         << g_opts.gcTriggersAsShoulders << ' ' << (g_opts.outputType == Xbox360Wired)
         << ' ' << g_opts.uiScalePercent << '\n';
    file.close();
    if (!file || !MoveFileExW(L"joycon2cpp_input_settings.tmp", L"joycon2cpp_input_settings.txt",
                             MOVEFILE_REPLACE_EXISTING))
        AppLog("[ERROR] Could not save input settings");
}

void SaveProConfig() {
    std::ofstream f(CONFIG_FILE);
    if (!f.is_open()) return;
    f << "{\n  \"activeLayoutIndex\": " << g_proConfig.activeLayoutIndex << ",\n  \"layouts\": [\n";
    for (size_t i = 0; i < g_proConfig.layouts.size(); ++i) {
        auto& l = g_proConfig.layouts[i];
        f << "    {\"name\":\"" << l.name << "\","
          << "\"glMapping\":\"" << BtnMapStr(l.glMapping) << "\","
          << "\"grMapping\":\"" << BtnMapStr(l.grMapping) << "\"}";
        if (i+1 < g_proConfig.layouts.size()) f << ",";
        f << "\n";
    }
    f << "  ]\n}\n";
}
void LoadProConfig() {
    std::ifstream f(CONFIG_FILE);
    if (!f.is_open()) {
        GLGRLayout def; def.glMapping = ButtonMapping::NONE; def.grMapping = ButtonMapping::NONE;
        g_proConfig.layouts.push_back(def);
        g_proConfig.activeLayoutIndex = 0;
        SaveProConfig();
        return;
    }
    std::string json((std::istreambuf_iterator<char>(f)), std::istreambuf_iterator<char>());
    g_proConfig.layouts.clear(); g_proConfig.activeLayoutIndex = 0;
    auto readField = [&](const std::string& key) -> std::string {
        auto p = json.find("\"" + key + "\"");
        if (p == std::string::npos) return "";
        auto c = json.find(':', p); auto e = json.find_first_of(",}\n", c);
        auto v = json.substr(c+1, e-c-1);
        v.erase(0, v.find_first_not_of(" \t\n\r\""));
        v.erase(v.find_last_not_of(" \t\n\r\"")+1);
        return v;
    };
    try { g_proConfig.activeLayoutIndex = std::stoi(readField("activeLayoutIndex")); } catch(...) {}
    size_t pos = json.find('[');
    while (pos != std::string::npos) {
        auto ob = json.find('{', pos);
        if (ob == std::string::npos) break;
        auto oe = json.find('}', ob);
        if (oe == std::string::npos) break;
        auto obj = json.substr(ob, oe-ob+1);
        GLGRLayout lay;
        auto getStr = [&](const std::string& key) -> std::string {
            auto kp = obj.find("\""+key+"\"");
            if (kp == std::string::npos) return "";
            auto q1 = obj.find('"', kp+key.size()+2);
            auto q2 = obj.find('"', q1+1);
            return obj.substr(q1+1, q2-q1-1);
        };
        auto nm = getStr("name");
        if (!nm.empty()) strncpy_s(lay.name, nm.c_str(), 63);
        lay.glMapping = BtnMapFromStr(getStr("glMapping"));
        lay.grMapping = BtnMapFromStr(getStr("grMapping"));
        g_proConfig.layouts.push_back(lay);
        pos = oe+1;
    }
    if (g_proConfig.layouts.empty()) {
        GLGRLayout def; g_proConfig.layouts.push_back(def); g_proConfig.activeLayoutIndex = 0;
    }
    if (g_proConfig.activeLayoutIndex < 0 || g_proConfig.activeLayoutIndex >= (int)g_proConfig.layouts.size())
        g_proConfig.activeLayoutIndex = 0;
}

static const char* GYRO_MAP_FILE = "gyro_axis_map.txt";

void LoadGyroAxisMap() {
    std::ifstream f(GYRO_MAP_FILE);
    uint32_t v = 0;
    if (f && (f >> v)) SetMotionAxisMap(UnpackMotionAxisMap(v));
}

void SaveGyroAxisMap() {
    std::ofstream f(GYRO_MAP_FILE, std::ios::trunc);
    if (f) f << PackMotionAxisMap(GetMotionAxisMap());
}
