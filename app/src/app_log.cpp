#include "app_log.h"

#include <mutex>
#include <vector>

static std::mutex         g_logMutex;
static std::vector<std::string> g_logLines;
void AppLog(const std::string& s) {
    std::lock_guard<std::mutex> lk(g_logMutex);
    g_logLines.push_back(s);
    if (g_logLines.size() > 200) g_logLines.erase(g_logLines.begin());
}

std::string GetAppLogText() {
    std::lock_guard lock(g_logMutex);
    std::string text;
    for (const auto& line : g_logLines) {
        text += line;
        text += "\r\n";
    }
    return text;
}
