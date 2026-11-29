#pragma once

#include "settings.h"

struct ConnectionTask {
    std::string label;
    bool done = false;
    std::string statusMsg;
};

struct ConnectionProgress {
    std::vector<ConnectionTask> tasks;
    std::string error;
    bool done;
};

struct ConnectedControllers {
    std::vector<std::string> labels;
    bool hasProOrGameCube = false;
};

void StartControllerSession(const std::vector<PlayerConfig>& players);
ConnectionProgress GetConnectionProgress();
ConnectedControllers GetConnectedControllers();
bool ConsumeLayoutManagerRequest();
bool IsControllerShutdownRequested();
void RequestControllerShutdown();
void ShutdownControllerSession();
