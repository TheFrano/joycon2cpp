#include "virtual_controller.h"

#include "controller_session.h"

#include <algorithm>
#include <stdexcept>

static PVIGEM_CLIENT g_vigem = nullptr;

bool InitViGEm() {
    if (g_vigem) return true;
    g_vigem = vigem_alloc();
    if (!g_vigem) return false;
    if (VIGEM_SUCCESS(vigem_connect(g_vigem))) return true;
    vigem_free(g_vigem);
    g_vigem = nullptr;
    return false;
}

VirtualController AddVirtualController(VIGEM_TARGET_TYPE type) {
    auto target = type == Xbox360Wired ? vigem_target_x360_alloc() : vigem_target_ds4_alloc();
    if (!target) throw std::runtime_error("Could not allocate a virtual controller");
    if (!VIGEM_SUCCESS(vigem_target_add(g_vigem, target))) {
        vigem_target_free(target);
        throw std::runtime_error("Could not add a virtual controller through ViGEmBus");
    }
    return {target, type};
}

void SubmitInput(const VirtualController& controller, const DS4_REPORT_EX& report,
                        bool homePressed) {
    if (IsControllerShutdownRequested() || !g_vigem || !controller.handle) return;
    if (controller.type == Xbox360Wired)
        vigem_target_x360_update(g_vigem, controller.handle, ConvertToXbox360Report(report, homePressed));
    else
        vigem_target_ds4_update_ex(g_vigem, controller.handle, report);
}

std::optional<float> ReadRumble(const VirtualController& controller) {
    if (controller.type == Xbox360Wired) {
        XUSB_OUTPUT_DATA out{};
        if (VIGEM_SUCCESS(vigem_target_x360_get_output(g_vigem, controller.handle, &out)))
            return std::max(out.LargeMotor, out.SmallMotor) / 255.0f;
    } else {
        DS4_OUTPUT_DATA out{};
        if (VIGEM_SUCCESS(vigem_target_ds4_get_output(g_vigem, controller.handle, &out)))
            return std::max(out.LargeMotor, out.SmallMotor) / 255.0f;
    }
    return std::nullopt;
}

void RemoveVirtualController(const VirtualController& controller) {
    if (!controller.handle) return;
    vigem_target_remove(g_vigem, controller.handle);
    vigem_target_free(controller.handle);
}

void ShutdownViGEm() {
    if (!g_vigem) return;
    vigem_disconnect(g_vigem);
    vigem_free(g_vigem);
    g_vigem = nullptr;
}
