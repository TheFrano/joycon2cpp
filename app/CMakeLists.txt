cmake_minimum_required(VERSION 3.20)
project(joycon2cpp LANGUAGES CXX)
set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
if(MSVC)
  set(CMAKE_MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>")
endif()

# ImGui sources
set(IMGUI_DIR ${CMAKE_SOURCE_DIR}/imgui)
set(IMGUI_SOURCES
  ${IMGUI_DIR}/imgui.cpp
  ${IMGUI_DIR}/imgui_draw.cpp
  ${IMGUI_DIR}/imgui_tables.cpp
  ${IMGUI_DIR}/imgui_widgets.cpp
  ${IMGUI_DIR}/backends/imgui_impl_win32.cpp
  ${IMGUI_DIR}/backends/imgui_impl_dx11.cpp
)

include_directories(
  src
  ${CMAKE_SOURCE_DIR}/include
  ${IMGUI_DIR}
  ${IMGUI_DIR}/backends
)

set(JOYCON2CPP_SOURCES
  src/main.cpp
  src/ui.cpp
  src/controller_session.cpp
  src/bluetooth.cpp
  src/virtual_controller.cpp
  src/settings.cpp
  src/calibration.cpp
  src/app_log.cpp
  src/JoyConDecoder.cpp
  src/DsuServer.cpp
  ${IMGUI_SOURCES}
)

add_executable(joycon2cpp WIN32 ${JOYCON2CPP_SOURCES})
target_compile_definitions(joycon2cpp PRIVATE NOMINMAX)


add_executable(dsu_pointer_tester WIN32
  src/dsu_pointer_tester.cpp
)

target_link_directories(joycon2cpp PRIVATE ${CMAKE_SOURCE_DIR}/lib)
target_link_libraries(joycon2cpp
    PRIVATE
        setupapi
        hid
        ViGEmClient
        windowsapp
        ws2_32
        d3d11
        dxgi
        d3dcompiler
)
target_link_libraries(dsu_pointer_tester
    PRIVATE
        ws2_32
        user32
        gdi32
)
if(MSVC)
  target_compile_options(joycon2cpp PRIVATE /W3 /permissive-)
  target_compile_options(dsu_pointer_tester PRIVATE /W3 /permissive-)
else()
  target_compile_options(joycon2cpp PRIVATE -Wall -Wextra -pedantic)
  target_compile_options(dsu_pointer_tester PRIVATE -Wall -Wextra -pedantic)
endif()
