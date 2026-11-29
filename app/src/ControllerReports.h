#pragma once

#ifdef _WIN32
#include <Windows.h>
#include <ViGEm/Client.h>
#else
#include <cstdint>
#include <cstring>

using BYTE = std::uint8_t;
using UCHAR = std::uint8_t;
using USHORT = std::uint16_t;
using SHORT = std::int16_t;

#define VOID void
#define FORCEINLINE inline
#define _In_
#define _Out_
#define RtlZeroMemory(data, length) std::memset(data, 0, length)
#include <ViGEm/Common.h>
#undef RtlZeroMemory
#undef _Out_
#undef _In_
#undef FORCEINLINE
#undef VOID
#endif
