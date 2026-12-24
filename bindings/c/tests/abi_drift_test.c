/*
 * Compiles only when visualblood.h agrees with the header that the Blood compiler generates.
 * C23 accepts a repeated declaration, or a repeated structure, only when both are the same.
 */
#define vb_cabi_ResultHeader vb_result
#define vb_cabi_RunLimits vb_limits
#include "visualblood_generated.h"
#include "visualblood.h"

static_assert(sizeof(size_t) == sizeof(uint64_t), "the ABI passes lengths as 64-bit integers");
