/*
 * Compiles only when visualblood.h agrees with the header that the Blood compiler generates.
 * C23 accepts a repeated declaration, or a repeated structure, only when both are the same.
 */
#define vb_cabi_ResultHeader vb_result
#define vb_cabi_RunLimits vb_limits
#define vb_cabi_SourceModule vb_module_source
#define vb_cabi_TextArg vb_text
#define vb_cabi_SessionTag vb_session
#include "visualblood_generated.h"
#include "visualblood.h"

static_assert(sizeof(size_t) == sizeof(uint64_t), "the ABI passes lengths as 64-bit integers");
