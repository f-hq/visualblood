/*
 * Visual Blood C interface, ABI version 1.
 *
 * Checks and runs VBA source, and lists the VBA modules of an Office file. The library does no
 * file, network or console access. It returns everything that a program prints.
 *
 * Calling convention
 *   Every function uses the platform C calling convention. The interface needs a 64-bit target.
 *   No function unwinds, calls back or exits the process. Call vb_abi_version() once and compare
 *   it with VB_ABI_VERSION before you use anything else.
 *
 * Ownership
 *   Inputs belong to the caller. The library reads them during the call and keeps no pointer to
 *   them. Do not change an input buffer from another thread during the call.
 *   Each vb_check_utf8, vb_run_utf8 and vb_inspect_office_bytes call returns one new result that
 *   the caller owns. Release it with vb_result_free. The pointers that the vb_result_* functions
 *   return stay valid until that release. Never pass them to free().
 *
 * Text
 *   All text is UTF-8 with an explicit length. It has no terminating NUL and may contain NUL.
 *
 * Threads
 *   Calls are independent and may run at the same time. A result never changes, so many threads
 *   may read it, and any one thread may release it after they finish. A run occupies its thread
 *   until it ends or reaches a limit; there is no way to cancel it. Allow at least 1 MiB of
 *   stack. Do not unload the shared library while a thread that called it is alive.
 */
#ifndef VISUALBLOOD_H
#define VISUALBLOOD_H

#include <stddef.h>
#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

/* Changes when a function, a structure or the meaning of a status changes incompatibly. */
#define VB_ABI_VERSION 1u

/* Status of a result. The `vb` program uses the same numbers as exit codes. */
#define VB_STATUS_OK 0u          /* Success. */
#define VB_STATUS_INVALID 3u     /* Bad argument, invalid UTF-8, invalid VBA or a damaged file. */
#define VB_STATUS_VBA_ERROR 4u   /* The program stopped on a VBA runtime error. */
#define VB_STATUS_LIMIT 5u       /* An input, instruction, memory, call or output limit was hit. */
#define VB_STATUS_UNSUPPORTED 6u /* Valid input that this version does not support. */
#define VB_STATUS_INTERNAL 70u   /* A defect in Visual Blood, or out of memory. */

/* An immutable result. */
typedef struct vb_result vb_result;

/* Limits for one check or run. A field that is 0 uses the default in its comment. */
typedef struct vb_limits {
    uint64_t max_source_bytes; /* 1 MiB */
    uint64_t max_instructions; /* 1,000,000 */
    uint64_t max_output_bytes; /* 64 KiB */
    uint64_t max_string_bytes; /* 32 MiB of live string data */
    uint64_t max_call_frames;  /* 256 */
} vb_limits;

/* The ABI version of the library that is linked. */
uint32_t vb_abi_version(void);

/*
 * Checks one VBA module without running it.
 *
 * `name` appears in diagnostics. Pass NULL and 0 for the name "module". `source` must not be
 * NULL, even when `source_len` is 0. `limits` may be NULL for all defaults.
 *
 * Returns NULL only for an internal defect or when memory runs out. The vb_result_* functions
 * accept NULL and report VB_STATUS_INTERNAL for it, so one status check covers every case.
 */
vb_result *vb_check_utf8(const uint8_t *name, size_t name_len,
                         const uint8_t *source, size_t source_len,
                         const vb_limits *limits);

/*
 * Checks one VBA module and runs its public, parameterless `Sub Main` in fresh state.
 * Arguments and return value are the same as for vb_check_utf8. A run that fails has no output.
 */
vb_result *vb_run_utf8(const uint8_t *name, size_t name_len,
                       const uint8_t *source, size_t source_len,
                       const vb_limits *limits);

/*
 * Lists the VBA modules of a macro-enabled Office package, such as an .xlsm file, or of a bare
 * vbaProject.bin. It never runs a macro and never tries to open a protected project.
 *
 * On success the diagnostics hold notes that a user must see. The reader covers source text
 * only, so the result does not show what an Office installation would execute.
 */
vb_result *vb_inspect_office_bytes(const uint8_t *data, size_t len);

/* One of the VB_STATUS_* values. NULL gives VB_STATUS_INTERNAL. */
uint32_t vb_result_status(const vb_result *result);

/* Everything that Debug.Print wrote. The pointer is NULL only when `result` is NULL. */
const uint8_t *vb_result_output_ptr(const vb_result *result);
size_t vb_result_output_len(const vb_result *result);

/* Diagnostics, one per line. The pointer is NULL only when `result` is NULL. */
const uint8_t *vb_result_diag_ptr(const vb_result *result);
size_t vb_result_diag_len(const vb_result *result);

/* Modules that vb_inspect_office_bytes found, in project order. An index at or past the count
 * gives NULL and 0. */
size_t vb_result_module_count(const vb_result *result);
const uint8_t *vb_result_module_name_ptr(const vb_result *result, size_t index);
size_t vb_result_module_name_len(const vb_result *result, size_t index);

/*
 * Releases `*result` and sets it to NULL, so a repeated call on the same variable does nothing.
 * `result` itself may be NULL. Another copy of the released pointer is dangling: never use it
 * and never release it.
 */
void vb_result_free(vb_result **result);

#ifdef __cplusplus
}
#endif

#endif /* VISUALBLOOD_H */
