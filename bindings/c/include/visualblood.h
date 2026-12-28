/*
 * Visual Blood C interface, ABI version 2.
 *
 * Checks and runs VBA source, keeps a project running in a session, and lists the VBA modules of
 * an Office file. The library does no file, network or console access. It returns everything that
 * a program prints.
 *
 * Calling convention
 *   Every function uses the platform C calling convention. The interface needs a 64-bit target.
 *   No function unwinds or exits the process. Hosted functions invoke caller-supplied vb_host
 *   callbacks synchronously during open/run/call. Call vb_abi_version() once and compare
 *   it with VB_ABI_VERSION before you use anything else.
 *
 * Ownership
 *   Inputs belong to the caller. The library reads them during the call and keeps no pointer to
 *   them. Do not change an input buffer from another thread during the call.
 *   Each function that returns a `vb_result *` returns one new result that the caller owns.
 *   Release it with vb_result_free. The pointers that the vb_result_* functions return stay valid
 *   until that release. Never pass them to free().
 *   The caller also owns each session that it opens, and ends it with vb_session_close. Results
 *   do not depend on their session and may outlive it.
 *
 * Text
 *   All text is UTF-8 with an explicit length. It has no terminating NUL and may contain NUL.
 *
 * Threads
 *   Calls are independent and may run at the same time. A result never changes, so many threads
 *   may read it, and any one thread may release it after they finish. A run occupies its thread
 *   until it ends or reaches a limit; there is no way to cancel it. Allow at least 1 MiB of stack.
 *   A session may move from thread to thread, but only one call at a time may use it. A second
 *   call at the same time fails and does nothing. Do not close a session during a call.
 *   vb_session_cancel() may be called from another thread to request cooperative cancellation.
 *   Do not unload the shared library while a thread that called it is alive.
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

/* A running project. The value is a handle and not an address: never read through it. */
typedef struct vb_session vb_session;

/* Values of vb_module_source.kind. */
#define VB_MODULE_STANDARD 0u /* A standard module, as in a .bas file. */
#define VB_MODULE_CLASS 1u    /* A class module, as in a .cls file. */

/* Values of vb_host_invoke_fn's `kind` parameter (COM INVOKEKIND). */
#define VB_INVOKE_METHOD 0u
#define VB_INVOKE_PROPERTY_GET 1u
#define VB_INVOKE_PROPERTY_LET 2u
#define VB_INVOKE_PROPERTY_SET 3u

/* Value tags for vb_host_value.kind. */
#define VB_HOST_VAL_EMPTY 0u
#define VB_HOST_VAL_NULL 1u
#define VB_HOST_VAL_BOOL 2u
#define VB_HOST_VAL_INT 3u
#define VB_HOST_VAL_LONG 4u
#define VB_HOST_VAL_DOUBLE 5u
#define VB_HOST_VAL_BYTE 6u
#define VB_HOST_VAL_CURRENCY 7u /* Scaled by 10,000 (exact 64-bit fixed-point). */
#define VB_HOST_VAL_DATE 8u     /* COM/Excel serial date (IEEE 754 double). */
#define VB_HOST_VAL_STRING 9u   /* UTF-8 slice in `str_data`/`str_len`. */
#define VB_HOST_VAL_OBJECT 10u  /* Host handle in `obj`. */
#define VB_HOST_VAL_NOTHING 11u
#define VB_HOST_VAL_ARRAY 12u   /* Element slice in `arr_data`/`arr_len`. */
#define VB_HOST_VAL_MISSING 13u /* Omitted optional Variant argument (`IsMissing`). */
#define VB_HOST_VAL_ERROR 14u   /* VBA `CVErr(code)` in `int_val` (i32, != -2147352572). */
#define VB_HOST_VAL_ARRAY2D 15u /* Row-major 2D matrix in `arr_data`/`arr_len` (`arr_rows * arr_cols`). */
#define VB_HOST_VAL_SINGLE 16u  /* VBA `Single` (IEEE 754 float32 stored in `float_val`, VarType 4). */

/* Error codes returned by host callbacks. Only VB_HOST_ERR_VBA reaches `On Error`. */
#define VB_HOST_ERR_OK 0u
#define VB_HOST_ERR_DENIED 1u
#define VB_HOST_ERR_STALE_HANDLE 2u
#define VB_HOST_ERR_UNKNOWN_ROOT 3u
#define VB_HOST_ERR_UNKNOWN_MEMBER 4u
#define VB_HOST_ERR_INVALID_ARGS 5u
#define VB_HOST_ERR_VBA 6u

/* Bitmask flags for vb_host_options.typelibs and vb_check_with_options. */
#define VB_TYPELIB_NONE 0u
#define VB_TYPELIB_WORD 1u  /* Word, Office, Scripting, VBScript RegExp, VBIDE, MSForms, MSXML2, WinHttp. */
#define VB_TYPELIB_EXCEL 2u /* Excel, Office, Scripting, VBScript RegExp, VBIDE, MSForms, MSXML2, WinHttp. */

/*
 * One module of a project. `name` appears in diagnostics and may be a file name. The module is
 * called what its `Attribute VB_Name` says, or else `name` without folder and extension.
 */
typedef struct vb_module_source {
    const uint8_t *name;
    uint64_t name_len;
    const uint8_t *src; /* Must not be NULL, even when `src_len` is 0. */
    uint64_t src_len;
    uint32_t kind;
    uint32_t reserved; /* Set it to 0. */
} vb_module_source;

/* A piece of UTF-8 text. `data` may be NULL when `len` is 0. */
typedef struct vb_text {
    const uint8_t *data;
    uint64_t len;
} vb_text;

/* Limits for one check, one run, or each call of a session. A field that is 0 uses the default in
 * its comment. `struct_size` must be 0 or sizeof(vb_limits). */
typedef struct vb_limits {
    uint64_t struct_size;       /* 0 or sizeof(vb_limits). */
    uint64_t max_source_bytes;  /* 1 MiB */
    uint64_t max_instructions;  /* 1,000,000 */
    uint64_t max_output_bytes;  /* 64 KiB */
    uint64_t max_string_bytes;  /* 32 MiB of live data. A session counts all that it keeps. */
    uint64_t max_call_frames;   /* 256 */
    uint64_t max_host_requests; /* 1,000 */
} vb_limits;

/* Names one object of a host. Only valid for the session and generation it was made for. */
typedef struct vb_host_handle {
    uint64_t session_id;
    uint32_t object_id;
    uint32_t generation;
} vb_host_handle;

/*
 * One value crossing the host boundary.
 *
 * When passed into `invoke`, any `str_data` pointer borrows memory valid only for that call.
 * When returned from `invoke` via `out_value`, the engine copies `str_data` immediately before
 * the callback returns, so the host may store returned text in its own reusable scratch buffer
 * inside `user_data`.
 */
typedef struct vb_host_value {
    uint32_t kind;           /* One of VB_HOST_VAL_*. */
    uint32_t reserved;       /* Set to 0. */
    int64_t int_val;         /* Bool (0/1), Byte (0..255), Integer, Long, or Currency (raw*10000). */
    double float_val;        /* Double or Date serial. */
    const uint8_t *str_data; /* UTF-8 bytes when kind == VB_HOST_VAL_STRING. */
    uint64_t str_len;
    vb_host_handle obj;      /* Object handle when kind == VB_HOST_VAL_OBJECT. */
    const struct vb_host_value *arr_data; /* Elements when kind == VB_HOST_VAL_ARRAY or ARRAY2D. */
    uint64_t arr_len;
    uint32_t arr_rows;      /* Row count when kind == VB_HOST_VAL_ARRAY2D. */
    uint32_t arr_cols;      /* Column count when kind == VB_HOST_VAL_ARRAY2D. */
    int32_t arr_lower_row;  /* First row index (LBound 1) when kind == VB_HOST_VAL_ARRAY2D. */
    int32_t arr_lower_col;  /* First column index (LBound 2) when kind == VB_HOST_VAL_ARRAY2D. */
} vb_host_value;

/*
 * Error detail populated when a host callback returns a non-zero VB_HOST_ERR_* code.
 * The engine copies `message` immediately before returning from the callback.
 */
typedef struct vb_host_error {
    uint32_t kind;          /* One of VB_HOST_ERR_*. */
    int32_t number;         /* VBA Err.Number when kind == VB_HOST_ERR_VBA. */
    const uint8_t *message; /* Optional UTF-8 message. */
    uint64_t message_len;
} vb_host_error;

/* Resolves a global root name such as "ActiveDocument" to a host handle. */
typedef uint32_t (*vb_host_get_root_fn)(void *user_data,
                                        const uint8_t *name, size_t name_len,
                                        vb_host_handle *out_handle,
                                        vb_host_error *out_error);

/*
 * Dispatches a member call on `receiver`. An empty `member` denotes the default member.
 * For VB_INVOKE_PROPERTY_LET and VB_INVOKE_PROPERTY_SET, the new value is the last argument.
 */
typedef uint32_t (*vb_host_invoke_fn)(void *user_data,
                                      vb_host_handle receiver,
                                      const uint8_t *member, size_t member_len,
                                      uint32_t kind,
                                      const vb_host_value *args, size_t arg_count,
                                      vb_host_value *out_value,
                                      vb_host_error *out_error);

/* Releases a handle that the program no longer references. */
typedef void (*vb_host_release_handle_fn)(void *user_data, vb_host_handle handle);

/* A named argument crossing the host boundary (`Name:=Value`). */
typedef struct vb_host_named_arg {
    const uint8_t *name;
    uint64_t name_len;
    vb_host_value value;
} vb_host_named_arg;

/*
 * Dispatches a member call with named arguments on `receiver`.
 * Borrows `member`, `positional`, and `named` for the duration of the call.
 */
typedef uint32_t (*vb_host_invoke_named_fn)(void *user_data,
                                            vb_host_handle receiver,
                                            const uint8_t *member, size_t member_len,
                                            uint32_t kind,
                                            const vb_host_value *positional, size_t positional_count,
                                            const vb_host_named_arg *named, size_t named_count,
                                            vb_host_value *out_value,
                                            vb_host_error *out_error);

/* Optional configuration extending vb_host (alpha ABI v1). */
typedef struct vb_host_options {
    uint32_t typelibs;                    /* Bitwise OR of VB_TYPELIB_*. */
    uint32_t reserved;                    /* Set to 0. */
    vb_host_invoke_named_fn invoke_named; /* May be NULL if named arguments are unsupported. */
} vb_host_options;

/*
 * Host callback table for embedding VBA inside an application.
 *
 * The engine copies `roots` and the fields of this structure during open/run.
 * `user_data` and the callback code must stay valid until `vb_session_close` returns
 * (for vb_session_open_with_host) or until `vb_run_with_host` returns.
 * Callbacks are never invoked concurrently on the same session and must not unwind.
 */
typedef struct vb_host {
    uint64_t session_id;
    const vb_text *roots; /* May be NULL when `root_count` is 0. */
    uint64_t root_count;
    void *user_data;
    vb_host_get_root_fn get_root;
    vb_host_invoke_fn invoke;
    vb_host_release_handle_fn release_handle;
} vb_host;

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
 * Same as vb_check_utf8, attaching the type libraries selected by `typelibs` (VB_TYPELIB_*).
 */
vb_result *vb_check_with_options(const uint8_t *name, size_t name_len,
                                 const uint8_t *source, size_t source_len,
                                 const vb_limits *limits,
                                 uint32_t typelibs);

/*
 * Compiles one VBA module and returns derived ProgramInfo (capabilities, handlers, macros) as
 * UTF-8 JSON inside vb_result_output_ptr/len on VB_STATUS_OK.
 */
vb_result *vb_program_info_utf8(const uint8_t *name, size_t name_len,
                                const uint8_t *source, size_t source_len,
                                const vb_limits *limits,
                                uint32_t typelibs);

/*
 * Checks one VBA module and runs its public, parameterless `Sub Main` in fresh state.
 * Arguments and return value are the same as for vb_check_utf8. Any output printed before a
 * failure is retained when supplied by the engine.
 */
vb_result *vb_run_utf8(const uint8_t *name, size_t name_len,
                       const uint8_t *source, size_t source_len,
                       const vb_limits *limits);

/*
 * Checks one VBA module and runs one public procedure without parameters in fresh state.
 *
 * `entry` is `Proc` or `Module.Proc`. An `entry_len` of 0 selects `Main`. The module is called
 * what its `Attribute VB_Name` says, or else "module". The rest is the same as for vb_run_utf8.
 */
vb_result *vb_run_entry(const uint8_t *src, size_t src_len,
                        const uint8_t *entry, size_t entry_len,
                        const vb_limits *limits);

/*
 * Compiles one standard module and opens a session with it. No program text runs yet.
 *
 * On success `*out_session` is the new session. On any failure it is NULL and the result says why.
 * Release the result in both cases. The limits hold for each call of the session.
 */
vb_result *vb_session_open(const uint8_t *src, size_t src_len,
                           const vb_limits *limits, vb_session **out_session);

/*
 * The same for a project of 1 to 4096 standard and class modules. The source limit holds for all
 * of them together.
 */
vb_result *vb_session_open_project(const vb_module_source *modules, size_t module_count,
                                   const vb_limits *limits, vb_session **out_session);

/*
 * Compiles a project of 1 to 4096 standard and class modules against `host` and opens a session.
 * Every non-denied global root referenced by the project must appear in `host->roots`.
 * On failure `*out_session` is NULL and the returned result explains why.
 */
vb_result *vb_session_open_with_host(const vb_module_source *modules, size_t module_count,
                                     const vb_limits *limits,
                                     const vb_host *host,
                                     vb_session **out_session);

/*
 * Compiles a project against `host`, runs `entry` (or `Sub Main` when `entry_len` is 0) in fresh
 * state, releases every acquired host handle before returning, and closes the session.
 */
vb_result *vb_run_with_host(const vb_module_source *modules, size_t module_count,
                            const uint8_t *entry, size_t entry_len,
                            const vb_limits *limits,
                            const vb_host *host);

/*
 * Same as vb_session_open_with_host, with optional type libraries and `invoke_named` callback.
 * `options` may be NULL.
 */
vb_result *vb_session_open_with_host_options(const vb_module_source *modules, size_t module_count,
                                             const vb_limits *limits,
                                             const vb_host *host,
                                             const vb_host_options *options,
                                             vb_session **out_session);

/*
 * Same as vb_run_with_host, with optional type libraries and `invoke_named` callback.
 * `options` may be NULL.
 */
vb_result *vb_run_with_host_options(const vb_module_source *modules, size_t module_count,
                                    const uint8_t *entry, size_t entry_len,
                                    const vb_limits *limits,
                                    const vb_host *host,
                                    const vb_host_options *options);

/*
 * Extracts VBA modules (standard, class, non-empty document, and form modules) from raw
 * Office container bytes (.docm, .dotm, .xlsm, .xlam, or vbaProject.bin), compiles them
 * against `host` and `options`, and opens a session.
 */
vb_result *vb_session_open_office_with_host(const uint8_t *data, size_t data_len,
                                            const vb_limits *limits,
                                            const vb_host *host,
                                            const vb_host_options *options,
                                            vb_session **out_session);

/*
 * Extracts VBA modules from raw Office container bytes, compiles against `host` and `options`,
 * runs `entry` (or `Sub Main` when `entry_len` is 0), releases every acquired host handle,
 * and closes the session.
 */
vb_result *vb_run_office_with_host(const uint8_t *data, size_t data_len,
                                   const uint8_t *entry, size_t entry_len,
                                   const vb_limits *limits,
                                   const vb_host *host,
                                   const vb_host_options *options);

/*
 * Runs a public procedure of a standard module. Module-level variables, and the objects that they
 * hold, keep their values from call to call.
 *
 * `entry` is as for vb_run_entry. There is one argument for each parameter, at most 60, and each
 * parameter must be ByVal. Arguments go in as text and are converted to the type of the parameter,
 * so a Variant parameter gets a String. `args` may be NULL when `arg_count` is 0.
 *
 * After VB_STATUS_INVALID nothing has run and the session goes on. After VB_STATUS_VBA_ERROR the
 * session goes on with the state that the error left. After any other failure of a program every
 * later call fails with the diagnostic VB5005, and all that is left to do is to close the session.
 * A call that is refused for the size or number of its arguments does not end the session.
 */
vb_result *vb_session_call(vb_session *session,
                           const uint8_t *entry, size_t entry_len,
                           const vb_text *args, size_t arg_count);

/*
 * Reports whether any live listener on `session` handles `event_name` on `source`.
 * Returns 1 when a listener exists, 0 otherwise (including NULL/closed session).
 */
int32_t vb_session_has_listener(vb_session *session,
                                vb_host_handle source,
                                const uint8_t *event_name, size_t event_name_len);

/*
 * Dispatches `event_name` on `source` with `args` across matching listeners on `session`.
 * Updated ByRef argument values are attached to the returned vb_result and read with
 * vb_result_arg_count / vb_result_arg until vb_result_free.
 */
vb_result *vb_session_raise_event(vb_session *session,
                                  vb_host_handle source,
                                  const uint8_t *event_name, size_t event_name_len,
                                  const vb_host_value *args, size_t arg_count);

/*
 * Returns derived ProgramInfo (capabilities, handlers, macros) for an open session as UTF-8 JSON
 * inside vb_result_output_ptr/len on VB_STATUS_OK.
 */
vb_result *vb_session_program_info(vb_session *session);

/*
 * Requests cooperative cancellation of the current or next call on `session`.
 * Safe to call from another thread while vb_session_call is active. Passing NULL or a closed
 * session handle does nothing.
 */
void vb_session_cancel(vb_session *session);

/*
 * Ends `*session` and sets it to NULL, so a repeated call on the same variable does nothing.
 * `session` itself may be NULL. No Class_Terminate runs, as when Excel resets a project. Another
 * copy of the handle is stale after this: a call with it fails, and closing it does nothing.
 */
void vb_session_close(vb_session **session);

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

/*
 * Structured diagnostic fields for the first error, when present.
 * `vb_result_error_code_ptr` is NULL when no code is recorded or `result` is NULL.
 * `vb_result_error_line` is 0 when no source line applies.
 * `vb_result_vba_error_number` is 0 when the failure is not a VBA runtime error.
 */
const uint8_t *vb_result_error_code_ptr(const vb_result *result);
size_t vb_result_error_code_len(const vb_result *result);
uint32_t vb_result_error_line(const vb_result *result);
int32_t vb_result_vba_error_number(const vb_result *result);

/*
 * The value that a Function returned. The type is the VarType number of VBA, such as 3 for a Long
 * and 8 for a String. It is VB_NO_VALUE after a Sub, a failure or a check, and the pointer is NULL
 * then. The text is what Debug.Print would show for the value, without a line end.
 */
#define VB_NO_VALUE (-1)
int32_t vb_result_value_type(const vb_result *result);
const uint8_t *vb_result_value_ptr(const vb_result *result);
size_t vb_result_value_len(const vb_result *result);

/* Modules that vb_inspect_office_bytes found, in project order. An index at or past the count
 * gives NULL and 0. */
size_t vb_result_module_count(const vb_result *result);
const uint8_t *vb_result_module_name_ptr(const vb_result *result, size_t index);
size_t vb_result_module_name_len(const vb_result *result, size_t index);

/*
 * Event output arguments (including updated ByRef values) attached to a result returned by
 * vb_session_raise_event. Pointers inside `out_value` stay valid until vb_result_free.
 * vb_result_arg returns 1 on success, 0 when `result` is NULL, `out_value` is NULL, or `index`
 * is out of range.
 */
size_t vb_result_arg_count(const vb_result *result);
int32_t vb_result_arg(const vb_result *result, size_t index, vb_host_value *out_value);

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
