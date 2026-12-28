/*
 * Compiles only when visualblood.h agrees with the header that the Blood compiler generates.
 * C23 accepts a repeated declaration, or a repeated structure, only when both are the same.
 */
#include <stddef.h>
#define vb_cabi_ResultHeader vb_result
#define vb_cabi_RunLimits vb_limits
#define vb_cabi_SourceModule vb_module_source
#define vb_cabi_TextArg vb_text
#define vb_cabi_SessionTag vb_session
#define vb_cabi_CHostHandle vb_host_handle
#define vb_cabi_CHostValue vb_host_value
/* vb_host uses typed C function pointers, whereas Blood emits uint64_t slots for @indirect. */
#define vb_session_open_with_host vb_generated_session_open_with_host
#define vb_run_with_host vb_generated_run_with_host
#define vb_session_open_with_host_options vb_generated_session_open_with_host_options
#define vb_run_with_host_options vb_generated_run_with_host_options
#define vb_session_open_office_with_host vb_generated_session_open_office_with_host
#define vb_run_office_with_host vb_generated_run_office_with_host
#include "visualblood_generated.h"
#undef vb_session_open_with_host
#undef vb_run_with_host
#undef vb_session_open_with_host_options
#undef vb_run_with_host_options
#undef vb_session_open_office_with_host
#undef vb_run_office_with_host
#include "visualblood.h"

static_assert(sizeof(size_t) == sizeof(uint64_t), "the ABI passes lengths as 64-bit integers");

static_assert(sizeof(vb_limits) == 56 && alignof(vb_limits) == 8, "vb_limits layout");
static_assert(sizeof(vb_limits) == sizeof(vb_cabi_RunLimits), "vb_limits size matches generated");
static_assert(offsetof(vb_limits, struct_size) == 0, "vb_limits.struct_size");
static_assert(offsetof(vb_limits, max_source_bytes) == 8, "vb_limits.max_source_bytes");
static_assert(offsetof(vb_limits, max_instructions) == 16, "vb_limits.max_instructions");
static_assert(offsetof(vb_limits, max_output_bytes) == 24, "vb_limits.max_output_bytes");
static_assert(offsetof(vb_limits, max_string_bytes) == 32, "vb_limits.max_string_bytes");
static_assert(offsetof(vb_limits, max_call_frames) == 40, "vb_limits.max_call_frames");
static_assert(offsetof(vb_limits, max_host_requests) == 48, "vb_limits.max_host_requests");

static_assert(sizeof(vb_host_handle) == 16 && alignof(vb_host_handle) == 8, "vb_host_handle layout");
static_assert(offsetof(vb_host_handle, session_id) == 0, "vb_host_handle.session_id");
static_assert(offsetof(vb_host_handle, object_id) == 8, "vb_host_handle.object_id");
static_assert(offsetof(vb_host_handle, generation) == 12, "vb_host_handle.generation");

static_assert(sizeof(vb_host_value) == 88 && alignof(vb_host_value) == 8, "vb_host_value layout");
static_assert(offsetof(vb_host_value, kind) == 0, "vb_host_value.kind");
static_assert(offsetof(vb_host_value, reserved) == 4, "vb_host_value.reserved");
static_assert(offsetof(vb_host_value, int_val) == 8, "vb_host_value.int_val");
static_assert(offsetof(vb_host_value, float_val) == 16, "vb_host_value.float_val");
static_assert(offsetof(vb_host_value, str_data) == 24, "vb_host_value.str_data");
static_assert(offsetof(vb_host_value, str_len) == 32, "vb_host_value.str_len");
static_assert(offsetof(vb_host_value, obj) == 40, "vb_host_value.obj");
static_assert(offsetof(vb_host_value, arr_data) == 56, "vb_host_value.arr_data");
static_assert(offsetof(vb_host_value, arr_len) == 64, "vb_host_value.arr_len");
static_assert(offsetof(vb_host_value, arr_rows) == 72, "vb_host_value.arr_rows");
static_assert(offsetof(vb_host_value, arr_cols) == 76, "vb_host_value.arr_cols");
static_assert(offsetof(vb_host_value, arr_lower_row) == 80, "vb_host_value.arr_lower_row");
static_assert(offsetof(vb_host_value, arr_lower_col) == 84, "vb_host_value.arr_lower_col");

static_assert(sizeof(vb_host_error) == 24 && alignof(vb_host_error) == 8, "vb_host_error layout");
static_assert(offsetof(vb_host_error, kind) == 0, "vb_host_error.kind");
static_assert(offsetof(vb_host_error, number) == 4, "vb_host_error.number");
static_assert(offsetof(vb_host_error, message) == 8, "vb_host_error.message");
static_assert(offsetof(vb_host_error, message_len) == 16, "vb_host_error.message_len");

static_assert(sizeof(vb_host) == sizeof(vb_cabi_CHostVtable), "vb_host size matches generated vtable");
static_assert(alignof(vb_host) == alignof(vb_cabi_CHostVtable), "vb_host align matches generated vtable");
static_assert(offsetof(vb_host, session_id) == offsetof(vb_cabi_CHostVtable, session_id), "vb_host.session_id");
static_assert(offsetof(vb_host, roots) == offsetof(vb_cabi_CHostVtable, roots), "vb_host.roots");
static_assert(offsetof(vb_host, root_count) == offsetof(vb_cabi_CHostVtable, root_count), "vb_host.root_count");
static_assert(offsetof(vb_host, user_data) == offsetof(vb_cabi_CHostVtable, user_data), "vb_host.user_data");
static_assert(offsetof(vb_host, get_root) == offsetof(vb_cabi_CHostVtable, get_root), "vb_host.get_root");
static_assert(offsetof(vb_host, invoke) == offsetof(vb_cabi_CHostVtable, invoke), "vb_host.invoke");
static_assert(offsetof(vb_host, release_handle) == offsetof(vb_cabi_CHostVtable, release_handle), "vb_host.release_handle");

static_assert(sizeof(vb_host_named_arg) == 104 && alignof(vb_host_named_arg) == 8, "vb_host_named_arg layout");
static_assert(offsetof(vb_host_named_arg, name) == 0, "vb_host_named_arg.name");
static_assert(offsetof(vb_host_named_arg, name_len) == 8, "vb_host_named_arg.name_len");
static_assert(offsetof(vb_host_named_arg, value) == 16, "vb_host_named_arg.value");

static_assert(sizeof(vb_host_options) == 16 && alignof(vb_host_options) == 8, "vb_host_options layout");
static_assert(sizeof(vb_host_options) == sizeof(vb_cabi_CHostOptions), "vb_host_options size matches generated");
static_assert(offsetof(vb_host_options, typelibs) == offsetof(vb_cabi_CHostOptions, typelibs), "vb_host_options.typelibs");
static_assert(offsetof(vb_host_options, reserved) == offsetof(vb_cabi_CHostOptions, reserved), "vb_host_options.reserved");
static_assert(offsetof(vb_host_options, invoke_named) == offsetof(vb_cabi_CHostOptions, invoke_named), "vb_host_options.invoke_named");
