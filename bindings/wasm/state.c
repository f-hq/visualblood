/*
 * The two facts that Blood cannot express: storage that lives between calls, and the size of
 * linear memory. Everything else is in wasm.blood.
 */
#include <stdint.h>

/* The text of the last call: the output bytes, then the diagnostic bytes. `session` is the handle
 * of a session that the call opened, or 0. */
struct vb_wasm_last {
    uint8_t *text;
    uint32_t out_len;
    uint32_t diag_len;
    uint64_t session;
};

struct vb_wasm_last *vb_wasm_last_result(void) {
    static struct vb_wasm_last last;
    return &last;
}

uint64_t vb_wasm_memory_end(void) {
#ifdef __wasm__
    return (uint64_t)__builtin_wasm_memory_size(0) * 65536;
#else
    return UINT64_MAX; /* A native build runs only the package tests. */
#endif
}
