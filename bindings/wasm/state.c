/*
 * The two facts that Blood cannot express: storage that lives between calls, and the size of
 * linear memory. Everything else is in wasm.blood.
 */
#include <stdint.h>

/* The text of the last check or run: the output bytes, then the diagnostic bytes. */
struct vb_wasm_last {
    uint8_t *text;
    uint32_t out_len;
    uint32_t diag_len;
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
