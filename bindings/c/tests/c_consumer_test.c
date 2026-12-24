/*
 * Standalone C11 consumer of visualblood.h. It uses nothing else from Visual Blood.
 * Usage: c_consumer_test hello.bas fibonacci.bas workbook.xlsm vbaProject.bin
 */
#include "visualblood.h"

#include <pthread.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

static int failures = 0;
static int checks = 0;

#define CHECK(cond)                                                        \
    do {                                                                   \
        checks++;                                                          \
        if (!(cond)) {                                                     \
            failures++;                                                    \
            fprintf(stderr, "%s:%d: failed: %s\n", __FILE__, __LINE__, #cond); \
        }                                                                  \
    } while (0)

typedef struct {
    uint8_t *data;
    size_t len;
} buffer;

static buffer read_file(const char *path) {
    FILE *f = fopen(path, "rb");
    long len = -1;
    if (f != NULL && fseek(f, 0, SEEK_END) == 0) {
        len = ftell(f);
    }
    buffer b = {len > 0 ? malloc((size_t)len) : NULL, len > 0 ? (size_t)len : 0};
    if (b.data == NULL || fseek(f, 0, SEEK_SET) != 0 || fread(b.data, 1, b.len, f) != b.len) {
        fprintf(stderr, "cannot read %s\n", path);
        exit(2);
    }
    fclose(f);
    return b;
}

static const uint8_t *bytes(const char *s) { return (const uint8_t *)s; }

static vb_result *run(const char *source, const vb_limits *limits) {
    return vb_run_utf8(bytes("t.bas"), 5, bytes(source), strlen(source), limits);
}

static int text_is(const uint8_t *data, size_t len, const char *want) {
    return data != NULL && len == strlen(want) && memcmp(data, want, len) == 0;
}

static int output_is(const vb_result *r, const char *want) {
    return text_is(vb_result_output_ptr(r), vb_result_output_len(r), want);
}

static int diag_has(const vb_result *r, const char *want) {
    const char *at = (const char *)vb_result_diag_ptr(r);
    size_t len = vb_result_diag_len(r), n = strlen(want);
    for (size_t i = 0; at != NULL && i + n <= len; i++) {
        if (memcmp(at + i, want, n) == 0) {
            return 1;
        }
    }
    return 0;
}

/* Checks the status and the diagnostic text of a failed call, then releases it. */
static void expect_failure(vb_result *r, uint32_t status, const char *diag) {
    CHECK(r != NULL);
    CHECK(vb_result_status(r) == status);
    CHECK(diag_has(r, diag));
    CHECK(vb_result_output_len(r) == 0);
    CHECK(vb_result_module_count(r) == 0);
    if (vb_result_status(r) != status || !diag_has(r, diag)) {
        fprintf(stderr, "  wanted %u \"%s\", got %u \"%.*s\"\n", status, diag, vb_result_status(r),
                (int)vb_result_diag_len(r), (const char *)vb_result_diag_ptr(r));
    }
    vb_result_free(&r);
}

static void test_programs(buffer hello, buffer fib) {
    vb_result *r = vb_check_utf8(bytes("hello.bas"), 9, hello.data, hello.len, NULL);
    CHECK(r != NULL && vb_result_status(r) == VB_STATUS_OK);
    CHECK(vb_result_output_len(r) == 0 && vb_result_diag_len(r) == 0);
    vb_result_free(&r);

    r = vb_run_utf8(bytes("hello.bas"), 9, hello.data, hello.len, NULL);
    CHECK(vb_result_status(r) == VB_STATUS_OK && vb_result_diag_len(r) == 0);
    CHECK(output_is(r, "Hello, Visual Blood\n"));
    vb_result_free(&r);

    r = vb_run_utf8(bytes("fibonacci.bas"), 13, fib.data, fib.len, NULL);
    CHECK(vb_result_status(r) == VB_STATUS_OK && output_is(r, "55\n"));
    vb_result_free(&r);
}

static void test_bad_arguments(void) {
    const uint8_t *src = bytes("Sub Main()\nEnd Sub\n");
    const uint8_t invalid[] = {0x27, 0xC3, 0x28};
    expect_failure(vb_check_utf8(NULL, 0, NULL, 0, NULL), VB_STATUS_INVALID, "source pointer is NULL");
    expect_failure(vb_run_utf8(NULL, 0, NULL, 10, NULL), VB_STATUS_INVALID, "source pointer is NULL");
    expect_failure(vb_run_utf8(NULL, 4, src, 19, NULL), VB_STATUS_INVALID, "module name pointer is NULL");
    expect_failure(vb_inspect_office_bytes(NULL, 0), VB_STATUS_INVALID, "Office file pointer is NULL");

    /* Lengths that no object can have must be refused before any read. */
    expect_failure(vb_run_utf8(NULL, 0, src, SIZE_MAX, NULL), VB_STATUS_INVALID, "overflows");
    expect_failure(vb_run_utf8(src, SIZE_MAX / 2 + 1, src, 19, NULL), VB_STATUS_INVALID, "overflows");
    expect_failure(vb_inspect_office_bytes(src, SIZE_MAX), VB_STATUS_INVALID, "overflows");
    expect_failure(vb_run_utf8(NULL, 0, (const uint8_t *)(UINTPTR_MAX - 4), 19, NULL), VB_STATUS_INVALID, "overflows");

    expect_failure(vb_check_utf8(NULL, 0, invalid, 3, NULL), VB_STATUS_INVALID, "module:1:1: [decode/VB0003]");
    expect_failure(vb_run_utf8(invalid, 3, src, 19, NULL), VB_STATUS_INVALID, "module name is not valid UTF-8");
}

static void test_program_failures(void) {
    expect_failure(run("Sub Main()\nDebug.Print \"hi\"\nx = = 1\nEnd Sub\n", NULL), VB_STATUS_INVALID, "t.bas:3:5: [parse/VB2001]");
    expect_failure(run("Sub Other()\nEnd Sub\n", NULL), VB_STATUS_INVALID, "VB2100");
    expect_failure(run("Sub Main()\nDebug.Print 2147483647 + 1\nEnd Sub\n", NULL), VB_STATUS_VBA_ERROR, "VB4006");
    expect_failure(run("Sub Main()\nOn Error Resume Next\nEnd Sub\n", NULL), VB_STATUS_UNSUPPORTED, "VB2911");
}

static void test_limits(void) {
    const char *loop = "Sub Main()\nDim i As Long\nFor i = 1 To 1000\nNext\nDebug.Print i\nEnd Sub\n";
    const char *recursive = "Function F(ByVal n As Long) As Long\nIf n > 0 Then\nF = F(n - 1)\nEnd If\nEnd Function\n"
                            "Sub Main()\nDebug.Print F(20)\nEnd Sub\n";
    const char *forever = "Sub Main()\nDim i As Long\nFor i = 1 To 2 Step 0\nNext\nEnd Sub\n";
    vb_limits zero = {0};
    vb_result *r = run(loop, &zero);
    CHECK(vb_result_status(r) == VB_STATUS_OK && output_is(r, "1001\n"));
    vb_result_free(&r);

    expect_failure(run(forever, NULL), VB_STATUS_LIMIT, "VB5002");
    expect_failure(run(loop, &(vb_limits){.max_instructions = 100}), VB_STATUS_LIMIT, "VB5002");
    expect_failure(run(loop, &(vb_limits){.max_source_bytes = 10}), VB_STATUS_LIMIT, "exceeds the limit of 10 bytes");
    expect_failure(run("Sub Main()\nDebug.Print \"four\"\nEnd Sub\n", &(vb_limits){.max_output_bytes = 3}), VB_STATUS_LIMIT, "VB500");
    expect_failure(run(recursive, &(vb_limits){.max_call_frames = 10}), VB_STATUS_LIMIT, "VB5001");
    expect_failure(run("Sub Main()\nDim s As String\ns = \"0123456789\"\nEnd Sub\n", &(vb_limits){.max_string_bytes = 5}), VB_STATUS_LIMIT, "VB500");

    /* One byte above the default source limit, and a name above its fixed limit. */
    size_t big = (1u << 20) + 1;
    uint8_t *space = malloc(big);
    CHECK(space != NULL);
    memset(space, ' ', big);
    expect_failure(vb_check_utf8(NULL, 0, space, big, NULL), VB_STATUS_LIMIT, "1048576 bytes");
    expect_failure(vb_check_utf8(space, 1025, space, 1, NULL), VB_STATUS_LIMIT, "module name");
    free(space);
}

static void test_release(void) {
    vb_result *r = run("Sub Main()\nEnd Sub\n", NULL);
    CHECK(r != NULL);
    vb_result_free(&r);
    CHECK(r == NULL);
    vb_result_free(&r);
    vb_result_free(&r);
    vb_result_free(NULL);

    CHECK(vb_result_status(NULL) == VB_STATUS_INTERNAL);
    CHECK(vb_result_output_ptr(NULL) == NULL && vb_result_output_len(NULL) == 0);
    CHECK(vb_result_diag_ptr(NULL) == NULL && vb_result_diag_len(NULL) == 0);
    CHECK(vb_result_module_count(NULL) == 0);
    CHECK(vb_result_module_name_ptr(NULL, 0) == NULL && vb_result_module_name_len(NULL, 0) == 0);
}

static void expect_modules(buffer file) {
    static const char *const want[] = {"ThisWorkbook", "Sheet1", "hello", "fibonacci"};
    vb_result *r = vb_inspect_office_bytes(file.data, file.len);
    CHECK(vb_result_status(r) == VB_STATUS_OK && vb_result_output_len(r) == 0);
    CHECK(diag_has(r, "SourceOnly"));
    CHECK(vb_result_module_count(r) == 4);
    for (size_t i = 0; i < 4; i++) {
        CHECK(text_is(vb_result_module_name_ptr(r, i), vb_result_module_name_len(r, i), want[i]));
    }
    CHECK(vb_result_module_name_ptr(r, 4) == NULL && vb_result_module_name_len(r, 4) == 0);
    CHECK(vb_result_module_name_ptr(r, SIZE_MAX) == NULL);
    vb_result_free(&r);
}

static void test_office(buffer xlsm, buffer bin) {
    expect_modules(xlsm);
    expect_modules(bin);
    expect_failure(vb_inspect_office_bytes(bin.data, 600), VB_STATUS_INVALID, "Cfb");
    expect_failure(vb_inspect_office_bytes(bytes("plain text"), 10), VB_STATUS_INVALID, "Zip");
}

/* Runs on a 1 MiB stack, the least that the header asks for. */
static void *worker(void *arg) {
    buffer *fib = arg;
    long bad = 0;
    for (int i = 0; i < 50; i++) {
        vb_result *r = vb_run_utf8(NULL, 0, fib->data, fib->len, NULL);
        bad += !output_is(r, "55\n");
        vb_result_free(&r);
    }
    /* Deepest nesting that the parser accepts, and deeper. */
    for (int depth = 100; depth <= 10000; depth *= 10) {
        char *src = malloc((size_t)depth * 2 + 64);
        char *at = src + sprintf(src, "Sub Main()\nDebug.Print ");
        memset(at, '(', (size_t)depth);
        at[depth] = '1';
        memset(at + depth + 1, ')', (size_t)depth);
        strcpy(at + 2 * (size_t)depth + 1, "\nEnd Sub\n");
        vb_result *r = run(src, NULL);
        bad += depth == 100 ? !output_is(r, "1\n") : vb_result_status(r) != VB_STATUS_LIMIT;
        vb_result_free(&r);
        free(src);
    }
    return (void *)bad;
}

static void test_threads(buffer fib) {
    pthread_t threads[8];
    pthread_attr_t attr;
    CHECK(pthread_attr_init(&attr) == 0 && pthread_attr_setstacksize(&attr, 1u << 20) == 0);
    for (int i = 0; i < 8; i++) {
        CHECK(pthread_create(&threads[i], &attr, worker, &fib) == 0);
    }
    for (int i = 0; i < 8; i++) {
        void *bad = NULL;
        CHECK(pthread_join(threads[i], &bad) == 0 && bad == NULL);
    }
    pthread_attr_destroy(&attr);
}

int main(int argc, char **argv) {
    if (argc != 5) {
        fprintf(stderr, "usage: %s hello.bas fibonacci.bas workbook.xlsm vbaProject.bin\n", argv[0]);
        return 2;
    }
    if (vb_abi_version() != VB_ABI_VERSION) {
        fprintf(stderr, "ABI version mismatch\n");
        return 1;
    }
    buffer files[4];
    for (int i = 0; i < 4; i++) {
        files[i] = read_file(argv[i + 1]);
    }
    test_programs(files[0], files[1]);
    test_bad_arguments();
    test_program_failures();
    test_limits();
    test_release();
    test_office(files[2], files[3]);
    test_threads(files[1]);
    for (int i = 0; i < 4; i++) {
        free(files[i].data);
    }
    printf("C consumer: %d checks, %d failed\n", checks, failures);
    return failures != 0;
}
