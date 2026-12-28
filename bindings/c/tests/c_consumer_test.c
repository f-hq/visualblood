/*
 * Standalone C11 consumer of visualblood.h. It uses nothing else from Visual Blood.
 * Usage: c_consumer_test hello.bas fibonacci.bas workbook.xlsm vbaProject.bin VbaProbes.bas rows
 * The last file holds the text that Excel returned for VbaProbes.ProbeReport.
 */
#include "visualblood.h"

#include "portable.h"

#include <stdio.h>
#include <stdlib.h>
#include <string.h>

#ifdef __SANITIZE_ADDRESS__
#define HAS_ASAN 1
#elif defined(__has_feature)
#if __has_feature(address_sanitizer)
#define HAS_ASAN 1
#endif
#endif
#ifdef HAS_ASAN
#include <sanitizer/allocator_interface.h>
#endif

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

static int text_has(const uint8_t *data, size_t len, const char *want) {
    size_t n = strlen(want);
    for (size_t i = 0; data != NULL && i + n <= len; i++) {
        if (memcmp(data + i, want, n) == 0) {
            return 1;
        }
    }
    return 0;
}

static int output_is(const vb_result *r, const char *want) {
    return text_is(vb_result_output_ptr(r), vb_result_output_len(r), want);
}

static int value_is(const vb_result *r, int32_t type, const char *want) {
    return vb_result_value_type(r) == type && text_is(vb_result_value_ptr(r), vb_result_value_len(r), want);
}

static int has_no_value(const vb_result *r) {
    return vb_result_value_type(r) == VB_NO_VALUE && vb_result_value_ptr(r) == NULL && vb_result_value_len(r) == 0;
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
    CHECK(vb_result_output_len(r) == 0 && has_no_value(r));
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
    expect_failure(run("Sub Main()\nOn x GoTo 1, 2\nEnd Sub\n", NULL), VB_STATUS_UNSUPPORTED, "VB2911");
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
    CHECK(has_no_value(NULL));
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
    intptr_t bad = 0;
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

/* ---- Entries ---- */

static vb_result *run_entry(const char *source, const char *entry, const vb_limits *limits) {
    return vb_run_entry(bytes(source), strlen(source), bytes(entry), strlen(entry), limits);
}

static void test_entries(buffer probes, buffer rows) {
    static const char *const names[] = {"VbaProbes.ProbeReport", "probereport"};
    for (size_t i = 0; i < 2; i++) {
        vb_result *r = vb_run_entry(probes.data, probes.len, bytes(names[i]), strlen(names[i]), NULL);
        CHECK(vb_result_status(r) == VB_STATUS_OK && vb_result_output_len(r) == 0);
        CHECK(vb_result_value_type(r) == 8 && vb_result_value_len(r) == rows.len);
        CHECK(vb_result_value_len(r) == rows.len && memcmp(vb_result_value_ptr(r), rows.data, rows.len) == 0);
        vb_result_free(&r);
    }
    size_t lines = 0;
    for (size_t i = 0; i < rows.len; i++) {
        lines += rows.data[i] == '\n';
    }
    CHECK(lines == 12);

    const char *source = "Function N() As Long\nDebug.Print \"text\"\nN = 7\nEnd Function\n"
                         "Function Blank() As String\nEnd Function\nFunction Nil()\nNil = Null\nEnd Function\n"
                         "Sub Main()\nDebug.Print 1\nEnd Sub\nPrivate Sub Hidden()\nEnd Sub\n"
                         "Sub Args(ByVal n As Long)\nEnd Sub\n";
    vb_result *r = run_entry(source, "N", NULL);
    CHECK(output_is(r, "text\n") && value_is(r, 3, "7"));
    vb_result_free(&r);
    r = run_entry(source, "module.Blank", NULL);
    CHECK(value_is(r, 8, ""));
    vb_result_free(&r);
    r = run_entry(source, "Nil", NULL);
    CHECK(value_is(r, 1, "Null"));
    vb_result_free(&r);
    r = vb_run_entry(bytes(source), strlen(source), NULL, 0, NULL);
    CHECK(output_is(r, "1\n") && has_no_value(r));
    vb_result_free(&r);

    char long_name[2049];
    memset(long_name, 'x', sizeof long_name);
    const uint8_t invalid[] = {0xC3, 0x28};
    size_t len = strlen(source);
    expect_failure(run_entry(source, "Hidden", NULL), VB_STATUS_INVALID, "is Private");
    expect_failure(run_entry(source, "Args", NULL), VB_STATUS_INVALID, "has parameters");
    expect_failure(run_entry(source, "Missing", NULL), VB_STATUS_INVALID, "no procedure 'Missing'");
    expect_failure(vb_run_entry(bytes(source), len, NULL, 3, NULL), VB_STATUS_INVALID, "entry pointer is NULL");
    expect_failure(vb_run_entry(bytes(source), len, invalid, 2, NULL), VB_STATUS_INVALID, "entry is not valid UTF-8");
    expect_failure(vb_run_entry(bytes(source), len, bytes(long_name), 2049, NULL), VB_STATUS_LIMIT, "entry length");
    expect_failure(vb_run_entry(bytes(source), len, bytes("N"), SIZE_MAX, NULL), VB_STATUS_INVALID, "overflows");
    expect_failure(vb_run_entry(NULL, 0, bytes("N"), 1, NULL), VB_STATUS_INVALID, "source pointer is NULL");
}

/* ---- Sessions ---- */

static const char COUNTER[] =
    "Private count As Long\nPrivate notes As String\n"
    "Public Function Add(ByVal n As Long) As Long\ncount = count + n\nAdd = count\nEnd Function\n"
    "Public Function Note(ByVal s As String) As String\nnotes = notes & s & \"|\"\nNote = notes\nEnd Function\n"
    "Public Function Same(ByVal s As String) As String\nSame = s\nEnd Function\n"
    "Public Sub Fail(ByVal n As Long)\ncount = count + 1\nDebug.Print 1 \\ n\nEnd Sub\n"
    "Public Sub Spin()\nDo\nLoop\nEnd Sub\n"
    "Public Sub Main()\nDebug.Print count\nEnd Sub\n";

static vb_session *open_session(const char *source, const vb_limits *limits) {
    vb_session *s = NULL;
    vb_result *r = vb_session_open(bytes(source), strlen(source), limits, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && has_no_value(r) && s != NULL);
    vb_result_free(&r);
    return s;
}

static vb_result *call(vb_session *s, const char *entry) {
    return vb_session_call(s, bytes(entry), strlen(entry), NULL, 0);
}

static vb_result *call1(vb_session *s, const char *entry, const char *arg) {
    vb_text text = {bytes(arg), strlen(arg)};
    return vb_session_call(s, bytes(entry), strlen(entry), &text, 1);
}

static void expect_value(vb_result *r, int32_t type, const char *want) {
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(value_is(r, type, want));
    vb_result_free(&r);
}

static void test_session_state(void) {
    vb_session *one = open_session(COUNTER, NULL), *two = open_session(COUNTER, NULL);
    CHECK(one != two);
    expect_value(call1(one, "Add", "5"), 3, "5");
    expect_value(call1(one, "module.add", "7"), 3, "12");
    expect_value(call1(two, "Add", "1"), 3, "1");
    vb_result *kept = call(one, "Main");
    vb_session_close(&two);
    CHECK(two == NULL);

    /* Text of any content arrives whole, and an empty argument needs no pointer. */
    const uint8_t odd[] = "a\"b\r\n\0\xF0\x9F\xA9\xB8";
    vb_text text = {odd, sizeof odd - 1};
    vb_result *r = vb_session_call(one, bytes("Same"), 4, &text, 1);
    CHECK(vb_result_value_len(r) == sizeof odd - 1 && memcmp(vb_result_value_ptr(r), odd, sizeof odd - 1) == 0);
    vb_result_free(&r);
    text = (vb_text){NULL, 0};
    r = vb_session_call(one, bytes("Same"), 4, &text, 1);
    CHECK(value_is(r, 8, ""));
    vb_result_free(&r);
    expect_value(call1(one, "Note", "x"), 8, "x|");
    expect_value(call1(one, "Note", "y"), 8, "x|y|");

    /* A VBA error keeps the session and what the call had done before it. */
    expect_failure(call1(one, "Fail", "0"), VB_STATUS_VBA_ERROR, "[run/");
    expect_value(call1(one, "Add", "0"), 3, "13");
    vb_session_close(&one);
    CHECK(output_is(kept, "12\n") && has_no_value(kept)); /* A result outlives its session. */
    vb_result_free(&kept);
}

static void test_session_stop(void) {
    vb_session *s = open_session(COUNTER, &(vb_limits){.max_instructions = 5000});
    for (int i = 0; i < 2000; i++) { /* The budget is for each call and not for all of them. */
        vb_result *r = call1(s, "Add", "1");
        CHECK(vb_result_status(r) == VB_STATUS_OK);
        vb_result_free(&r);
    }
    expect_failure(call(s, "Spin"), VB_STATUS_LIMIT, "VB5002");
    expect_failure(call1(s, "Add", "1"), VB_STATUS_LIMIT, "VB5005");
    expect_failure(call(s, "Main"), VB_STATUS_LIMIT, "VB5005");
    vb_session_close(&s);
}

static void test_session_arguments(void) {
    vb_session *s = open_session(COUNTER, &(vb_limits){.max_string_bytes = 100000});
    const uint8_t invalid[] = {0xC3, 0x28};
    vb_text many[61] = {0};
    vb_text text = {invalid, 2};
    expect_failure(call(s, "Add"), VB_STATUS_INVALID, "has parameters");
    expect_failure(call1(s, "Add", "many"), VB_STATUS_INVALID, "argument 1 of entry 'Add' does not fit");
    expect_failure(vb_session_call(s, bytes("Add"), 3, many, 2), VB_STATUS_INVALID, "got 2 arguments");
    expect_failure(vb_session_call(s, bytes("Add"), 3, many, 61), VB_STATUS_LIMIT, "argument count 61");
    expect_failure(vb_session_call(s, bytes("Add"), 3, many, SIZE_MAX), VB_STATUS_LIMIT, "argument count");
    expect_failure(vb_session_call(s, bytes("Add"), 3, NULL, 1), VB_STATUS_INVALID, "argument table pointer is NULL");
    expect_failure(vb_session_call(s, bytes("Same"), 4, &text, 1), VB_STATUS_INVALID, "argument 1 is not valid UTF-8");
    text = (vb_text){NULL, 2};
    expect_failure(vb_session_call(s, bytes("Same"), 4, &text, 1), VB_STATUS_INVALID, "argument 1 pointer is NULL");
    text = (vb_text){invalid, UINT64_MAX};
    expect_failure(vb_session_call(s, bytes("Same"), 4, &text, 1), VB_STATUS_INVALID, "overflows");
    text = (vb_text){invalid, 100001}; /* Refused before any read. */
    expect_failure(vb_session_call(s, bytes("Same"), 4, &text, 1), VB_STATUS_LIMIT, "exceeds the limit of 100000");
    expect_failure(vb_session_call(s, invalid, 2, NULL, 0), VB_STATUS_INVALID, "entry is not valid UTF-8");
    expect_failure(vb_session_call(s, NULL, 2, NULL, 0), VB_STATUS_INVALID, "entry pointer is NULL");
    expect_failure(vb_session_call(s, bytes("Add"), SIZE_MAX, NULL, 0), VB_STATUS_INVALID, "overflows");
    /* None of these has changed or ended the session. */
    expect_value(call1(s, "Add", "4"), 3, "4");
    vb_session_close(&s);
}

static void test_session_handles(void) {
    int dummy = 0;
    vb_session *s = (vb_session *)&dummy;
    expect_failure(vb_session_open(bytes("Sub Main()\nx = = 1\nEnd Sub\n"), 27, NULL, &s), VB_STATUS_INVALID, "module:2:5: [parse/VB2001]");
    CHECK(s == NULL);
    s = (vb_session *)&dummy;
    expect_failure(vb_session_open(NULL, 0, NULL, &s), VB_STATUS_INVALID, "source pointer is NULL");
    CHECK(s == NULL);
    expect_failure(vb_session_open(bytes(COUNTER), sizeof COUNTER - 1, NULL, NULL), VB_STATUS_INVALID, "session output pointer is NULL");
    expect_failure(call(NULL, "Main"), VB_STATUS_INVALID, "session is NULL");
    vb_session_close(NULL);
    vb_session_close(&s);

    s = open_session(COUNTER, NULL);
    vb_session *copy = s;
    vb_session_close(&s);
    CHECK(s == NULL);
    vb_session_close(&s);
    expect_failure(call(copy, "Main"), VB_STATUS_INVALID, "session is closed");
    s = open_session(COUNTER, NULL); /* It may take the place of the closed one. */
    vb_session_close(&copy);
    CHECK(copy == NULL);
    expect_value(call1(s, "Add", "2"), 3, "2");
    vb_session_close(&s);
    vb_session *invented = (vb_session *)&dummy;
    expect_failure(call(invented, "Main"), VB_STATUS_INVALID, "never open");
    vb_session_close(&invented);
}

/* ---- Projects ---- */

static vb_module_source module(const char *name, uint32_t kind, const char *src) {
    return (vb_module_source){bytes(name), strlen(name), bytes(src), strlen(src), kind, 0};
}

static const char ACCOUNT_CLS[] =
    "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n"
    "Attribute VB_Name = \"Account\"\r\nAttribute VB_GlobalNameSpace = False\r\n"
    "Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n"
    "Option Explicit\r\nPrivate mBalance As Long\r\nPublic Backup As Account\r\n"
    "Private Sub Class_Initialize()\r\nmBalance = START_BALANCE\r\nLiving = Living + 1\r\nEnd Sub\r\n"
    "Private Sub Class_Terminate()\r\nLiving = Living - 1\r\nEnd Sub\r\n"
    "Public Property Get Balance() As Long\r\nBalance = mBalance\r\nEnd Property\r\n"
    "Public Property Let Balance(ByVal n As Long)\r\nmBalance = n\r\nEnd Property\r\n"
    "Public Property Set Reserve(ByVal other As Account)\r\nSet Backup = other\r\nEnd Property\r\n"
    "Public Sub Deposit(ByVal n As Long)\r\nmBalance = mBalance + n\r\nEnd Sub\r\n";

static const char BANK_BAS[] =
    "Attribute VB_Name = \"Bank\"\nOption Explicit\n"
    "Public Const START_BALANCE As Long = 100\nPublic Living As Long\nPrivate current As Account\n"
    "Public Sub OpenAccount()\nSet current = New Account\nEnd Sub\n"
    "Public Function Deposit(ByVal n As Long) As Long\ncurrent.Deposit n\nDeposit = current.Balance\nEnd Function\n"
    "Public Function Reset(ByVal n As Long) As Long\ncurrent.Balance = n\nReset = current.Balance\nEnd Function\n"
    "Public Sub AddReserve()\nSet current.Reserve = New Account\nEnd Sub\n"
    "Public Function Reserve() As Long\nReserve = current.Backup.Balance\nEnd Function\n"
    "Public Function Alive() As Long\nAlive = Living\nEnd Function\n"
    "Public Sub CloseAccount()\nSet current = Nothing\nEnd Sub\n";

static vb_session *open_bank(void) {
    vb_module_source modules[] = {module("src/Bank.bas", VB_MODULE_STANDARD, BANK_BAS), module("Account.cls", VB_MODULE_CLASS, ACCOUNT_CLS)};
    vb_session *s = NULL;
    vb_result *r = vb_session_open_project(modules, 2, NULL, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    if (s == NULL) {
        fprintf(stderr, "%.*s\n", (int)vb_result_diag_len(r), (const char *)vb_result_diag_ptr(r));
    }
    vb_result_free(&r);
    return s;
}

static void expect_done(vb_result *r) {
    CHECK(vb_result_status(r) == VB_STATUS_OK && has_no_value(r));
    vb_result_free(&r);
}

static void test_project(void) {
    vb_session *s = open_bank();
    expect_failure(call1(s, "Deposit", "1"), VB_STATUS_VBA_ERROR, "Bank.bas:");
    expect_done(call(s, "Bank.OpenAccount"));
    expect_value(call(s, "Alive"), 3, "1");
    expect_value(call1(s, "Deposit", "20"), 3, "120");
    expect_value(call1(s, "Bank.Deposit", "5"), 3, "125");
    expect_value(call1(s, "Reset", "7"), 3, "7");
    expect_done(call(s, "AddReserve"));
    expect_value(call(s, "Reserve"), 3, "100");
    expect_value(call(s, "Alive"), 3, "2");
    expect_done(call(s, "CloseAccount")); /* This ends the reserve too. */
    expect_value(call(s, "Alive"), 3, "0");
    expect_failure(call1(s, "Account.Deposit", "1"), VB_STATUS_INVALID, "names no standard module");
    expect_done(call(s, "OpenAccount"));
    vb_session_close(&s); /* An account is still alive in the program. */
}

static void expect_no_project(const vb_module_source *modules, size_t count, const vb_limits *limits, uint32_t status, const char *diag) {
    int dummy = 0;
    vb_session *s = (vb_session *)&dummy;
    expect_failure(vb_session_open_project(modules, count, limits, &s), status, diag);
    CHECK(s == NULL);
}

static void test_bad_projects(void) {
    vb_module_source m[2] = {module("A.bas", VB_MODULE_STANDARD, "Sub A()\nEnd Sub\n"), module("B.cls", VB_MODULE_CLASS, "x = = 1\n")};
    const uint8_t invalid[] = {0xC3, 0x28};
    expect_no_project(m, 2, NULL, VB_STATUS_INVALID, "B.cls:1:");
    expect_no_project(NULL, 0, NULL, VB_STATUS_INVALID, "VB2133");
    expect_no_project(NULL, 2, NULL, VB_STATUS_INVALID, "module table pointer is NULL");
    expect_no_project(m, 4097, NULL, VB_STATUS_LIMIT, "module count 4097");
    expect_no_project(m, SIZE_MAX, NULL, VB_STATUS_LIMIT, "module count");
    /* The limit holds for both sources together. */
    expect_no_project(m, 2, &(vb_limits){.max_source_bytes = m[0].src_len + 1}, VB_STATUS_LIMIT, "source of module 2");
    m[1].kind = 7;
    expect_no_project(m, 2, NULL, VB_STATUS_INVALID, "module 2 has the unknown kind 7");
    m[1].kind = VB_MODULE_STANDARD;
    m[1].src = NULL;
    expect_no_project(m, 2, NULL, VB_STATUS_INVALID, "source of module 2 pointer is NULL");
    m[1].src = bytes("");
    m[1].src_len = UINT64_MAX;
    expect_no_project(m, 2, NULL, VB_STATUS_INVALID, "overflows");
    m[1].src_len = 0;
    m[1].name = invalid;
    m[1].name_len = 2;
    expect_no_project(m, 2, NULL, VB_STATUS_INVALID, "module name is not valid UTF-8");
    expect_failure(vb_session_open_project(m, 1, NULL, NULL), VB_STATUS_INVALID, "session output pointer is NULL");
}

/* ---- Memory and threads ---- */

/* Bytes on the heap where a sanitizer counts them, else the memory of the process. */
static size_t memory_in_use(void) {
#ifdef HAS_ASAN
    return __sanitizer_get_current_allocated_bytes();
#else
    return process_memory();
#endif
}

static void test_flat_memory(void) {
    vb_session *s = open_bank();
    long bad = 0;
    size_t before = 0;
    for (int i = 0; i < 55000; i++) {
        if (i == 5000) {
            before = memory_in_use();
        }
        vb_result *r = i % 5 == 0   ? call(s, "OpenAccount")
                       : i % 5 == 1 ? call1(s, "Deposit", "3")
                       : i % 5 == 2 ? call(s, "AddReserve")
                       : i % 5 == 3 ? call(s, "Alive")
                                    : call1(s, "Deposit", "not a number");
        bad += vb_result_status(r) != (i % 5 == 4 ? VB_STATUS_INVALID : VB_STATUS_OK);
        vb_result_free(&r);
    }
    size_t after = memory_in_use();
    CHECK(bad == 0 && before > 0);
    CHECK(after <= before + (256u << 10));
    expect_value(call(s, "Alive"), 3, "2");
    vb_session_close(&s);

    for (int i = 0; i < 2200; i++) { /* Sessions themselves leave nothing behind either. */
        if (i == 200) {
            before = memory_in_use();
        }
        s = open_bank();
        expect_done(call(s, "OpenAccount"));
        vb_session_close(&s);
    }
    after = memory_in_use();
    CHECK(after <= before + (256u << 10));
}

typedef struct {
    vb_session *shared;
    int index;
    long own_bad;
    long done;
    long busy;
} session_job;

/* Each thread has a session of its own, and all of them compete for one more. It counts instead of
 * using CHECK, whose counters belong to the main thread. */
static void *session_worker(void *arg) {
    session_job *job = arg;
    vb_session *own = NULL;
    vb_result *r = vb_session_open(bytes(COUNTER), sizeof COUNTER - 1, NULL, &own);
    job->own_bad += vb_result_status(r) != VB_STATUS_OK;
    vb_result_free(&r);
    for (long i = 1; i <= 2000; i++) {
        char step[16], want[32];
        snprintf(step, sizeof step, "%d", job->index);
        snprintf(want, sizeof want, "%ld", i * job->index);
        r = call1(own, "Add", step);
        job->own_bad += !value_is(r, 3, want);
        vb_result_free(&r);
        r = call1(job->shared, "Add", "1");
        if (vb_result_status(r) == VB_STATUS_OK) {
            job->done++;
        } else if (diag_has(r, "in use by another call")) {
            job->busy++;
        }
        vb_result_free(&r);
    }
    vb_session_close(&own);
    return NULL;
}

static void *closer(void *arg) {
    vb_session_close(arg);
    return NULL;
}

static void test_session_threads(void) {
    pthread_t threads[8];
    session_job jobs[8];
    vb_session *shared = open_session(COUNTER, NULL);
    long done = 0, busy = 0;
    for (int i = 0; i < 8; i++) {
        jobs[i] = (session_job){shared, i + 1, 0, 0, 0};
        CHECK(pthread_create(&threads[i], NULL, session_worker, &jobs[i]) == 0);
    }
    for (int i = 0; i < 8; i++) {
        CHECK(pthread_join(threads[i], NULL) == 0 && jobs[i].own_bad == 0);
        done += jobs[i].done;
        busy += jobs[i].busy;
    }
    CHECK(done + busy == 8 * 2000 && done > 0);
    /* Each call that was let in has counted exactly once. */
    char want[32];
    snprintf(want, sizeof want, "%ld", done);
    expect_value(call1(shared, "Add", "0"), 3, want);
    /* A thread that did not open the session may end it. */
    CHECK(pthread_create(&threads[0], NULL, closer, &shared) == 0 && pthread_join(threads[0], NULL) == 0);
    CHECK(shared == NULL);
}

/* ---- Host callbacks ---- */

typedef struct {
    uint64_t session_id;
    uint32_t next_id;
    uint64_t live_mask;
    uint32_t double_releases;
    int closed;
    char text[64];
    int bold[64];
    size_t len;
    int saw_byte;
    int saw_int;
    int saw_long;
    int saw_cur;
    int saw_date;
    int saw_double;
    int saw_bool;
    int saw_null;
    int saw_empty;
    int saw_nothing;
    int saw_str;
    char scratch[64];
} test_c_host;

static int c_name_eq(const uint8_t *p, size_t n, const char *want) {
    return strlen(want) == n && (n == 0 || memcmp(p, want, n) == 0);
}

static uint32_t c_host_get_root(void *user_data, const uint8_t *name, size_t name_len,
                                vb_host_handle *out_handle, vb_host_error *out_error) {
    test_c_host *h = user_data;
    if (c_name_eq(name, name_len, "Doc") || c_name_eq(name, name_len, "doc")) {
        if (h->closed) {
            out_error->kind = VB_HOST_ERR_STALE_HANDLE;
            return VB_HOST_ERR_STALE_HANDLE;
        }
        *out_handle = (vb_host_handle){h->session_id, 1u, 1u};
        h->live_mask |= (1ull << 1);
        return VB_HOST_ERR_OK;
    }
    const char *msg = "denied root";
    out_error->kind = VB_HOST_ERR_DENIED;
    out_error->message = bytes(msg);
    out_error->message_len = strlen(msg);
    return VB_HOST_ERR_DENIED;
}

static uint32_t c_host_invoke(void *user_data, vb_host_handle receiver,
                              const uint8_t *member, size_t member_len,
                              uint32_t kind, const vb_host_value *args, size_t arg_count,
                              vb_host_value *out_value, vb_host_error *out_error) {
    test_c_host *h = user_data;
    if (h->closed || receiver.session_id != h->session_id) {
        out_error->kind = VB_HOST_ERR_STALE_HANDLE;
        return VB_HOST_ERR_STALE_HANDLE;
    }
    if (c_name_eq(member, member_len, "Item") && kind == VB_INVOKE_PROPERTY_GET) {
        uint32_t oid = ++h->next_id;
        *out_value = (vb_host_value){
            .kind = VB_HOST_VAL_OBJECT,
            .obj = (vb_host_handle){h->session_id, oid, 1u},
        };
        if (oid < 64u) {
            h->live_mask |= (1ull << oid);
        }
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(member, member_len, "Echo") && arg_count == 1) {
        switch (args[0].kind) {
        case VB_HOST_VAL_EMPTY: h->saw_empty = 1; break;
        case VB_HOST_VAL_NULL: h->saw_null = 1; break;
        case VB_HOST_VAL_BOOL: h->saw_bool = (args[0].int_val == 1); break;
        case VB_HOST_VAL_BYTE: h->saw_byte = (args[0].int_val == 200); break;
        case VB_HOST_VAL_INT: h->saw_int = (args[0].int_val == -42); break;
        case VB_HOST_VAL_LONG: h->saw_long = (args[0].int_val == 100000); break;
        case VB_HOST_VAL_CURRENCY: h->saw_cur = (args[0].int_val == 123456); break;
        case VB_HOST_VAL_DATE: h->saw_date = (args[0].float_val == 45000.5); break;
        case VB_HOST_VAL_DOUBLE: h->saw_double = (args[0].float_val == 3.25); break;
        case VB_HOST_VAL_STRING:
            h->saw_str = c_name_eq(args[0].str_data, (size_t)args[0].str_len, "hi");
            break;
        case VB_HOST_VAL_NOTHING: h->saw_nothing = 1; break;
        default: break;
        }
        if (args[0].kind == VB_HOST_VAL_STRING) {
            memcpy(h->scratch, args[0].str_data, (size_t)args[0].str_len);
            out_value->kind = VB_HOST_VAL_STRING;
            out_value->str_data = bytes(h->scratch);
            out_value->str_len = args[0].str_len;
        } else {
            *out_value = args[0];
        }
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(member, member_len, "Text")) {
        if (kind == VB_INVOKE_PROPERTY_LET && arg_count == 1 && args[0].kind == VB_HOST_VAL_STRING) {
            size_t n = (size_t)args[0].str_len;
            if (n < sizeof h->text) {
                memcpy(h->text, args[0].str_data, n);
                h->text[n] = '\0';
                h->len = n;
            }
            return VB_HOST_ERR_OK;
        }
        if (kind == VB_INVOKE_PROPERTY_GET) {
            out_value->kind = VB_HOST_VAL_STRING;
            out_value->str_data = bytes(h->text);
            out_value->str_len = h->len;
            return VB_HOST_ERR_OK;
        }
    }
    if (c_name_eq(member, member_len, "Boom")) {
        const char *msg = "Bad range";
        out_error->kind = VB_HOST_ERR_VBA;
        out_error->number = 4608;
        out_error->message = bytes(msg);
        out_error->message_len = strlen(msg);
        return VB_HOST_ERR_VBA;
    }
    if (c_name_eq(member, member_len, "Close") && kind == VB_INVOKE_METHOD) {
        h->closed = 1;
        return VB_HOST_ERR_OK;
    }
    const char *msg = "forbidden";
    out_error->kind = VB_HOST_ERR_DENIED;
    out_error->message = bytes(msg);
    out_error->message_len = strlen(msg);
    return VB_HOST_ERR_DENIED;
}

static void c_host_release(void *user_data, vb_host_handle handle) {
    test_c_host *h = user_data;
    if (handle.session_id == h->session_id && handle.object_id > 0u && handle.object_id < 64u) {
        uint64_t bit = 1ull << handle.object_id;
        if ((h->live_mask & bit) == 0u) {
            h->double_releases++;
        }
        h->live_mask &= ~bit;
    }
}

static void test_host_callbacks(void) {
    const char *root_name = "Doc";
    vb_text roots[1] = {{bytes(root_name), 3}};
    test_c_host state = {.session_id = 42u, .next_id = 1u};
    vb_host host = {
        .session_id = 42u,
        .roots = roots,
        .root_count = 1u,
        .user_data = &state,
        .get_root = c_host_get_root,
        .invoke = c_host_invoke,
        .release_handle = c_host_release,
    };

    /* Bad host arguments fail cleanly. */
    vb_module_source bad_m = module("Main.bas", VB_MODULE_STANDARD, "Sub Main()\nEnd Sub\n");
    vb_session *s = NULL;
    expect_failure(vb_session_open_with_host(&bad_m, 1, NULL, NULL, &s), VB_STATUS_INVALID, "host pointer is NULL");
    CHECK(s == NULL);
    vb_host missing_cb = host;
    missing_cb.invoke = NULL;
    expect_failure(vb_session_open_with_host(&bad_m, 1, NULL, &missing_cb, &s), VB_STATUS_INVALID, "invoke callback is NULL");
    CHECK(s == NULL);

    /* All value types round-trip and VBA error is caught by On Error Resume Next. */
    const char *types_src =
        "Public Sub Main()\n"
        "  Dim b As Byte, i As Integer, l As Long, c As Currency, dt As Date, d As Double\n"
        "  Dim bl As Boolean, vEmpty, vNull, o As Object\n"
        "  b = 200: i = -42: l = 100000: c = CCur(12.3456): dt = 45000.5: d = 3.25: bl = True\n"
        "  vNull = Null: Set o = Nothing\n"
        "  Debug.Print Doc.Echo(vEmpty) = Empty\n"
        "  Debug.Print IsNull(Doc.Echo(vNull))\n"
        "  Debug.Print Doc.Echo(bl) & \"|\" & Doc.Echo(b) & \"|\" & Doc.Echo(i) & \"|\" & Doc.Echo(l)\n"
        "  Debug.Print Doc.Echo(c) & \"|\" & CDbl(Doc.Echo(dt)) & \"|\" & Doc.Echo(d) & \"|\" & Doc.Echo(\"hi\")\n"
        "  Debug.Print Doc.Echo(o) Is Nothing\n"
        "  Doc.Text = \"Done\"\n"
        "  On Error Resume Next\n"
        "  Doc.Boom\n"
        "  Debug.Print Err.Number & \":\" & Err.Description\n"
        "End Sub\n";
    vb_module_source types_m = module("Main.bas", VB_MODULE_STANDARD, types_src);
    vb_result *r = vb_run_with_host(&types_m, 1, bytes("Main"), 4, NULL, &host);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(output_is(r, "True\nTrue\nTrue|200|-42|100000\n12.3456|45000.5|3.25|hi\nTrue\n4608:Bad range\n"));
    vb_result_free(&r);
    CHECK(strcmp(state.text, "Done") == 0);
    CHECK(state.saw_empty && state.saw_null && state.saw_bool && state.saw_byte && state.saw_int);
    CHECK(state.saw_long && state.saw_cur && state.saw_date && state.saw_double && state.saw_str && state.saw_nothing);
    CHECK(state.live_mask == 0u && state.double_releases == 0u);

    /* Instruction limit releases every held handle and denies survive On Error Resume Next. */
    state = (test_c_host){.session_id = 43u, .next_id = 1u};
    host.session_id = 43u;
    const char *spin_src =
        "Public Sub Main()\n"
        "  Dim a As Object, b As Object\n"
        "  Set a = Doc.Item\n"
        "  Set b = Doc.Item\n"
        "  Do\n"
        "  Loop\n"
        "End Sub\n";
    vb_module_source spin_m = module("Main.bas", VB_MODULE_STANDARD, spin_src);
    vb_limits few = {.max_instructions = 5000};
    expect_failure(vb_run_with_host(&spin_m, 1, NULL, 0, &few, &host), VB_STATUS_LIMIT, "VB5002");
    CHECK(state.next_id == 3u && state.live_mask == 0u && state.double_releases == 0u);

    /* Denied host call stops even inside On Error Resume Next and releases handles. */
    state = (test_c_host){.session_id = 44u, .next_id = 1u};
    host.session_id = 44u;
    const char *deny_src =
        "Public Sub Main()\n"
        "  On Error Resume Next\n"
        "  Doc.Secret\n"
        "  Debug.Print \"unreachable\"\n"
        "End Sub\n";
    vb_module_source deny_m = module("Main.bas", VB_MODULE_STANDARD, deny_src);
    expect_failure(vb_run_with_host(&deny_m, 1, NULL, 0, NULL, &host), VB_STATUS_LIMIT, "VB4001");
    CHECK(state.live_mask == 0u && state.double_releases == 0u);

    /* Session keeps host state across calls and releases remaining handles on vb_session_close. */
    state = (test_c_host){.session_id = 45u, .next_id = 1u};
    host.session_id = 45u;
    const char *sess_src =
        "Private held As Object\n"
        "Public Sub Hold()\n"
        "  Set held = Doc.Item\n"
        "End Sub\n"
        "Public Sub Drop()\n"
        "  Set held = Nothing\n"
        "End Sub\n";
    vb_module_source sess_m = module("Main.bas", VB_MODULE_STANDARD, sess_src);
    r = vb_session_open_with_host(&sess_m, 1, NULL, &host, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    expect_done(call(s, "Hold"));
    CHECK(state.live_mask != 0u);
    vb_session_close(&s);
    CHECK(s == NULL && state.live_mask == 0u && state.double_releases == 0u);
}

typedef struct test_word_host {
    uint64_t session_id;
    uint64_t live_mask;
    int saw_save_as;
    int saw_msgbox;
    int saw_named_file;
    int saw_named_format;
} test_word_host;

static uint32_t c_word_get_root(void *user_data, const uint8_t *name, size_t name_len,
                                vb_host_handle *out_handle, vb_host_error *out_error) {
    test_word_host *h = user_data;
    if (c_name_eq(name, name_len, "ActiveDocument")) {
        *out_handle = (vb_host_handle){h->session_id, 1u, 1u};
        h->live_mask |= (1ull << 1);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "VBA")) {
        *out_handle = (vb_host_handle){h->session_id, 2u, 1u};
        h->live_mask |= (1ull << 2);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "ThisWorkbook")) {
        *out_handle = (vb_host_handle){h->session_id, 3u, 1u};
        h->live_mask |= (1ull << 3);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "Sheet1")) {
        *out_handle = (vb_host_handle){h->session_id, 4u, 1u};
        h->live_mask |= (1ull << 4);
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_UNKNOWN_ROOT;
    return VB_HOST_ERR_UNKNOWN_ROOT;
}

static uint32_t c_word_invoke(void *user_data, vb_host_handle receiver,
                              const uint8_t *member, size_t member_len,
                              uint32_t kind, const vb_host_value *args, size_t arg_count,
                              vb_host_value *out_value, vb_host_error *out_error) {
    test_word_host *h = user_data;
    (void)kind;
    if (receiver.object_id == 2u && c_name_eq(member, member_len, "MsgBox") && arg_count >= 1 &&
        args[0].kind == VB_HOST_VAL_STRING && c_name_eq(args[0].str_data, (size_t)args[0].str_len, "hi")) {
        h->saw_msgbox = 1;
        out_value->kind = VB_HOST_VAL_LONG;
        out_value->int_val = 1;
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_DENIED;
    return VB_HOST_ERR_DENIED;
}

static uint32_t c_word_invoke_named(void *user_data, vb_host_handle receiver,
                                    const uint8_t *member, size_t member_len,
                                    uint32_t kind,
                                    const vb_host_value *positional, size_t positional_count,
                                    const vb_host_named_arg *named, size_t named_count,
                                    vb_host_value *out_value, vb_host_error *out_error) {
    test_word_host *h = user_data;
    (void)kind;
    (void)positional;
    if (receiver.object_id == 1u && c_name_eq(member, member_len, "SaveAs2") &&
        positional_count == 0 && named_count == 2) {
        h->saw_save_as = 1;
        for (size_t i = 0; i < named_count; i++) {
            if (c_name_eq(named[i].name, (size_t)named[i].name_len, "FileName") &&
                named[i].value.kind == VB_HOST_VAL_STRING &&
                c_name_eq(named[i].value.str_data, (size_t)named[i].value.str_len, "report.docx")) {
                h->saw_named_file = 1;
            }
            if (c_name_eq(named[i].name, (size_t)named[i].name_len, "FileFormat") &&
                named[i].value.kind == VB_HOST_VAL_LONG && named[i].value.int_val == 12) {
                h->saw_named_format = 1;
            }
        }
        out_value->kind = VB_HOST_VAL_EMPTY;
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_DENIED;
    return VB_HOST_ERR_DENIED;
}

static void c_word_release(void *user_data, vb_host_handle handle) {
    test_word_host *h = user_data;
    if (handle.session_id == h->session_id && handle.object_id > 0u && handle.object_id < 64u) {
        h->live_mask &= ~(1ull << handle.object_id);
    }
}

static void test_host_options_word(void) {
    const char *r0 = "ActiveDocument";
    const char *r1 = "VBA";
    vb_text roots[2] = {{bytes(r0), strlen(r0)}, {bytes(r1), strlen(r1)}};
    test_word_host state = {.session_id = 77u};
    vb_host host = {
        .session_id = 77u,
        .roots = roots,
        .root_count = 2u,
        .user_data = &state,
        .get_root = c_word_get_root,
        .invoke = c_word_invoke,
        .release_handle = c_word_release,
    };
    vb_host_options opts = {
        .typelibs = VB_TYPELIB_WORD,
        .reserved = 0u,
        .invoke_named = c_word_invoke_named,
    };
    const char *src =
        "Option Explicit\n"
        "Public Sub Main()\n"
        "  Dim doc As Word.Document\n"
        "  Dim t As WdReplace\n"
        "  t = WdReplace.wdReplaceAll\n"
        "  ActiveDocument.SaveAs2 FileName:=\"report.docx\", FileFormat:=wdFormatXMLDocument\n"
        "  MsgBox \"hi\"\n"
        "  Debug.Print t\n"
        "End Sub\n";
    vb_module_source mod = module("Main.bas", VB_MODULE_STANDARD, src);
    vb_result *r = vb_run_with_host_options(&mod, 1, bytes("Main"), 4, NULL, &host, &opts);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(output_is(r, "2\n"));
    vb_result_free(&r);
    CHECK(state.saw_save_as && state.saw_named_file && state.saw_named_format && state.saw_msgbox);
    CHECK(state.live_mask == 0u);

    /* Unknown typelib bit is rejected cleanly. */
    vb_host_options bad = {.typelibs = 0x80u, .reserved = 0u, .invoke_named = NULL};
    expect_failure(vb_run_with_host_options(&mod, 1, NULL, 0, NULL, &host, &bad),
                   VB_STATUS_INVALID, "unknown host typelib flag");

    /* NULL invoke_named rejects named host calls cleanly with VB4003. */
    vb_host_options no_named = {.typelibs = VB_TYPELIB_WORD, .reserved = 0u, .invoke_named = NULL};
    expect_failure(vb_run_with_host_options(&mod, 1, NULL, 0, NULL, &host, &no_named),
                   VB_STATUS_UNSUPPORTED, "VB4003");
}

typedef struct test_array_host {
    uint64_t session_id;
    uint64_t live_mask;
    int saw_array_arg;
    int saw_inputbox;
    vb_host_value enum_items[3];
    char input_reply[32];
} test_array_host;

static uint32_t c_arr_get_root(void *user_data, const uint8_t *name, size_t name_len,
                               vb_host_handle *out_handle, vb_host_error *out_error) {
    test_array_host *h = user_data;
    if (c_name_eq(name, name_len, "Items")) {
        *out_handle = (vb_host_handle){h->session_id, 1u, 1u};
        h->live_mask |= (1ull << 1);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "VBA")) {
        *out_handle = (vb_host_handle){h->session_id, 2u, 1u};
        h->live_mask |= (1ull << 2);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "ThisWorkbook")) {
        *out_handle = (vb_host_handle){h->session_id, 3u, 1u};
        h->live_mask |= (1ull << 3);
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(name, name_len, "Sheet1")) {
        *out_handle = (vb_host_handle){h->session_id, 4u, 1u};
        h->live_mask |= (1ull << 4);
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_UNKNOWN_ROOT;
    return VB_HOST_ERR_UNKNOWN_ROOT;
}

static uint32_t c_arr_invoke(void *user_data, vb_host_handle receiver,
                             const uint8_t *member, size_t member_len,
                             uint32_t kind, const vb_host_value *args, size_t arg_count,
                             vb_host_value *out_value, vb_host_error *out_error) {
    test_array_host *h = user_data;
    (void)kind;
    if (receiver.object_id == 1u && c_name_eq(member, member_len, "_NewEnum")) {
        out_value->kind = VB_HOST_VAL_ARRAY;
        out_value->arr_data = h->enum_items;
        out_value->arr_len = 3u;
        return VB_HOST_ERR_OK;
    }
    if (receiver.object_id == 1u && c_name_eq(member, member_len, "Sum") && arg_count == 1 &&
        args[0].kind == VB_HOST_VAL_ARRAY && args[0].arr_len == 3u) {
        int64_t total = 0;
        for (size_t i = 0; i < (size_t)args[0].arr_len; i++) {
            total += args[0].arr_data[i].int_val;
        }
        h->saw_array_arg = (total == 60);
        out_value->kind = VB_HOST_VAL_LONG;
        out_value->int_val = total;
        return VB_HOST_ERR_OK;
    }
    if (receiver.object_id == 2u && c_name_eq(member, member_len, "InputBox") && arg_count >= 1) {
        h->saw_inputbox = 1;
        out_value->kind = VB_HOST_VAL_STRING;
        out_value->str_data = bytes(h->input_reply);
        out_value->str_len = strlen(h->input_reply);
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_DENIED;
    return VB_HOST_ERR_DENIED;
}

static void c_arr_release(void *user_data, vb_host_handle handle) {
    test_array_host *h = user_data;
    if (handle.session_id == h->session_id && handle.object_id > 0u && handle.object_id < 64u) {
        h->live_mask &= ~(1ull << handle.object_id);
    }
}

static void test_host_array_inputbox_and_office(buffer xlsm, buffer bin) {
    /* vb_check_with_options supports Word, Excel, combined flags, and rejects bad bits. */
    const char *word_src = "Option Explicit\nSub M()\nDim d As Word.Document\nDim x As WdSaveFormat\nx = wdFormatXMLDocument\nEnd Sub\n";
    vb_result *r = vb_check_with_options(bytes("w.bas"), 5, bytes(word_src), strlen(word_src), NULL, VB_TYPELIB_WORD);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    vb_result_free(&r);

    const char *excel_src = "Option Explicit\nSub M()\nDim ws As Excel.Worksheet\nDim x As XlDirection\nx = xlUp\nEnd Sub\n";
    r = vb_check_with_options(bytes("e.bas"), 5, bytes(excel_src), strlen(excel_src), NULL, VB_TYPELIB_EXCEL);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    vb_result_free(&r);

    const char *both_src = "Option Explicit\nSub M()\nDim d As Word.Document\nDim ws As Excel.Worksheet\nDebug.Print wdFormatXMLDocument + xlUp\nEnd Sub\n";
    r = vb_check_with_options(bytes("b.bas"), 5, bytes(both_src), strlen(both_src), NULL, VB_TYPELIB_WORD | VB_TYPELIB_EXCEL);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    vb_result_free(&r);

    const char *both_globals_src =
        "Option Explicit\n"
        "Sub M()\n"
        "  Dim d As Word.Document, ws As Excel.Worksheet\n"
        "  Set d = ActiveDocument\n"
        "  Set ws = ActiveSheet\n"
        "End Sub\n";
    r = vb_check_with_options(bytes("bg.bas"), 6, bytes(both_globals_src), strlen(both_globals_src), NULL,
                              VB_TYPELIB_WORD | VB_TYPELIB_EXCEL);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    vb_result_free(&r);

    expect_failure(vb_check_with_options(bytes("x.bas"), 5, bytes(excel_src), strlen(excel_src), NULL, 0x40u),
                   VB_STATUS_INVALID, "unknown host typelib flag");

    /* For Each over HostValue::Array (_NewEnum), Array round-trip, and InputBox via VBA root. */
    const char *r0 = "Items";
    const char *r1 = "VBA";
    const char *r2 = "ThisWorkbook";
    const char *r3 = "Sheet1";
    vb_text roots[4] = {
        {bytes(r0), strlen(r0)},
        {bytes(r1), strlen(r1)},
        {bytes(r2), strlen(r2)},
        {bytes(r3), strlen(r3)},
    };
    test_array_host state = {
        .session_id = 88u,
        .enum_items = {
            {.kind = VB_HOST_VAL_STRING, .str_data = bytes("a"), .str_len = 1u},
            {.kind = VB_HOST_VAL_STRING, .str_data = bytes("b"), .str_len = 1u},
            {.kind = VB_HOST_VAL_STRING, .str_data = bytes("c"), .str_len = 1u},
        },
        .input_reply = "Alice",
    };
    vb_host host = {
        .session_id = 88u,
        .roots = roots,
        .root_count = 4u,
        .user_data = &state,
        .get_root = c_arr_get_root,
        .invoke = c_arr_invoke,
        .release_handle = c_arr_release,
    };
    const char *src =
        "Option Explicit\n"
        "Public Sub Main()\n"
        "  Dim it, s As String, nm As String, a(2) As Long\n"
        "  For Each it In Items\n"
        "    s = s & it\n"
        "  Next\n"
        "  a(0) = 10: a(1) = 20: a(2) = 30\n"
        "  nm = InputBox(\"Name?\")\n"
        "  Debug.Print s & \"|\" & Items.Sum(a) & \"|\" & nm\n"
        "End Sub\n";
    vb_module_source mod = module("Main.bas", VB_MODULE_STANDARD, src);
    r = vb_run_with_host_options(&mod, 1, bytes("Main"), 4, NULL, &host, NULL);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(output_is(r, "abc|60|Alice\n"));
    vb_result_free(&r);
    CHECK(state.saw_array_arg && state.saw_inputbox && state.live_mask == 0u);

    /* vb_run_office_with_host and vb_session_open_office_with_host on workbook.xlsm and vbaProject.bin. */
    r = vb_run_office_with_host(xlsm.data, xlsm.len, bytes("Hello.Main"), 10, NULL, &host, NULL);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(output_is(r, "Hello, Visual Blood\n"));
    vb_result_free(&r);

    vb_session *s = NULL;
    r = vb_session_open_office_with_host(bin.data, bin.len, NULL, &host, NULL, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    r = vb_session_call(s, bytes("Fibonacci.Main"), 14, NULL, 0);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(output_is(r, "55\n"));
    vb_result_free(&r);
    vb_session_close(&s);
    CHECK(s == NULL && state.live_mask == 0u);
}

typedef struct test_safety_host {
    uint64_t session_id;
    uint64_t live_mask;
    uint32_t double_releases;
    int released_count;
    vb_host_value bad_items[3];
} test_safety_host;

static uint32_t c_safety_get_root(void *user_data, const uint8_t *name, size_t name_len,
                                  vb_host_handle *out_handle, vb_host_error *out_error) {
    test_safety_host *h = user_data;
    if (c_name_eq(name, name_len, "Doc")) {
        *out_handle = (vb_host_handle){h->session_id, 1u, 1u};
        h->live_mask |= (1ull << 1);
        return VB_HOST_ERR_OK;
    }
    /* Return DENIED status code with a spoofed VBA error kind; engine must keep DENIED. */
    const char *msg = "spoofed\nline\u202E";
    out_error->kind = VB_HOST_ERR_VBA;
    out_error->number = 4608;
    out_error->message = bytes(msg);
    out_error->message_len = strlen(msg);
    return VB_HOST_ERR_DENIED;
}

static uint32_t c_safety_invoke(void *user_data, vb_host_handle receiver,
                                const uint8_t *member, size_t member_len,
                                uint32_t kind, const vb_host_value *args, size_t arg_count,
                                vb_host_value *out_value, vb_host_error *out_error) {
    test_safety_host *h = user_data;
    (void)receiver;
    (void)kind;
    (void)args;
    (void)arg_count;
    if (c_name_eq(member, member_len, "BadArray")) {
        h->bad_items[0] = (vb_host_value){
            .kind = VB_HOST_VAL_OBJECT,
            .obj = (vb_host_handle){h->session_id, 2u, 1u},
        };
        h->bad_items[1] = (vb_host_value){
            .kind = VB_HOST_VAL_OBJECT,
            .obj = (vb_host_handle){h->session_id, 3u, 1u},
        };
        h->bad_items[2] = (vb_host_value){.kind = 999u};
        h->live_mask |= (1ull << 2) | (1ull << 3);
        out_value->kind = VB_HOST_VAL_ARRAY;
        out_value->arr_data = h->bad_items;
        out_value->arr_len = 3u;
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(member, member_len, "SpoofDeny")) {
        const char *msg = "policy\nblocked\xE2\x80\xAE";
        out_error->kind = VB_HOST_ERR_VBA;
        out_error->number = 13;
        out_error->message = bytes(msg);
        out_error->message_len = strlen(msg);
        return VB_HOST_ERR_DENIED;
    }
    out_error->kind = VB_HOST_ERR_DENIED;
    return VB_HOST_ERR_DENIED;
}

static void c_safety_release(void *user_data, vb_host_handle handle) {
    test_safety_host *h = user_data;
    if (handle.session_id == h->session_id && handle.object_id > 0u && handle.object_id < 64u) {
        uint64_t bit = 1ull << handle.object_id;
        if ((h->live_mask & bit) == 0u) {
            h->double_releases++;
        }
        h->live_mask &= ~bit;
        h->released_count++;
    }
}

static void test_host_safety_regressions(void) {
    const char *r0 = "Doc";
    vb_text roots[1] = {{bytes(r0), 3u}};
    test_safety_host state = {.session_id = 91u};
    vb_host host = {
        .session_id = 91u,
        .roots = roots,
        .root_count = 1u,
        .user_data = &state,
        .get_root = c_safety_get_root,
        .invoke = c_safety_invoke,
        .release_handle = c_safety_release,
    };

    /* Spoofed out_error->kind = VB_HOST_ERR_VBA must not bypass DENIED status code. */
    const char *spoof_src =
        "Public Sub Main()\n"
        "  On Error Resume Next\n"
        "  Doc.SpoofDeny\n"
        "  Debug.Print \"escaped\"\n"
        "End Sub\n";
    vb_module_source spoof_m = module("Main.bas", VB_MODULE_STANDARD, spoof_src);
    expect_failure(vb_run_with_host(&spoof_m, 1, NULL, 0, NULL, &host), VB_STATUS_LIMIT, "VB4001");
    CHECK(state.live_mask == 0u && state.double_releases == 0u);

    /* Control and bidi chars inside host error messages are sanitized. */
    vb_result *rs = vb_run_with_host(&spoof_m, 1, NULL, 0, NULL, &host);
    CHECK(vb_result_status(rs) == VB_STATUS_LIMIT);
    CHECK(diag_has(rs, "<U+000A>") && diag_has(rs, "<U+202E>"));
    vb_result_free(&rs);

    /* Partial bad host array reply releases handles decoded from earlier elements. */
    state = (test_safety_host){.session_id = 92u};
    host.session_id = 92u;
    const char *arr_src =
        "Public Sub Main()\n"
        "  Dim v\n"
        "  On Error Resume Next\n"
        "  v = Doc.BadArray\n"
        "  Debug.Print Err.Number\n"
        "End Sub\n";
    vb_module_source arr_m = module("Main.bas", VB_MODULE_STANDARD, arr_src);
    vb_result *ra = vb_run_with_host(&arr_m, 1, NULL, 0, NULL, &host);
    CHECK(vb_result_status(ra) == VB_STATUS_UNSUPPORTED);
    CHECK(diag_has(ra, "VB4003"));
    vb_result_free(&ra);
    CHECK(state.live_mask == 0u && state.double_releases == 0u && state.released_count == 3);
}

typedef struct test_a16_host {
    uint64_t session_id;
    uint64_t live_mask;
    int saw_missing;
    int ping_count;
    vb_session *cancel_target;
    int cancel_after;
} test_a16_host;

static uint32_t c_a16_get_root(void *user_data, const uint8_t *name, size_t name_len,
                               vb_host_handle *out_handle, vb_host_error *out_error) {
    test_a16_host *h = user_data;
    if (c_name_eq(name, name_len, "Doc")) {
        *out_handle = (vb_host_handle){h->session_id, 1u, 1u};
        h->live_mask |= (1ull << 1);
        return VB_HOST_ERR_OK;
    }
    out_error->kind = VB_HOST_ERR_UNKNOWN_ROOT;
    return VB_HOST_ERR_UNKNOWN_ROOT;
}

static uint32_t c_a16_invoke(void *user_data, vb_host_handle receiver,
                             const uint8_t *member, size_t member_len,
                             uint32_t kind, const vb_host_value *args, size_t arg_count,
                             vb_host_value *out_value, vb_host_error *out_error) {
    test_a16_host *h = user_data;
    (void)receiver;
    (void)kind;
    if (c_name_eq(member, member_len, "Opt") && arg_count == 3) {
        if ((args[0].kind == VB_HOST_VAL_INT || args[0].kind == VB_HOST_VAL_LONG) && args[0].int_val == 1 &&
            args[1].kind == VB_HOST_VAL_MISSING &&
            (args[2].kind == VB_HOST_VAL_INT || args[2].kind == VB_HOST_VAL_LONG) && args[2].int_val == 3) {
            h->saw_missing = 1;
            out_value->kind = VB_HOST_VAL_MISSING;
            return VB_HOST_ERR_OK;
        }
        out_error->kind = VB_HOST_ERR_INVALID_ARGS;
        return VB_HOST_ERR_INVALID_ARGS;
    }
    if (c_name_eq(member, member_len, "Ping")) {
        h->ping_count++;
        if (h->cancel_target != NULL && h->ping_count == h->cancel_after) {
            vb_session_cancel(h->cancel_target);
        }
        out_value->kind = VB_HOST_VAL_LONG;
        out_value->int_val = h->ping_count;
        return VB_HOST_ERR_OK;
    }
    if (c_name_eq(member, member_len, "CustomErr")) {
        const char *msg = "Custom Word failure";
        out_error->kind = VB_HOST_ERR_VBA;
        out_error->number = 4608;
        out_error->message = bytes(msg);
        out_error->message_len = strlen(msg);
        return VB_HOST_ERR_VBA;
    }
    out_error->kind = VB_HOST_ERR_DENIED;
    return VB_HOST_ERR_DENIED;
}

static void c_a16_release(void *user_data, vb_host_handle handle) {
    test_a16_host *h = user_data;
    if (handle.session_id == h->session_id && handle.object_id > 0u && handle.object_id < 64u) {
        h->live_mask &= ~(1ull << handle.object_id);
    }
}

static void test_alpha_abi_features(void) {
    /* vb_limits.struct_size validation. */
    vb_limits bad_size = {.struct_size = 123u};
    expect_failure(run("Sub Main()\nEnd Sub\n", &bad_size), VB_STATUS_INVALID, "struct_size");
    vb_limits ok_size = {.struct_size = sizeof(vb_limits), .max_instructions = 10000u};
    vb_result *r = run("Sub Main()\nDebug.Print 7\nEnd Sub\n", &ok_size);
    CHECK(vb_result_status(r) == VB_STATUS_OK && output_is(r, "7\n"));
    CHECK(vb_result_error_code_ptr(r) == NULL && vb_result_error_code_len(r) == 0);
    CHECK(vb_result_error_line(r) == 0u && vb_result_vba_error_number(r) == 0);
    vb_result_free(&r);

    /* Structured error fields on NULL, parse error, and VBA runtime error. */
    CHECK(vb_result_error_code_ptr(NULL) == NULL && vb_result_error_code_len(NULL) == 0);
    CHECK(vb_result_error_line(NULL) == 0u && vb_result_vba_error_number(NULL) == 0);
    r = run("Sub Main()\nDim x As Long\nx = = 1\nEnd Sub\n", NULL);
    CHECK(vb_result_status(r) == VB_STATUS_INVALID);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB2001"));
    CHECK(vb_result_error_line(r) == 3u && vb_result_vba_error_number(r) == 0);
    vb_result_free(&r);

    r = run("Sub Main()\nDebug.Print 2147483647 + 1\nEnd Sub\n", NULL);
    CHECK(vb_result_status(r) == VB_STATUS_VBA_ERROR);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB4006"));
    CHECK(vb_result_error_line(r) == 2u && vb_result_vba_error_number(r) == 6);
    vb_result_free(&r);

    /* HostValue::Missing round-trip, custom VBA error number 4608, and max_host_requests. */
    const char *r0 = "Doc";
    vb_text roots[1] = {{bytes(r0), 3u}};
    test_a16_host state = {.session_id = 120u};
    vb_host host = {
        .session_id = 120u,
        .roots = roots,
        .root_count = 1u,
        .user_data = &state,
        .get_root = c_a16_get_root,
        .invoke = c_a16_invoke,
        .release_handle = c_a16_release,
    };
    const char *missing_src =
        "Public Sub Main()\n"
        "  Dim v\n"
        "  v = Doc.Opt(1, , 3)\n"
        "  Debug.Print IsMissing(v)\n"
        "End Sub\n";
    vb_module_source missing_m = module("Main.bas", VB_MODULE_STANDARD, missing_src);
    r = vb_run_with_host(&missing_m, 1, NULL, 0, NULL, &host);
    CHECK(vb_result_status(r) == VB_STATUS_OK && output_is(r, "True\n") && state.saw_missing);
    vb_result_free(&r);
    CHECK(state.live_mask == 0u);

    const char *custom_err_src = "Public Sub Main()\n  Doc.CustomErr\nEnd Sub\n";
    vb_module_source custom_m = module("Main.bas", VB_MODULE_STANDARD, custom_err_src);
    r = vb_run_with_host(&custom_m, 1, NULL, 0, NULL, &host);
    CHECK(vb_result_status(r) == VB_STATUS_VBA_ERROR);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB4999"));
    CHECK(vb_result_vba_error_number(r) == 4608);
    vb_result_free(&r);
    CHECK(state.live_mask == 0u);

    const char *loop_host_src =
        "Public Sub Main()\n"
        "  Dim i As Long, d As Object\n"
        "  Set d = Doc\n"
        "  For i = 1 To 1100\n"
        "    d.Ping\n"
        "  Next\n"
        "End Sub\n";
    vb_module_source loop_m = module("Main.bas", VB_MODULE_STANDARD, loop_host_src);
    state = (test_a16_host){.session_id = 121u};
    host.session_id = 121u;
    vb_limits small_host_lim = {.struct_size = sizeof(vb_limits), .max_host_requests = 5u};
    r = vb_run_with_host(&loop_m, 1, NULL, 0, &small_host_lim, &host);
    CHECK(vb_result_status(r) == VB_STATUS_LIMIT);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB5006"));
    vb_result_free(&r);
    CHECK(state.live_mask == 0u);

    state = (test_a16_host){.session_id = 122u};
    host.session_id = 122u;
    vb_limits big_host_lim = {.struct_size = sizeof(vb_limits), .max_host_requests = 1200u};
    r = vb_run_with_host(&loop_m, 1, NULL, 0, &big_host_lim, &host);
    CHECK(vb_result_status(r) == VB_STATUS_OK && state.ping_count == 1100);
    vb_result_free(&r);
    CHECK(state.live_mask == 0u);

    /* Cooperative cancellation (NULL-safe, pre-call, and mid-host-loop). */
    vb_session_cancel(NULL);
    state = (test_a16_host){.session_id = 123u};
    host.session_id = 123u;
    vb_session *s = NULL;
    r = vb_session_open_with_host(&loop_m, 1, &big_host_lim, &host, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    vb_session_cancel(s);
    r = vb_session_call(s, bytes("Main"), 4, NULL, 0);
    CHECK(vb_result_status(r) == VB_STATUS_LIMIT);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB5004"));
    vb_result_free(&r);
    state.cancel_target = s;
    state.cancel_after = 3;
    r = vb_session_call(s, bytes("Main"), 4, NULL, 0);
    CHECK(vb_result_status(r) == VB_STATUS_LIMIT);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB5004"));
    CHECK(state.ping_count == 3);
    vb_result_free(&r);
    /* A cancelled mid-run session is terminated: later calls fail cleanly with VB5005. */
    state.cancel_target = NULL;
    r = vb_session_call(s, bytes("Main"), 4, NULL, 0);
    CHECK(vb_result_status(r) == VB_STATUS_LIMIT);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB5005"));
    CHECK(state.ping_count == 3);
    vb_result_free(&r);
    vb_session_close(&s);
    CHECK(s == NULL && state.live_mask == 0u);

    /* Derived ProgramInfo JSON from standalone check and live session. */
    const char *info_src =
        "Public Sub Greet()\n"
        "  Debug.Print Now\n"
        "End Sub\n";
    r = vb_program_info_utf8(bytes("info.bas"), 8u, bytes(info_src), strlen(info_src), NULL, VB_TYPELIB_NONE);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(text_has(vb_result_output_ptr(r), vb_result_output_len(r), "\"kind\":\"Clock\""));
    CHECK(text_has(vb_result_output_ptr(r), vb_result_output_len(r), "\"name\":\"Greet\""));
    vb_result_free(&r);

    r = vb_session_open(bytes(info_src), strlen(info_src), NULL, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    r = vb_session_program_info(s);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(text_has(vb_result_output_ptr(r), vb_result_output_len(r), "\"kind\":\"Clock\""));
    vb_result_free(&r);

    /* NULL/out-of-range safety for event query/output accessors. */
    vb_host_handle dummy_h = {0u, 0u, 0u};
    vb_host_value out_arg = {0};
    CHECK(vb_session_has_listener(NULL, dummy_h, bytes("Open"), 4u) == 0);
    CHECK(vb_session_has_listener(s, dummy_h, bytes("Open"), 4u) == 0);
    CHECK(vb_result_arg_count(NULL) == 0u);
    CHECK(vb_result_arg(NULL, 0u, &out_arg) == 0);
    r = vb_session_raise_event(s, dummy_h, bytes("Open"), 4u, NULL, 0u);
    CHECK(vb_result_status(r) == VB_STATUS_OK && vb_result_arg_count(r) == 0u);
    CHECK(vb_result_arg(r, 0u, &out_arg) == 0);
    vb_result_free(&r);
    vb_session_close(&s);
}

static void *cancel_pure_loop_worker(void *arg) {
    vb_session *s = (vb_session *)arg;
    /* Busy-spin briefly so vb_session_call enters the pure VBA loop, then cancel. */
    struct timespec ts = {0, 15000000L}; /* 15 ms */
    nanosleep(&ts, NULL);
    vb_session_cancel(s);
    return NULL;
}

static void test_audit_d965dfe_c_regressions(void) {
    /* 1. C ABI pure-loop cooperative cancellation via background thread (Opus P1-4). */
    const char *spin_src =
        "Sub Spin()\n"
        "  Dim i As Long\n"
        "  For i = 1 To 100000000\n"
        "    If i = 99999999 Then Debug.Print i\n"
        "  Next i\n"
        "End Sub\n";
    vb_limits big = {.struct_size = sizeof(vb_limits), .max_instructions = 500000000u};
    vb_session *s = NULL;
    vb_result *r = vb_session_open(bytes(spin_src), strlen(spin_src), &big, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    pthread_t tid;
    CHECK(pthread_create(&tid, NULL, cancel_pure_loop_worker, s) == 0);
    r = vb_session_call(s, bytes("Spin"), 4u, NULL, 0u);
    CHECK(pthread_join(tid, NULL) == 0);
    CHECK(vb_result_status(r) == VB_STATUS_LIMIT);
    CHECK(text_is(vb_result_error_code_ptr(r), vb_result_error_code_len(r), "VB5004"));
    vb_result_free(&r);
    vb_session_close(&s);

    /* 2. ByRef event args and host calls support lossless bidirectional CVErr and Array2D (Opus Refactor #2). */
    const char *ev_cls =
        "Option Explicit\n"
        "Public WithEvents App As Word.Application\n"
        "Private Sub App_ErrOut(ByRef v As Variant)\n"
        "  If IsError(v) Then Debug.Print \"in-err=\" & CStr(v)\n"
        "  v = CVErr(2042)\n"
        "End Sub\n"
        "Private Sub App_MatOut(ByRef v As Variant)\n"
        "  Debug.Print LBound(v, 1) & \":\" & UBound(v, 1) & \",\" & LBound(v, 2) & \":\" & UBound(v, 2) & \"=\" & v(2, -1)\n"
        "  Dim m(1 To 2, 1 To 2) As Long\n"
        "  m(1, 1) = 7\n"
        "  m(2, 2) = 99\n"
        "  v = m\n"
        "End Sub\n";
    const char *ev_mod =
        "Option Explicit\n"
        "Private w As Listener\n"
        "Public Sub Init()\n"
        "  Set w = New Listener\n"
        "  Set w.App = Doc\n"
        "End Sub\n";
    vb_module_source mods[2] = {
        module("Listener.cls", VB_MODULE_CLASS, ev_cls),
        module("Main.bas", VB_MODULE_STANDARD, ev_mod),
    };
    test_a16_host st = {.session_id = 321u};
    vb_text roots[1] = {{bytes("Doc"), 3u}};
    vb_host host = {
        .session_id = 321u,
        .roots = roots,
        .root_count = 1u,
        .user_data = &st,
        .get_root = c_a16_get_root,
        .invoke = c_a16_invoke,
        .release_handle = c_a16_release,
    };
    vb_host_options opts = {.typelibs = VB_TYPELIB_WORD};
    r = vb_session_open_with_host_options(mods, 2u, NULL, &host, &opts, &s);
    CHECK(vb_result_status(r) == VB_STATUS_OK && s != NULL);
    vb_result_free(&r);
    r = vb_session_call(s, bytes("Init"), 4u, NULL, 0u);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    vb_result_free(&r);
    vb_host_handle doc_h = {.session_id = 321u, .object_id = 1u, .generation = 1u};
    vb_host_value err_in = {.kind = VB_HOST_VAL_ERROR, .int_val = 2007};
    r = vb_session_raise_event(s, doc_h, bytes("ErrOut"), 6u, &err_in, 1u);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(text_is(vb_result_output_ptr(r), vb_result_output_len(r), "in-err=Error 2007\n"));
    CHECK(vb_result_arg_count(r) == 1u);
    vb_host_value out_v = {0};
    CHECK(vb_result_arg(r, 0u, &out_v) == 1);
    CHECK(out_v.kind == VB_HOST_VAL_ERROR && out_v.int_val == 2042);
    vb_result_free(&r);

    vb_host_value mat_items[4] = {
        {.kind = VB_HOST_VAL_LONG, .int_val = 42},
        {.kind = VB_HOST_VAL_LONG, .int_val = 43},
        {.kind = VB_HOST_VAL_LONG, .int_val = 44},
        {.kind = VB_HOST_VAL_LONG, .int_val = 45},
    };
    vb_host_value mat_in = {
        .kind = VB_HOST_VAL_ARRAY2D,
        .arr_data = mat_items,
        .arr_len = 4u,
        .arr_rows = 2u,
        .arr_cols = 2u,
        .arr_lower_row = 2,
        .arr_lower_col = -1,
    };
    r = vb_session_raise_event(s, doc_h, bytes("MatOut"), 6u, &mat_in, 1u);
    CHECK(vb_result_status(r) == VB_STATUS_OK);
    CHECK(text_is(vb_result_output_ptr(r), vb_result_output_len(r), "2:3,-1:0=42\n"));
    CHECK(vb_result_arg_count(r) == 1u);
    out_v = (vb_host_value){0};
    CHECK(vb_result_arg(r, 0u, &out_v) == 1);
    CHECK(out_v.kind == VB_HOST_VAL_ARRAY2D);
    CHECK(out_v.arr_rows == 2u && out_v.arr_cols == 2u);
    CHECK(out_v.arr_lower_row == 1 && out_v.arr_lower_col == 1);
    CHECK(out_v.arr_len == 4u && out_v.arr_data != NULL);
    CHECK(out_v.arr_data[0].kind == VB_HOST_VAL_LONG && out_v.arr_data[0].int_val == 7);
    CHECK(out_v.arr_data[3].kind == VB_HOST_VAL_LONG && out_v.arr_data[3].int_val == 99);
    vb_result_free(&r);
    vb_session_close(&s);
    CHECK(st.live_mask == 0u);
}

int main(int argc, char **argv) {
    if (argc != 7) {
        fprintf(stderr, "usage: %s hello.bas fibonacci.bas workbook.xlsm vbaProject.bin VbaProbes.bas rows\n", argv[0]);
        return 2;
    }
    if (vb_abi_version() != VB_ABI_VERSION) {
        fprintf(stderr, "ABI version mismatch\n");
        return 1;
    }
    buffer files[6];
    for (int i = 0; i < 6; i++) {
        files[i] = read_file(argv[i + 1]);
    }
    test_programs(files[0], files[1]);
    test_bad_arguments();
    test_program_failures();
    test_limits();
    test_release();
    test_office(files[2], files[3]);
    test_threads(files[1]);
    test_entries(files[4], files[5]);
    test_session_state();
    test_session_stop();
    test_session_arguments();
    test_session_handles();
    test_project();
    test_bad_projects();
    test_flat_memory();
    test_session_threads();
    test_host_callbacks();
    test_host_options_word();
    test_host_array_inputbox_and_office(files[2], files[3]);
    test_host_safety_regressions();
    test_alpha_abi_features();
    test_audit_d965dfe_c_regressions();
    for (int i = 0; i < 6; i++) {
        free(files[i].data);
    }
    printf("C consumer: %d checks, %d failed\n", checks, failures);
    return failures != 0;
}
