/*
 * Runs the programs of a plan through visualblood.h, for tools/diff/check_portable_parity.py.
 * Usage: parity_runner PLAN
 *
 * The plan has one line for each program: its name, its entry, its instruction limit, and the kind
 * ("standard" or "class") and the path of each module, with a tab in between. For each program the
 * runner prints the name, the status, and in hexadecimal what `vb run` would write to standard
 * output and to standard error.
 */
#include "visualblood.h"

#include <stdio.h>
#include <stdlib.h>
#include <string.h>

#define MAX_MODULES 64

static void fail(const char *what, const char *detail) {
    fprintf(stderr, "parity_runner: %s: %s\n", what, detail);
    exit(2);
}

static uint8_t *read_file(const char *path, size_t *len) {
    FILE *f = fopen(path, "rb");
    if (f == NULL || fseek(f, 0, SEEK_END) != 0) {
        fail("cannot read", path);
    }
    long size = ftell(f);
    uint8_t *data = size < 0 ? NULL : malloc((size_t)size + 1);
    if (data == NULL || fseek(f, 0, SEEK_SET) != 0 || fread(data, 1, (size_t)size, f) != (size_t)size) {
        fail("cannot read", path);
    }
    fclose(f);
    *len = (size_t)size;
    return data;
}

/* Cuts the next field off a line. */
static char *next_field(char **line) {
    char *field = *line;
    if (field == NULL) {
        return NULL;
    }
    char *tab = strchr(field, '\t');
    *line = tab == NULL ? NULL : tab + 1;
    if (tab != NULL) {
        *tab = '\0';
    }
    return field;
}

static void print_hex(const uint8_t *data, size_t len) {
    for (size_t i = 0; i < len; i++) {
        printf("%02x", data[i]);
    }
}

/* The program text, and then the value with a line end unless it has one. */
static void report(const char *name, vb_result *r) {
    printf("%s\t%u\t", name, vb_result_status(r));
    print_hex(vb_result_output_ptr(r), vb_result_output_len(r));
    if (vb_result_value_type(r) != VB_NO_VALUE) {
        const uint8_t *value = vb_result_value_ptr(r);
        size_t len = vb_result_value_len(r);
        print_hex(value, len);
        if (len == 0 || value[len - 1] != '\n') {
            print_hex((const uint8_t *)"\n", 1);
        }
    }
    printf("\t");
    print_hex(vb_result_diag_ptr(r), vb_result_diag_len(r));
    printf("\n");
    vb_result_free(&r);
}

static void run_line(char *line) {
    const char *name = next_field(&line), *entry = next_field(&line), *limit = next_field(&line);
    if (line == NULL) {
        fail("bad plan line", name);
    }
    vb_module_source modules[MAX_MODULES] = {0};
    size_t count = 0;
    while (line != NULL) {
        const char *kind = next_field(&line), *path = next_field(&line);
        if (path == NULL || count == MAX_MODULES) {
            fail("bad plan line", name);
        }
        size_t len = 0;
        modules[count].src = read_file(path, &len);
        modules[count].src_len = len;
        modules[count].name = (const uint8_t *)path;
        modules[count].name_len = strlen(path);
        modules[count].kind = strcmp(kind, "class") == 0 ? VB_MODULE_CLASS : VB_MODULE_STANDARD;
        count++;
    }
    vb_limits limits = {.max_instructions = strtoull(limit, NULL, 10)};
    vb_session *session = NULL;
    vb_result *r = vb_session_open_project(modules, count, &limits, &session);
    if (vb_result_status(r) == VB_STATUS_OK) {
        vb_result_free(&r);
        r = vb_session_call(session, (const uint8_t *)entry, strlen(entry), NULL, 0);
    }
    report(name, r);
    vb_session_close(&session);
    for (size_t i = 0; i < count; i++) {
        free((void *)modules[i].src);
    }
}

int main(int argc, char **argv) {
    if (argc != 2 || vb_abi_version() != VB_ABI_VERSION) {
        fail("usage", "parity_runner PLAN, with a library of the same ABI version");
    }
    size_t len = 0;
    char *plan = (char *)read_file(argv[1], &len);
    plan[len] = '\0';
    for (char *line = plan; *line != '\0';) {
        char *end = strchr(line, '\n');
        if (end == NULL) {
            fail("bad plan", "no line end");
        }
        *end = '\0';
        run_line(line);
        line = end + 1;
    }
    free(plan);
    return 0;
}
