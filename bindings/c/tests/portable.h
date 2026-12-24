/*
 * What c_consumer_test.c needs from the system: threads, and the memory of the process.
 * Windows has no POSIX threads, so this gives it the few functions that the test calls.
 */
#ifndef PORTABLE_H
#define PORTABLE_H

#include <stddef.h>
#include <stdio.h>
#include <stdlib.h>

#ifdef _WIN32

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
/* After windows.h. */
#include <psapi.h>

typedef struct {
    size_t stack;
} pthread_attr_t;

typedef struct {
    void *(*start)(void *);
    void *arg;
    void *result;
} thread_job;

typedef struct {
    HANDLE handle;
    thread_job *job;
} pthread_t;

static DWORD WINAPI thread_start(LPVOID arg) {
    thread_job *job = arg;
    job->result = job->start(job->arg);
    return 0;
}

static inline int pthread_attr_init(pthread_attr_t *attr) {
    attr->stack = 0;
    return 0;
}

static inline int pthread_attr_setstacksize(pthread_attr_t *attr, size_t stack) {
    attr->stack = stack;
    return 0;
}

static inline int pthread_attr_destroy(pthread_attr_t *attr) {
    attr->stack = 0;
    return 0;
}

static inline int pthread_create(pthread_t *thread, const pthread_attr_t *attr, void *(*start)(void *), void *arg) {
    thread->job = malloc(sizeof *thread->job);
    if (thread->job == NULL) {
        return 1;
    }
    *thread->job = (thread_job){start, arg, NULL};
    /* The flag makes the size the whole stack, and not only its first part. */
    thread->handle = CreateThread(NULL, attr != NULL ? attr->stack : 0, thread_start, thread->job,
                                  STACK_SIZE_PARAM_IS_A_RESERVATION, NULL);
    return thread->handle == NULL;
}

static inline int pthread_join(pthread_t thread, void **result) {
    if (WaitForSingleObject(thread.handle, INFINITE) != WAIT_OBJECT_0) {
        return 1;
    }
    if (result != NULL) {
        *result = thread.job->result;
    }
    CloseHandle(thread.handle);
    free(thread.job);
    return 0;
}

/* Memory that belongs to this process alone, or 0 if the system does not tell. */
static inline size_t process_memory(void) {
    PROCESS_MEMORY_COUNTERS_EX now = {.cb = sizeof now};
    return GetProcessMemoryInfo(GetCurrentProcess(), (PROCESS_MEMORY_COUNTERS *)&now, sizeof now) ? now.PrivateUsage : 0;
}

#else

#include <pthread.h>
#include <unistd.h>

/* Resident memory, or 0 if the system does not tell. */
static inline size_t process_memory(void) {
    unsigned long total = 0, resident = 0;
    FILE *f = fopen("/proc/self/statm", "r");
    if (f == NULL || fscanf(f, "%lu %lu", &total, &resident) != 2) {
        resident = 0;
    }
    if (f != NULL) {
        fclose(f);
    }
    return (size_t)resident * (size_t)sysconf(_SC_PAGESIZE);
}

#endif

#endif
