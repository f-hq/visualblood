# Implementation handoff

## TL;DR

Start with the Blood workspace and make [hello.bas](../tests/examples/hello.bas) print one line through the real compiler and VM.
Keep Microsoft Office measurements separate from predictions.
The first substantial program is [recursive Fibonacci](../tests/examples/fibonacci.bas).

## Starting state

Use `osolmaz/visualblood-private` as the only development repository. The previous repository stays private.
The [public export procedure](PUBLIC_SYNC.md) creates a local preview without sharing the development history.

This handoff starts with a design, examples and [twelve probes](../tests/probes/VbaProbes.bas).
There is no Blood workspace, executable, language implementation or verified Microsoft result yet.
The repository check compares labels and files. It cannot establish whether a macro works.

Read [the plan](PLAN.md) for the sequence. [Engine design](ENGINE.md) defines the compiler and VM boundaries.
[Compatibility testing](TESTING.md) defines evidence. [Host integration](HOSTS.md) defines what may cross the application boundary.

## First assignment

Work in this repository. Implement P00 through P03 in order. Leave one coherent commit per working step.
Start R01 alongside P00. The owner reports Office is activated. A read-only check found 64-bit Word and Excel 16.0.20729.20116 and VBA 7.01.1164. The observed Windows locale was `en-SG`.
Open a separate attended Excel test session for two captures of the reviewed module. Keep the Word rendering configuration and existing documents untouched.
Preserve `en-SG` as its own profile. Do not label it `en-US`. No macro execution has been verified.
If capture is unavailable, continue local work and label predicted results clearly.

1. Check the tree and run the existing checks below. Read the pinned Blood release's package and CLI help before creating files. Record any difference from the proposed commands.
2. Add the smallest workspace that builds a CLI with an in-memory engine test. Keep the filename and CLI parsing out of the engine. Wire the pinned compiler into the same local and CI check.
3. Add a real tokenizer and procedure parser. Assert source ranges. Make an invalid module fail before output. Run the same code on LF and CRLF input.
4. Bind the entry point and compile string literals to bytecode. Verify the program before execution. Send debug output to a test buffer and then to the CLI. Test two modules that differ in text and whitespace so a hard-coded demo cannot pass.
5. Run the commands below on a clean checkout. Save only reviewable source, test inputs and small expected outputs. Report any missing tool by name with the command that failed.

Current checks run from the repository root.

```sh
git status --short --branch
make check
git diff --check
```

Proposed checks once P03 exists follow. Replace the build command here if the pinned CLI requires different syntax.

```sh
blood --version
blood check
blood test
mkdir -p target
blood build cli.main -o target/vb
target/vb check tests/examples/hello.bas
target/vb run tests/examples/hello.bas
```

Require exit 0 and no program output for the check command.
The run command must write exactly `Hello, Visual Blood` and one newline to stdout. Diagnostics go to stderr.
An unknown procedure and a malformed string must each fail with a distinct source location and no program output.
Do not start a JIT, COM server, GUI or document importer in this assignment.

## Speed comparison after P04

Keep compilation and invocation separate in P03 so a benchmark can reuse a verified program.
After P04 run the [speed suite](PERFORMANCE.md) on Linux. Use a matched Windows environment for the comparison with desktop Excel VBA.
Record any missing Windows build or Office access explicitly. No speed measurement has been made yet.

## Handoff record for the next change

Replace the starting state after each milestone. Include the last completed plan item, paths to its tests, the Blood release and build target, the commands actually run and their outcomes.
List missing reference profiles separately from failures. Give the smallest failing example and the next action for each blocker.
If the next assignment changes, update the commands and the stop condition here.
