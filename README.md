<p align="center">
  <img src="assets/visual-blood-logo.svg" alt="Visual Blood" width="596">
</p>

# Visual Blood

Visual Blood is an independent interpreter and native compiler for classic Visual Basic, written in [Blood](https://blood-lang.org/).
It runs VBA and VBScript from the command line, and reads VB6 `.vbp` projects as well as `.xlsm` and `.docm` macros without Microsoft Office.
With `vb build`, it also compiles Visual Basic into standalone native executables.

Try the live browser desktop (one zero-import WebAssembly module) at **[vb.f-office.org](https://vb.f-office.org)**.

## Build from source

Install [Blood](https://blood-lang.org/) `0.0.23` and `clang`.
Then fetch the pinned packages and build `vb`:

```sh
blood pkg fetch
blood build cli.main --opt 3 --lto thin -o target/vb
```

## Run programs

Run `.bas`, `.cls`, `.vbp`, `.vbs`, `.xlsm`, or `.docm` inputs directly with `vb`:

```sh
target/vb check tests/examples/hello.bas
target/vb run tests/examples/hello.bas
target/vb run tests/examples/fibonacci.bas
target/vb run bench/cases/vbgrep/vbgrep.bas --entry VbGrep.CountMatches --arg-file path/to/file.log --arg ERROR
target/vb inspect path/to/workbook.xlsm
target/vb check --host word path/to/document.docm
target/vb check --host excel path/to/workbook.xlsm
target/vb run path/to/workbook.xlsm --entry Module1.Main
target/vb run path/to/project.vbp
target/vb run path/to/script.vbs
```

Every program runs inside a capability-free engine (`caps: []`) with finite instruction and memory budgets (`--max-instructions` and `--max-storage-bytes`).
Host operations such as `Shell` and `Declare` calls stop with an explicit policy error.

## Compile to native executables

`vb build` lowers verified Visual Basic procedures into Blood functions and invokes `blood build --opt 3 --lto thin`.
The resulting standalone executable runs native machine code with no bytecode VM linked in:

```sh
target/vb build tests/examples/fibonacci.bas -o target/fib
./target/fib

target/vb build bench/cases/vbgrep/vbgrep.bas --entry VbGrep.CountMatches -o target/vbgrep
./target/vbgrep --arg-file path/to/file.log --arg ERROR
```

Pass `--emit-blood` to inspect the generated Blood source.

## Browser desktop and native app

`apps/vb98` is a retro desktop written in Blood that runs `.bas` games and utilities (including a 3D dungeon raycaster and `vbgrep`) inside one zero-import WebAssembly module:

```sh
sh demo/web/serve.sh
```

Then open `http://127.0.0.1:8098/`.
For a native GPU desktop executable on Windows or Linux, run `tools/build-vb98-native.sh`.

## Embeddings

| Target | Entry point | Check |
|---|---|---|
| Blood library | `pkg/engine/engine.blood` | `make check` |
| C ABI (v1, `vb_host`, events, `ProgramInfo`, Office runners) | `bindings/c/include/visualblood.h` | `sh tools/check-c-abi.sh` |
| Rust crate ([crates.io](https://crates.io/crates/visualblood): `Host`, `open_office_with_host`, `run_office_with_host`) | `bindings/rust/` | `cargo test --manifest-path bindings/rust/Cargo.toml` |
| WebAssembly (0 imports, [npm](https://www.npmjs.com/package/visualblood)) | `bindings/wasm/visualblood.mjs` | `sh tools/check-wasm.sh` |

## Compatibility and speed

See [COMPATIBILITY.md](docs/COMPATIBILITY.md) for dialect coverage and measured differences against Microsoft Office and `cscript.exe`.
See [PERFORMANCE.md](docs/PERFORMANCE.md) for paired benchmark methodology and results.

## License

[MIT](LICENSE). Third-party notices for built binaries are listed in [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md).
