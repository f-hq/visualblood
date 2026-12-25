# visualblood

Safe Rust bindings for the [Visual Blood](https://github.com/f-hq/visualblood) engine for classic Visual Basic (VBA 7.1, VBA 6, VB6, and VBScript).

## Native library

This crate links against `libvisualblood` (`libvisualblood.a` on Unix, `visualblood.lib` + `visualblood.dll` on Windows). Download the prebuilt archive for your platform from [GitHub Releases](https://github.com/f-hq/visualblood/releases) or build it from source with `make check-c-abi`, then set `VISUALBLOOD_LIB_DIR` to the folder containing the library.

## Usage

```rust
let source = b"Sub Main()\nDebug.Print \"Hello, Visual Blood\"\nEnd Sub\n";
let output = visualblood::Engine::default().run("hello.bas", source)?;
assert_eq!(output, "Hello, Visual Blood\n");
# Ok::<(), visualblood::Failure>(())
```

Use `Engine::open_session` or `Engine::open_session_with_host` to keep module state across calls and expose custom host objects via `trait Host`.

## License

MIT
