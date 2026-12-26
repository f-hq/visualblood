# Third-party licenses

## TL;DR

Visual Blood is under the [MIT license](LICENSE). The files that it builds also contain code from Blood 0.0.23, which is under the MIT license, and small parts that Blood took from other projects.
No other library is built in. The Rust crate has no dependencies, and the Python and JavaScript code uses only what comes with the language.
**A binary may only be passed on together with the files listed under [What a release must carry](#what-a-release-must-carry).** No release exists yet.

## What the built files contain

This comes from the symbols of files built from revision `23e6e67` with `--symbols`, compared with the notices of Blood 0.0.23.

| Component | License | `vb` | `libvisualblood` | `visualblood.wasm` | `vb98.wasm` |
|---|---|---|---|---|---|
| Visual Blood | MIT, Copyright (c) 2026 Onur Solmaz | Yes | Yes | Yes | Yes |
| Blood runtime and standard library 0.0.23 | MIT, Copyright (c) 2026 Anomaly | Yes | Yes | Yes | Yes |
| Blood packages `zip` and `xml` 0.1.0 | MIT, Copyright (c) 2026 Anomaly | Yes | Yes | No | No |
| Blood packages `abi`, `ui`, `ui.authority`, `ui.doc`, `ui.handoff`, `ui.render_plan`, `ui.tokens` and `ui.web` 0.1.0 | MIT, Copyright (c) 2026 Anomaly | No | No | No | Yes |
| Żmij, number formatting in Blood's `std/text` | MIT, Copyright (c) 2025 Victor Zverovich | Yes | Yes | Yes | Yes |
| Dragonbox, number formatting in Blood's `std/text` | Apache-2.0 WITH LLVM-exception, Copyright 2020-2025 Junekey Jeon | Yes | Yes | Yes | Yes |
| Unicode character data in Blood's `std/unicode` | Unicode License V3, Copyright © 1991-2026 Unicode, Inc. | Yes | Yes | Yes, see below | Yes |

The Rust crate `visualblood` contains its own source and `libvisualblood.a`, or on Windows needs `visualblood.dll`, so it has the parts of `libvisualblood`. A program that uses it also contains the Rust standard library, under MIT or Apache-2.0.

Notes:

- The native desktop, `vb98-native` or `vb98.exe`, has the parts of `vb98.wasm` and the Blood package `ui.app` 0.1.0, MIT, Copyright (c) 2026 Anomaly. Its symbols have not been examined.
- The engine compares the keys of a `Collection` with Blood's Unicode tables. `visualblood.wasm` has no symbol of its own for them, because the compiler merged the function into another one.
- `vb` and `libvisualblood` unpack Deflate data. Blood's notices for Zstandard and libdeflate are about packing it, and no symbol of that code is in our files.
- Blood's notices also name musl and FDLIBM for a few functions, such as `erf`, `expm1` and `log10`. No symbol of those is in our files. `vb` and the libraries use `pow`, and `vb98.wasm` uses `sin` and `cos`, for which Blood names no other origin.

### What the system adds

| Part | License | Where |
|---|---|---|
| GNU C library | LGPL-2.1-or-later | Linked dynamically on Linux. It is not in our files, except for its small start files |
| GCC start files (`crtbegin`, `crtend`) | GPL-3.0 with the GCC Runtime Library Exception | In `vb` and `libvisualblood.so` on Linux. The exception allows this |
| Microsoft C runtime, `KERNEL32.dll`, `WS2_32.dll`, `dbghelp.dll` | Microsoft's terms for Windows and Visual Studio | Loaded by `vb.exe` on Windows. `vb98.exe` also loads the graphics and window files of Windows, such as `d3d12.dll` and `DWrite.dll`. `VCRUNTIME140.dll` must be on the machine. What the linker put into `vb.exe` itself has not been examined |

The two WebAssembly modules import nothing.

## What the web page contains

| Part | License |
|---|---|
| `demo/web`, the page that starts `vb98.wasm`, and the VBA programs | Our own code, MIT |
| The two pixel fonts in [demo/web/font.mjs](demo/web/font.mjs) | Drawn for this project, MIT. They hold no data of another font |
| The logo in [assets](assets/visual-blood-logo.svg) and in the desktop | Drawn for this project in [tools/render_logo.py](tools/render_logo.py), MIT. Its letters are from no font |
| `abi.js`, `editor.js`, `host.js`, `render.js`, `trap.js` and `window.js` next to it | Blood package `ui.web` 0.1.0, MIT, Copyright (c) 2026 Anomaly. [apps/vb98/build.sh](apps/vb98/build.sh) adds one line to `window.js`, and the others are unchanged. [demo/web/serve.sh](demo/web/serve.sh) adds [the license](demo/web/BLOOD-LICENSE.txt) |

No fonts, images or scripts are loaded from other sites.

## Pinned packages

These come from [Blood's repository](https://github.com/anomalyco/blood), tag `v0.0.23`, commit `f3fc22cb0beab5bef698feaf274a7d472deb61af`. The hashes are in [package.lock](package.lock), [apps/vb98/package.lock](apps/vb98/package.lock) and [apps/vb98-native/package.lock](apps/vb98-native/package.lock).

| Package | Used by |
|---|---|
| `xml`, `zip` | [formats/ovba](formats/ovba/package.blood) |
| `ui`, `ui.web`, and through them `abi`, `ui.authority`, `ui.doc`, `ui.handoff`, `ui.render_plan`, `ui.tokens` | [apps/vb98](apps/vb98/package.blood) |
| `ui.app` | [apps/vb98-native](apps/vb98-native/package.blood) |

The packages have no license file of their own. The MIT license is the one that the release archive of Blood 0.0.23 carries.
`ui` also has files of the Wayland project (MIT) for its Linux windows. They are not in `vb98.wasm` and `vb98.exe`. A `vb98-native` for Linux has them when it is built with the Wayland headers.

## Tools

These build or check the project. Their code does not end up in our files, except for the parts named above.

| Tool | License | Used for |
|---|---|---|
| Blood 0.0.23 | MIT | Compiler |
| Clang and LLD | Apache-2.0 WITH LLVM-exception | Code generation and linking |
| Sanitizers of compiler-rt | Apache-2.0 WITH LLVM-exception | In the test programs of `make check-c-abi` only |
| Rust, Cargo, rustfmt and Clippy | MIT OR Apache-2.0 | The Rust crate |
| Python | PSF-2.0 | Checks and captures |
| Node.js | MIT, with other licenses for what it bundles | WebAssembly tests |
| Ruby | Ruby license or BSD-2-Clause | Public export |
| Git | GPL-2.0-only | Source and export |
| GNU Make | GPL-3.0-or-later | Running the checks |
| GNU tar and gzip | GPL-3.0-or-later | Test files and sizes |
| Google Chrome | Google's terms, not free software | Browser tests |
| `actions/checkout` | MIT | GitHub workflow |
| Visual Studio Build Tools and Windows SDK | Microsoft's terms | Building `vb.exe` |

Microsoft Excel, Word and Windows Script Host made the recorded results in `tests`. The records hold the output of our own programs and version numbers, and no Microsoft code.
The log of the `vbgrep` test is made by our own script. Its lines are the same as in Blood's benchmark, which is under the MIT license.

## What a release must carry

- [LICENSE](LICENSE) of Visual Blood
- this file
- three files from the archive of Blood 0.0.23, which hold the full texts of the MIT, Apache-2.0, LLVM-exception and Unicode licenses:

| File | SHA-256 |
|---|---|
| `LICENSE` | `b1fe69afe2f6fe0884efc8936dab69bbdf3a319b3828a965ee1304fbd6a60021` |
| `THIRD-PARTY-NOTICES.md` | `59fc3a9fb2e773e1105cba26c02b9eb810f6aa316faae8fb948c393e9da29cab` |
| `UNICODE-LICENSE.txt` | `e7a93b009565cfce55919a381437ac4db883e9da2126fa28b91d12732bc53d96` |

`make check-rc1` compares these hashes with the installed Blood, and the packages with the two lock files.
This page is an inventory made by reading the notices and the built files. It is not legal advice.
