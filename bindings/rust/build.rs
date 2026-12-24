//! Links the library that `tools/check-c-abi.sh` builds.
//!
//! Set `VISUALBLOOD_LIB_DIR` to use the library from another folder. It is `libvisualblood.a`. Blood
//! builds no static library for Windows, so there it is `visualblood.lib`, which belongs to
//! `visualblood.dll`. A program then needs the DLL next to it or in `PATH`.

use std::{env, path::PathBuf};

fn main() {
    println!("cargo::rerun-if-env-changed=VISUALBLOOD_LIB_DIR");
    let dir = env::var_os("VISUALBLOOD_LIB_DIR").map_or_else(
        || PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../target/cabi"),
        PathBuf::from,
    );
    let is_msvc = env::var("CARGO_CFG_TARGET_ENV").is_ok_and(|e| e == "msvc");
    let lib = dir.join(if is_msvc {
        "visualblood.lib"
    } else {
        "libvisualblood.a"
    });
    println!("cargo::rerun-if-changed={}", lib.display());
    assert!(
        lib.is_file(),
        "{} is missing: run tools/check-c-abi.sh or set VISUALBLOOD_LIB_DIR",
        lib.display()
    );
    println!("cargo::rustc-link-search=native={}", dir.display());
    if is_msvc {
        println!("cargo::rustc-link-lib=dylib=visualblood");
    } else {
        println!("cargo::rustc-link-lib=static=visualblood");
        println!("cargo::rustc-link-lib=m");
    }
}
