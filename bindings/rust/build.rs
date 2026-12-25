//! Links the library that `tools/check-c-abi.sh` builds.
//!
//! Set `VISUALBLOOD_LIB_DIR` to point to the folder holding `libvisualblood.a` (Linux/macOS) or
//! `visualblood.lib` + `visualblood.dll` (Windows).

use std::{env, path::PathBuf};

fn main() {
    println!("cargo::rerun-if-env-changed=VISUALBLOOD_LIB_DIR");
    if env::var_os("DOCS_RS").is_some() {
        return;
    }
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
        "{} is missing: download libvisualblood from https://github.com/f-hq/visualblood/releases or run tools/check-c-abi.sh, then set VISUALBLOOD_LIB_DIR",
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
