//! Links the static library that `tools/check-c-abi.sh` builds.
//!
//! Set `VISUALBLOOD_LIB_DIR` to use a `libvisualblood.a` from another folder.

use std::{env, path::PathBuf};

fn main() {
    println!("cargo::rerun-if-env-changed=VISUALBLOOD_LIB_DIR");
    let dir = env::var_os("VISUALBLOOD_LIB_DIR").map_or_else(
        || PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../target/cabi"),
        PathBuf::from,
    );
    let lib = dir.join("libvisualblood.a");
    println!("cargo::rerun-if-changed={}", lib.display());
    assert!(
        lib.is_file(),
        "{} is missing: run tools/check-c-abi.sh or set VISUALBLOOD_LIB_DIR",
        lib.display()
    );
    println!("cargo::rustc-link-search=native={}", dir.display());
    println!("cargo::rustc-link-lib=static=visualblood");
    println!("cargo::rustc-link-lib=m");
}
