//! Safe Rust interface to the Visual Blood VBA engine.
//!
//! ```
//! let source = b"Sub Main()\nDebug.Print \"Hello\"\nEnd Sub\n";
//! let output = visualblood::run("hello.bas", source, &visualblood::Limits::default())?;
//! assert_eq!(output, "Hello\n");
//! # Ok::<(), visualblood::Failure>(())
//! ```
//!
//! The engine does no file, network or console access. A call occupies its thread until the
//! program ends or reaches a limit.

mod ffi;

use ffi::Handle;
use std::{error::Error, fmt};

/// Limits for one check or run. A field that is 0 uses the default of the engine.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Limits {
    /// Length of the source. The default is 1 MiB.
    pub source_bytes: u64,
    /// Instructions of one run. The default is 1,000,000.
    pub instructions: u64,
    /// Text that the program prints. The default is 64 KiB.
    pub output_bytes: u64,
    /// String data that is live at one time. The default is 32 MiB.
    pub string_bytes: u64,
    /// Nested procedure calls. The default is 256.
    pub call_frames: u64,
}

/// Why a call failed.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Status {
    /// Invalid UTF-8, invalid VBA or a damaged file.
    Invalid,
    /// The program stopped on a VBA runtime error.
    VbaError,
    /// The call reached one of its limits.
    Limit,
    /// Valid input that this version does not support.
    Unsupported,
    /// A defect in Visual Blood, or out of memory.
    Internal,
}

impl Status {
    /// Maps a `VB_STATUS_*` value. Success is `None`.
    fn from_raw(raw: u32) -> Option<Self> {
        match raw {
            0 => None,
            3 => Some(Self::Invalid),
            4 => Some(Self::VbaError),
            5 => Some(Self::Limit),
            6 => Some(Self::Unsupported),
            _ => Some(Self::Internal),
        }
    }
}

/// A failed call with its diagnostics.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Failure {
    /// The kind of failure.
    pub status: Status,
    /// Diagnostics, one per line. Empty when memory ran out.
    pub diagnostics: String,
}

impl fmt::Display for Failure {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.diagnostics.trim_end() {
            "" => write!(f, "Visual Blood failed: {:?}", self.status),
            text => f.write_str(text),
        }
    }
}

impl Error for Failure {}

/// The VBA modules of an Office file.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct OfficeProject {
    /// Module names in project order.
    pub modules: Vec<String>,
    /// Notes that a user must see, one per line. The reader covers source text only, so the
    /// module list does not show what an Office installation would execute.
    pub notes: String,
}

/// Checks one VBA module without running it. `name` appears in diagnostics.
///
/// # Errors
/// Fails when the source is not valid UTF-8 or VBA, or is above a limit.
pub fn check(name: &str, source: &[u8], limits: &Limits) -> Result<(), Failure> {
    Handle::check(name, source, limits).map(drop)
}

/// Checks one VBA module, runs its public `Sub Main`, and returns what it printed.
///
/// # Errors
/// Fails as [`check`] does, and when the program stops on a VBA error or reaches a limit.
pub fn run(name: &str, source: &[u8], limits: &Limits) -> Result<String, Failure> {
    Handle::run(name, source, limits).map(|r| r.output())
}

/// Lists the VBA modules of a macro-enabled Office file or a bare `vbaProject.bin`. It never
/// runs a macro.
///
/// # Errors
/// Fails when the file is damaged, protected, has no VBA project, or is above a limit.
pub fn inspect_office(data: &[u8]) -> Result<OfficeProject, Failure> {
    Handle::inspect(data).map(|r| OfficeProject {
        modules: r.modules(),
        notes: r.diagnostics(),
    })
}
