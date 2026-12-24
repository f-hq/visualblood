//! Safe Rust interface to the Visual Blood VBA engine.
//!
//! ```
//! let source = b"Sub Main()\nDebug.Print \"Hello\"\nEnd Sub\n";
//! let output = visualblood::Engine::default().run("hello.bas", source)?;
//! assert_eq!(output, "Hello\n");
//! # Ok::<(), visualblood::Failure>(())
//! ```
//!
//! [`Engine::open_session`] and [`Engine::open_project`] keep a program running between calls.
//!
//! The engine does no file, network or console access. A call occupies its thread until the
//! program ends or reaches a limit.

mod ffi;

use ffi::{Handle, SessionHandle};
use std::{error::Error, fmt};

/// Limits for one check, one run, or each call of a session. A field that is 0 uses the default of the engine.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Limits {
    /// Length of the source, or of all sources of a project. The default is 1 MiB.
    pub source_bytes: u64,
    /// Instructions of one run or call. The default is 1,000,000.
    pub instructions: u64,
    /// Text that the program prints. The default is 64 KiB.
    pub output_bytes: u64,
    /// Data that is live at one time. A session counts all that it keeps. The default is 32 MiB.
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

/// Kind of a module in a project.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ModuleKind {
    /// A standard module, as in a `.bas` file.
    #[default]
    Standard,
    /// A class module, as in a `.cls` file.
    Class,
}

/// One module of a project.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ModuleSource<'a> {
    /// Appears in diagnostics and may be a file name. The module is called what its
    /// `Attribute VB_Name` says, or else this name without folder and extension.
    pub name: &'a str,
    /// Whether it is a standard or a class module.
    pub kind: ModuleKind,
    /// VBA source in UTF-8.
    pub source: &'a [u8],
}

impl<'a> ModuleSource<'a> {
    /// A standard module.
    #[must_use]
    pub fn standard(name: &'a str, source: &'a [u8]) -> Self {
        Self {
            name,
            kind: ModuleKind::Standard,
            source,
        }
    }

    /// A class module.
    #[must_use]
    pub fn class(name: &'a str, source: &'a [u8]) -> Self {
        Self {
            name,
            kind: ModuleKind::Class,
            source,
        }
    }
}

/// `VarType` of a value.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum ValueKind {
    /// A Variant that nothing was assigned to.
    Empty,
    /// The value `Null`.
    Null,
    /// A 16-bit whole number.
    Integer,
    /// A 32-bit whole number.
    Long,
    /// A 64-bit floating point number.
    Double,
    /// Text.
    String,
    /// An object, or `Nothing`.
    Object,
    /// An error value.
    Error,
    /// `True` or `False`.
    Boolean,
    /// A `VarType` number that this version of the wrapper does not know.
    Other(i32),
}

impl ValueKind {
    fn from_raw(raw: i32) -> Self {
        match raw {
            0 => Self::Empty,
            1 => Self::Null,
            2 => Self::Integer,
            3 => Self::Long,
            5 => Self::Double,
            8 => Self::String,
            9 => Self::Object,
            10 => Self::Error,
            11 => Self::Boolean,
            other => Self::Other(other),
        }
    }
}

/// The value that a Function returned.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Value {
    /// Its type in VBA.
    pub kind: ValueKind,
    /// What `Debug.Print` would show for it.
    pub text: String,
}

/// What a procedure left behind.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Output {
    /// Everything that `Debug.Print` wrote.
    pub printed: String,
    /// The value of a Function. A Sub has none.
    pub value: Option<Value>,
}

/// Compiles and runs programs under one set of limits.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Engine {
    limits: Limits,
}

impl Engine {
    /// An engine with these limits. `Engine::default()` has the default limits.
    #[must_use]
    pub fn new(limits: Limits) -> Self {
        Self { limits }
    }

    /// Checks one VBA module without running it. `name` appears in diagnostics.
    ///
    /// # Errors
    /// Fails when the source is not valid UTF-8 or VBA, or is above a limit.
    pub fn check(&self, name: &str, source: &[u8]) -> Result<(), Failure> {
        Handle::check(name, source, &self.limits).map(drop)
    }

    /// Checks one VBA module, runs its public `Sub Main`, and returns what it printed.
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does, and when the program stops on a VBA error or reaches a
    /// limit.
    pub fn run(&self, name: &str, source: &[u8]) -> Result<String, Failure> {
        Handle::run(name, source, &self.limits).map(|r| r.run_output().printed)
    }

    /// Checks one VBA module and runs one public procedure without parameters in fresh state.
    /// `entry` is `Proc` or `Module.Proc`.
    ///
    /// # Errors
    /// Fails as [`Engine::run`] does, and when there is no such procedure.
    pub fn run_entry(&self, source: &[u8], entry: &str) -> Result<Output, Failure> {
        Handle::run_entry(source, entry, &self.limits).map(|r| r.run_output())
    }

    /// Compiles one standard module and opens a session with it. No program text runs yet.
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does.
    pub fn open_session(&self, source: &[u8]) -> Result<Session, Failure> {
        SessionHandle::open(source, &self.limits).map(|handle| Session { handle })
    }

    /// Compiles a project of standard and class modules and opens a session with it. The source
    /// limit holds for all modules together.
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does, and when the project has no modules.
    pub fn open_project(&self, modules: &[ModuleSource<'_>]) -> Result<Session, Failure> {
        SessionHandle::open_project(modules, &self.limits).map(|handle| Session { handle })
    }
}

/// A running project. Module-level variables, and the objects that they hold, keep their values
/// from call to call. Dropping the session ends it; no `Class_Terminate` runs then.
///
/// ```
/// let source = b"Private n As Long
/// Public Function Add(ByVal by As Long) As Long
/// n = n + by
/// Add = n
/// End Function
/// ";
/// let mut session = visualblood::Engine::default().open_session(source)?;
/// session.call("Add", &["2"])?;
/// let output = session.call("Add", &["3"])?;
/// assert_eq!(output.value.map(|v| v.text).as_deref(), Some("5"));
/// # Ok::<(), visualblood::Failure>(())
/// ```
///
/// A session may move to another thread, but two threads cannot share one:
///
/// ```compile_fail
/// fn shared<T: Sync>() {}
/// shared::<visualblood::Session>();
/// ```
pub struct Session {
    handle: SessionHandle,
}

impl fmt::Debug for Session {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Session").finish_non_exhaustive()
    }
}

impl Session {
    /// Runs a public procedure of a standard module, named `Proc` or `Module.Proc`.
    ///
    /// There is one argument for each parameter, at most 60, and each parameter must be `ByVal`.
    /// Arguments go in as text and are converted to the type of the parameter, so a Variant
    /// parameter gets a String.
    ///
    /// # Errors
    /// After [`Status::Invalid`] nothing has run. After [`Status::VbaError`] the session goes on
    /// with the state that the error left. After any other failure of the program, such as its
    /// instruction limit, every later call fails.
    pub fn call(&mut self, entry: &str, args: &[&str]) -> Result<Output, Failure> {
        self.handle.call(entry, args).map(|r| r.run_output())
    }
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
