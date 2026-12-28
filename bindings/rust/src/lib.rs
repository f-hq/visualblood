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
    /// Host requests during one call. The default is 1,000.
    pub max_host_requests: u64,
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

/// A failed call with its diagnostics and structured error metadata.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Failure {
    /// The kind of failure.
    pub status: Status,
    /// Diagnostics, one per line. Empty when memory ran out.
    pub diagnostics: String,
    /// Any `Debug.Print` output captured before the failure, when provided by the engine.
    pub output: String,
    /// Diagnostic code for the first error (for example, `"VB2001"` or `"VB4006"`).
    pub error_code: Option<String>,
    /// 1-based source line of the first error, when applicable.
    pub error_line: Option<u32>,
    /// Exact VBA `Err.Number` for uncaught runtime errors (`Status::VbaError`).
    pub vba_error_number: Option<i32>,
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

/// How a host member is accessed (COM `INVOKEKIND`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum InvokeKind {
    /// A call statement (`Method`).
    Method,
    /// Reading a property or calling a method that returns a value.
    PropertyGet,
    /// Assigning a value property (`PropertyLet`).
    PropertyLet,
    /// Assigning an object property (`Set x = ...`).
    PropertySet,
}

/// Identifies one host object inside a session and generation.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct HostHandle {
    /// Session identifier that owns this handle.
    pub session_id: u64,
    /// Object identifier unique within the session.
    pub object_id: u32,
    /// Generation bumped when the object is invalidated or closed.
    pub generation: u32,
}

/// A value crossing the boundary between VBA and a [`Host`].
#[derive(Clone, Debug, PartialEq)]
pub enum HostValue {
    /// Uninitialized `Empty` Variant.
    Empty,
    /// VBA `Null`.
    Null,
    /// VBA `Boolean`.
    Bool(bool),
    /// VBA `Byte` (`0..=255`).
    Byte(u8),
    /// VBA `Integer` (`i16`).
    Int(i16),
    /// VBA `Long` (`i32`).
    Long(i32),
    /// VBA `Currency`, scaled by 10,000.
    Currency(i64),
    /// VBA `Date` serial number.
    Date(f64),
    /// VBA `Single` (32-bit IEEE-754 float, `VarType` 4).
    Single(f32),
    /// VBA `Double`.
    Double(f64),
    /// UTF-8 `String`.
    String(String),
    /// An object handle owned by the host.
    Object(HostHandle),
    /// A one-dimensional array of host values (for example, returned by `_NewEnum` or `Keys`).
    Array(Vec<HostValue>),
    /// VBA `Nothing`.
    Nothing,
    /// Omitted optional `Variant` argument (`IsMissing`).
    Missing,
    /// VBA `CVErr(code)` error value (for example `2042` for Excel `#N/A`).
    Error(i32),
    /// A row-major two-dimensional array of host values (for example an Excel `Range.Value` matrix).
    Array2D {
        /// Number of rows.
        rows: u32,
        /// Number of columns.
        cols: u32,
        /// Lower bound of dimension 1 (`LBound(v, 1)`).
        lower_row: i32,
        /// Lower bound of dimension 2 (`LBound(v, 2)`).
        lower_col: i32,
        /// Row-major elements (`items.len() == rows * cols`).
        items: Vec<HostValue>,
    },
}

/// Type libraries that can be attached to an [`Engine`] for host object models.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum TypeLibrary {
    /// Official Microsoft Word, Office, Scripting, and `VBScript` `RegExp` type libraries.
    Word,
    /// Official Microsoft Excel, Office, Scripting, and `VBScript` `RegExp` type libraries.
    Excel,
}

impl TypeLibrary {
    pub(crate) fn bit(self) -> u32 {
        match self {
            Self::Word => 1,
            Self::Excel => 2,
        }
    }
}

/// A named argument crossing the boundary between VBA and a [`Host`].
#[derive(Clone, Debug, PartialEq)]
pub struct NamedArg<'a> {
    /// Argument name as spelled in VBA (matched case-insensitively).
    pub name: &'a str,
    /// Argument value.
    pub value: HostValue,
}

/// Error returned by a [`Host`] callback. Only [`HostError::Vba`] reaches `On Error`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum HostError {
    /// Policy denial: stops the run with `VB4001`.
    Denied(String),
    /// The handle was invalidated or belongs to another session (`VB4002`).
    StaleHandle,
    /// Unknown global root name (`VB4001`).
    UnknownRoot(String),
    /// Unknown member name (`VB4001`).
    UnknownMember(String),
    /// Unsupported call kind or argument shape (`VB4003`).
    InvalidArgs(String),
    /// Application-level VBA error exposed to `On Error`.
    Vba {
        /// Microsoft VBA or application error number.
        number: i32,
        /// Human-readable error description.
        message: String,
    },
}

/// Application object model exposed to VBA macros.
pub trait Host: Send {
    /// Session identifier that every handle returned by this host must carry.
    fn session_id(&self) -> u64;

    /// Global root names available to macros (for example, `["ActiveDocument"]`).
    fn roots(&self) -> &[&str];

    /// Resolves a global root name to a handle.
    ///
    /// # Errors
    /// Returns a [`HostError`] when the root is unknown, denied, or closed.
    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError>;

    /// Dispatches a member call on `receiver`.
    /// An empty `member` denotes the object's default member. For [`InvokeKind::PropertyLet`]
    /// and [`InvokeKind::PropertySet`], the assigned value is the last element of `args`.
    ///
    /// # Errors
    /// Returns a [`HostError`] on denial, stale handle, invalid arguments, or VBA error.
    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError>;

    /// Dispatches a member call with named arguments on `receiver`.
    /// Calls without named arguments continue to use [`Host::invoke`].
    ///
    /// # Errors
    /// Returns a [`HostError`] on denial, stale handle, invalid arguments, or VBA error.
    fn invoke_named(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        positional: &[HostValue],
        named: &[NamedArg<'_>],
    ) -> Result<HostValue, HostError> {
        let _ = (receiver, member, kind, positional, named);
        Err(HostError::InvalidArgs(
            "host does not implement invoke_named".to_owned(),
        ))
    }

    /// Releases a handle that the program no longer references.
    fn release_handle(&mut self, handle: HostHandle);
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
    /// A fixed-point currency value scaled by 10,000.
    Currency,
    /// A COM/Excel serial date.
    Date,
    /// Text.
    String,
    /// An object, or `Nothing`.
    Object,
    /// An error value.
    Error,
    /// `True` or `False`.
    Boolean,
    /// An unsigned 8-bit integer (`0..=255`).
    Byte,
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
            6 => Self::Currency,
            7 => Self::Date,
            8 => Self::String,
            9 => Self::Object,
            10 => Self::Error,
            11 => Self::Boolean,
            17 => Self::Byte,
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

/// Derived metadata describing a compiled program's capabilities, event handlers, and macros.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CapabilityUse {
    /// Capability category (`"Clock"`, `"Dialogs"`, `"FileSystem"`, `"Process"`, `"Environment"`,
    /// `"Settings"`, `"ComActivation"`, or `"NativeCode"`).
    pub kind: String,
    /// Module name where the first use occurred.
    pub module: String,
    /// 1-based source line of the first use.
    pub line: u32,
    /// Specific operation or detail (for example, `"VBA.Now"` or `"Open"`).
    pub detail: String,
}

/// An event handler declared on a class, document, sheet, or form module.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct EventHandlerInfo {
    /// Module name declaring the handler.
    pub module: String,
    /// Event source type or `"WithEvents"`.
    pub source: String,
    /// Event name (for example, `"BeforeSave"`).
    pub event: String,
    /// Procedure name implementing the handler.
    pub proc_name: String,
}

/// A public parameterless entry `Sub` exposed by a standard or document module.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct MacroInfo {
    /// Module name declaring the macro.
    pub module: String,
    /// Macro procedure name.
    pub name: String,
}

/// Derived summary computed from a compiled program without running it.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ProgramInfo {
    /// Capabilities referenced by the program.
    pub capabilities: Vec<CapabilityUse>,
    /// Event handlers declared by the program.
    pub handlers: Vec<EventHandlerInfo>,
    /// Public parameterless entry macros.
    pub macros: Vec<MacroInfo>,
}

/// Result of dispatching a host event with [`Session::raise_event`].
#[derive(Clone, Debug, Default, PartialEq)]
pub struct EventOutput {
    /// Everything that `Debug.Print` wrote across matching handlers.
    pub output: String,
    /// Updated argument values after handlers return (preserving `ByRef` mutations).
    pub args: Vec<HostValue>,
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
    typelibs: u32,
}

struct DenyAllHost;

impl Host for DenyAllHost {
    fn session_id(&self) -> u64 {
        0
    }

    fn roots(&self) -> &[&str] {
        &[]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        Err(HostError::Denied(format!("host root denied: {name}")))
    }

    fn invoke(
        &mut self,
        _receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        _args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        Err(HostError::Denied(format!("host call denied: {member}")))
    }

    fn release_handle(&mut self, _handle: HostHandle) {}
}

impl Engine {
    /// An engine with these limits. `Engine::default()` has the default limits.
    #[must_use]
    pub fn new(limits: Limits) -> Self {
        Self {
            limits,
            typelibs: 0,
        }
    }

    /// Attaches a host [`TypeLibrary`] for subsequent calls on this engine.
    #[must_use]
    pub fn with_type_library(mut self, lib: TypeLibrary) -> Self {
        self.typelibs |= lib.bit();
        self
    }

    /// Checks one VBA module without running it. `name` appears in diagnostics.
    /// Honors any [`TypeLibrary`] attached via [`Engine::with_type_library`].
    ///
    /// # Errors
    /// Fails when the source is not valid UTF-8 or VBA, or is above a limit.
    pub fn check(&self, name: &str, source: &[u8]) -> Result<(), Failure> {
        Handle::check_with_options(name, source, &self.limits, self.typelibs).map(drop)
    }

    /// Checks one VBA module and returns derived [`ProgramInfo`] (capabilities, event handlers,
    /// and entry macros).
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does.
    pub fn program_info(&self, name: &str, source: &[u8]) -> Result<ProgramInfo, Failure> {
        Handle::program_info(name, source, &self.limits, self.typelibs)
    }

    /// Checks one VBA module, runs its public `Sub Main`, and returns what it printed.
    /// Honors any [`TypeLibrary`] attached via [`Engine::with_type_library`].
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does, and when the program stops on a VBA error or reaches a
    /// limit.
    pub fn run(&self, name: &str, source: &[u8]) -> Result<String, Failure> {
        if self.typelibs == 0 {
            return Handle::run(name, source, &self.limits).map(|r| r.run_output().printed);
        }
        Handle::run_with_host(
            &[ModuleSource::standard(name, source)],
            "Main",
            &self.limits,
            self.typelibs,
            &mut DenyAllHost,
        )
        .map(|r| r.run_output().printed)
    }

    /// Checks one VBA module and runs one public procedure without parameters in fresh state.
    /// `entry` is `Proc` or `Module.Proc`.
    /// Honors any [`TypeLibrary`] attached via [`Engine::with_type_library`].
    ///
    /// # Errors
    /// Fails as [`Engine::run`] does, and when there is no such procedure.
    pub fn run_entry(&self, source: &[u8], entry: &str) -> Result<Output, Failure> {
        if self.typelibs == 0 {
            return Handle::run_entry(source, entry, &self.limits).map(|r| r.run_output());
        }
        Handle::run_with_host(
            &[ModuleSource::standard("module", source)],
            entry,
            &self.limits,
            self.typelibs,
            &mut DenyAllHost,
        )
        .map(|r| r.run_output())
    }

    /// Compiles one standard module and opens a session with it. No program text runs yet.
    /// Honors any [`TypeLibrary`] attached via [`Engine::with_type_library`].
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does.
    pub fn open_session(&self, source: &[u8]) -> Result<Session, Failure> {
        if self.typelibs == 0 {
            return SessionHandle::open(source, &self.limits).map(|handle| Session { handle });
        }
        SessionHandle::open_with_host(
            &[ModuleSource::standard("module", source)],
            &self.limits,
            self.typelibs,
            DenyAllHost,
        )
        .map(|handle| Session { handle })
    }

    /// Compiles a project of standard and class modules and opens a session with it. The source
    /// limit holds for all modules together.
    /// Honors any [`TypeLibrary`] attached via [`Engine::with_type_library`].
    ///
    /// # Errors
    /// Fails as [`Engine::check`] does, and when the project has no modules.
    pub fn open_project(&self, modules: &[ModuleSource<'_>]) -> Result<Session, Failure> {
        if self.typelibs == 0 {
            return SessionHandle::open_project(modules, &self.limits)
                .map(|handle| Session { handle });
        }
        SessionHandle::open_with_host(modules, &self.limits, self.typelibs, DenyAllHost)
            .map(|handle| Session { handle })
    }

    /// Compiles a project against `host` and opens a session that retains ownership of `host`
    /// until the session is dropped (after releasing every live host handle).
    ///
    /// # Errors
    /// Fails as [`Engine::open_project`] does, and when the project references a global root that
    /// `host.roots()` does not offer.
    pub fn open_session_with_host<H: Host + 'static>(
        &self,
        modules: &[ModuleSource<'_>],
        host: H,
    ) -> Result<Session, Failure> {
        SessionHandle::open_with_host(modules, &self.limits, self.typelibs, host)
            .map(|handle| Session { handle })
    }

    /// Compiles a project against `host`, runs `entry` (or `Sub Main` when empty) in fresh state,
    /// releases every acquired host handle before returning, and closes the session.
    ///
    /// # Errors
    /// Fails as [`Engine::run_entry`] does, and on host denials, stale handles, or root mismatches.
    pub fn run_with_host<H: Host>(
        &self,
        modules: &[ModuleSource<'_>],
        entry: &str,
        host: &mut H,
    ) -> Result<Output, Failure> {
        Handle::run_with_host(modules, entry, &self.limits, self.typelibs, host)
            .map(|r| r.run_output())
    }

    /// Extracts VBA modules from raw Office container bytes (`.docm`, `.dotm`, `.xlsm`, `.xlam`,
    /// or `vbaProject.bin`), compiles them against `host` and any attached [`TypeLibrary`], and
    /// opens a session.
    ///
    /// # Errors
    /// Fails when the Office file is damaged, protected, missing runnable modules, or fails to
    /// compile against `host`.
    pub fn open_office_with_host<H: Host + 'static>(
        &self,
        data: &[u8],
        host: H,
    ) -> Result<Session, Failure> {
        SessionHandle::open_office_with_host(data, &self.limits, self.typelibs, host)
            .map(|handle| Session { handle })
    }

    /// Extracts VBA modules from raw Office container bytes, compiles against `host` and any
    /// attached [`TypeLibrary`], runs `entry` (or `Sub Main` when empty), releases all handles,
    /// and closes the session.
    ///
    /// # Errors
    /// Fails as [`Engine::open_office_with_host`] and [`Engine::run_with_host`] do.
    pub fn run_office_with_host<H: Host>(
        &self,
        data: &[u8],
        entry: &str,
        host: &mut H,
    ) -> Result<Output, Failure> {
        Handle::run_office_with_host(data, entry, &self.limits, self.typelibs, host)
            .map(|r| r.run_output())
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
    /// Returns derived [`ProgramInfo`] (capabilities, event handlers, and entry macros) for this
    /// open session.
    ///
    /// # Errors
    /// Fails when the session is closed or poisoned.
    pub fn program_info(&mut self) -> Result<ProgramInfo, Failure> {
        self.handle.program_info()
    }

    /// Reports whether any alive listener on this session handles `event` on `source`.
    #[must_use]
    pub fn has_listener(&mut self, source: HostHandle, event: &str) -> bool {
        self.handle.has_listener(source, event)
    }

    /// Dispatches `event` on `source` across matching listeners using shared `ByRef` cells.
    ///
    /// # Errors
    /// Fails when a handler raises an uncaught VBA error, hits a limit, or the session is ended.
    pub fn raise_event(
        &mut self,
        source: HostHandle,
        event: &str,
        args: &[HostValue],
    ) -> Result<EventOutput, Failure> {
        self.handle.raise_event(source, event, args)
    }

    /// Requests cooperative cancellation of the current or next call on this session.
    pub fn cancel(&self) {
        self.handle.cancel();
    }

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
