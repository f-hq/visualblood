//! Raw declarations from `bindings/c/include/visualblood.h`, and the owners of a
//! result and of a session.

use crate::{Failure, Limits, ModuleKind, ModuleSource, Output, Status, Value, ValueKind};
use std::{marker::PhantomData, ptr, slice};

/// `VB_ABI_VERSION` of the header that this file follows.
const ABI_VERSION: u32 = 2;

/// The opaque `vb_result`.
#[repr(C)]
struct RawResult {
    _data: [u8; 0],
    _marker: PhantomData<*mut u8>,
}

/// The opaque `vb_session`. A pointer to it is a handle that nobody may read through.
#[repr(C)]
struct RawSession {
    _data: [u8; 0],
    _marker: PhantomData<*mut u8>,
}

/// `vb_module_source`.
#[repr(C)]
struct RawModule {
    name: *const u8,
    name_len: u64,
    src: *const u8,
    src_len: u64,
    kind: u32,
    reserved: u32,
}

/// `vb_text`.
#[repr(C)]
struct RawText {
    data: *const u8,
    len: u64,
}

/// `vb_limits`.
#[repr(C)]
struct RawLimits {
    source_bytes: u64,
    instructions: u64,
    output_bytes: u64,
    string_bytes: u64,
    call_frames: u64,
}

impl From<&Limits> for RawLimits {
    fn from(limits: &Limits) -> Self {
        Self {
            source_bytes: limits.source_bytes,
            instructions: limits.instructions,
            output_bytes: limits.output_bytes,
            string_bytes: limits.string_bytes,
            call_frames: limits.call_frames,
        }
    }
}

type SourceFn =
    unsafe extern "C" fn(*const u8, usize, *const u8, usize, *const RawLimits) -> *mut RawResult;

unsafe extern "C" {
    safe fn vb_abi_version() -> u32;
    fn vb_check_utf8(
        name: *const u8,
        name_len: usize,
        source: *const u8,
        source_len: usize,
        limits: *const RawLimits,
    ) -> *mut RawResult;
    fn vb_run_utf8(
        name: *const u8,
        name_len: usize,
        source: *const u8,
        source_len: usize,
        limits: *const RawLimits,
    ) -> *mut RawResult;
    fn vb_run_entry(
        src: *const u8,
        src_len: usize,
        entry: *const u8,
        entry_len: usize,
        limits: *const RawLimits,
    ) -> *mut RawResult;
    fn vb_session_open(
        src: *const u8,
        src_len: usize,
        limits: *const RawLimits,
        out_session: *mut *mut RawSession,
    ) -> *mut RawResult;
    fn vb_session_open_project(
        modules: *const RawModule,
        module_count: usize,
        limits: *const RawLimits,
        out_session: *mut *mut RawSession,
    ) -> *mut RawResult;
    fn vb_session_call(
        session: *mut RawSession,
        entry: *const u8,
        entry_len: usize,
        args: *const RawText,
        arg_count: usize,
    ) -> *mut RawResult;
    fn vb_session_close(session: *mut *mut RawSession);
    fn vb_inspect_office_bytes(data: *const u8, len: usize) -> *mut RawResult;
    fn vb_result_status(result: *const RawResult) -> u32;
    fn vb_result_output_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_output_len(result: *const RawResult) -> usize;
    fn vb_result_diag_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_diag_len(result: *const RawResult) -> usize;
    fn vb_result_value_type(result: *const RawResult) -> i32;
    fn vb_result_value_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_value_len(result: *const RawResult) -> usize;
    fn vb_result_module_count(result: *const RawResult) -> usize;
    fn vb_result_module_name_ptr(result: *const RawResult, index: usize) -> *const u8;
    fn vb_result_module_name_len(result: *const RawResult, index: usize) -> usize;
    fn vb_result_free(result: *mut *mut RawResult);
}

/// Owns one `vb_result` and releases it on drop, on every path. It may hold null, which the C
/// functions report as an internal failure.
pub(crate) struct Handle(*mut RawResult);

impl Drop for Handle {
    fn drop(&mut self) {
        // SAFETY: `self.0` is null or a live result that only this handle owns.
        unsafe { vb_result_free(&raw mut self.0) }
    }
}

impl Handle {
    pub(crate) fn check(name: &str, source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        Self::call(vb_check_utf8, name, source, limits)
    }

    pub(crate) fn run(name: &str, source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        Self::call(vb_run_utf8, name, source, limits)
    }

    pub(crate) fn inspect(data: &[u8]) -> Result<Self, Failure> {
        require_abi()?;
        // SAFETY: the pointer and length come from one live slice, which the call only reads.
        Self(unsafe { vb_inspect_office_bytes(data.as_ptr(), data.len()) }).into_success()
    }

    pub(crate) fn run_entry(source: &[u8], entry: &str, limits: &Limits) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: each pointer and length come from one live borrow, which the call only reads.
        Self(unsafe {
            vb_run_entry(
                source.as_ptr(),
                source.len(),
                entry.as_ptr(),
                entry.len(),
                &raw const raw,
            )
        })
        .into_success()
    }

    fn call(f: SourceFn, name: &str, source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: each pointer and length come from one live borrow, which the call only reads,
        // and `f` is one of the two functions above, which share this contract.
        Self(unsafe {
            f(
                name.as_ptr(),
                name.len(),
                source.as_ptr(),
                source.len(),
                &raw const raw,
            )
        })
        .into_success()
    }

    /// Turns a failed result into an error. The handle is released either way.
    fn into_success(self) -> Result<Self, Failure> {
        // SAFETY: the function accepts null and any live result.
        match Status::from_raw(unsafe { vb_result_status(self.0) }) {
            None => Ok(self),
            Some(status) => Err(Failure {
                status,
                diagnostics: self.diagnostics(),
            }),
        }
    }

    /// What the program printed, and the value of a Function.
    pub(crate) fn run_output(&self) -> Output {
        // SAFETY: the three functions accept null and any live result.
        let (kind, data, len) = unsafe {
            (
                vb_result_value_type(self.0),
                vb_result_value_ptr(self.0),
                vb_result_value_len(self.0),
            )
        };
        Output {
            printed: self.output(),
            value: (!data.is_null()).then(|| Value {
                kind: ValueKind::from_raw(kind),
                text: self.text(data, len),
            }),
        }
    }

    fn output(&self) -> String {
        // SAFETY: both functions accept null and any live result.
        let (data, len) = unsafe { (vb_result_output_ptr(self.0), vb_result_output_len(self.0)) };
        self.text(data, len)
    }

    pub(crate) fn diagnostics(&self) -> String {
        // SAFETY: both functions accept null and any live result.
        let (data, len) = unsafe { (vb_result_diag_ptr(self.0), vb_result_diag_len(self.0)) };
        self.text(data, len)
    }

    pub(crate) fn modules(&self) -> Vec<String> {
        // SAFETY: the function accepts null and any live result.
        let count = unsafe { vb_result_module_count(self.0) };
        (0..count)
            .map(|i| {
                // SAFETY: as above, and `i` is below the count.
                let (data, len) = unsafe {
                    (
                        vb_result_module_name_ptr(self.0, i),
                        vb_result_module_name_len(self.0, i),
                    )
                };
                self.text(data, len)
            })
            .collect()
    }

    /// Copies text that this result owns.
    fn text(&self, data: *const u8, len: usize) -> String {
        debug_assert!(!self.0.is_null() || data.is_null());
        if data.is_null() {
            return String::new();
        }
        // SAFETY: the C interface gives `len` readable bytes at a non-null pointer, and they stay
        // valid and unchanged while `self` owns the result.
        String::from_utf8_lossy(unsafe { slice::from_raw_parts(data, len) }).into_owned()
    }
}

/// Owns one `vb_session` and closes it on drop. It is never null.
pub(crate) struct SessionHandle(*mut RawSession);

// SAFETY: the header lets a session move between threads. It is not `Sync`, and a call borrows it
// exclusively, so no two calls use it at the same time.
unsafe impl Send for SessionHandle {}

impl Drop for SessionHandle {
    fn drop(&mut self) {
        // SAFETY: this owner has the only copy of the handle, and no call is in progress, because
        // a call borrows the owner.
        unsafe { vb_session_close(&raw mut self.0) }
    }
}

impl SessionHandle {
    pub(crate) fn open(source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: the source pointer and length come from one live slice, which the call only
        // reads, and `out` is a live place that only this call writes.
        Self::receive(|out| unsafe {
            vb_session_open(source.as_ptr(), source.len(), &raw const raw, out)
        })
    }

    pub(crate) fn open_project(
        modules: &[ModuleSource<'_>],
        limits: &Limits,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        let table: Vec<RawModule> = modules
            .iter()
            .map(|m| RawModule {
                name: m.name.as_ptr(),
                name_len: m.name.len() as u64,
                src: m.source.as_ptr(),
                src_len: m.source.len() as u64,
                kind: match m.kind {
                    ModuleKind::Standard => 0,
                    ModuleKind::Class => 1,
                },
                reserved: 0,
            })
            .collect();
        // SAFETY: the table and every text in it come from live borrows, which the call only
        // reads, and `out` is a live place that only this call writes.
        Self::receive(|out| unsafe {
            vb_session_open_project(table.as_ptr(), table.len(), &raw const raw, out)
        })
    }

    /// Takes over what an open function put into its output place.
    fn receive(open: impl FnOnce(*mut *mut RawSession) -> *mut RawResult) -> Result<Self, Failure> {
        let mut raw = ptr::null_mut();
        let result = Handle(open(&raw mut raw));
        // The owner exists before anything can return, so no path loses a session.
        let session = (!raw.is_null()).then_some(Self(raw));
        result.into_success()?;
        session.ok_or_else(|| Failure {
            status: Status::Internal,
            diagnostics: "Visual Blood returned no session\n".to_owned(),
        })
    }

    pub(crate) fn call(&mut self, entry: &str, args: &[&str]) -> Result<Handle, Failure> {
        let table: Vec<RawText> = args
            .iter()
            .map(|text| RawText {
                data: text.as_ptr(),
                len: text.len() as u64,
            })
            .collect();
        // SAFETY: the session is live and borrowed exclusively. The entry, the table and every
        // text in it come from live borrows, which the call only reads.
        Handle(unsafe {
            vb_session_call(
                self.0,
                entry.as_ptr(),
                entry.len(),
                table.as_ptr(),
                table.len(),
            )
        })
        .into_success()
    }
}

fn require_abi() -> Result<(), Failure> {
    let found = vb_abi_version();
    if found == ABI_VERSION {
        return Ok(());
    }
    Err(Failure {
        status: Status::Internal,
        diagnostics: format!("Visual Blood ABI {found} is linked, but {ABI_VERSION} is needed\n"),
    })
}

const _: () = assert!(size_of::<RawLimits>() == 40 && size_of::<usize>() == 8);
const _: () = assert!(size_of::<RawModule>() == 40 && size_of::<RawText>() == 16);

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_null_result_is_an_internal_failure() {
        let failure = Handle(ptr::null_mut()).into_success().err();
        assert_eq!(failure.map(|f| f.status), Some(Status::Internal));
    }

    #[test]
    fn release_clears_the_pointer_and_may_repeat() {
        let mut handle = Handle::check("m", b"", &Limits::default()).unwrap();
        assert!(!handle.0.is_null());
        // SAFETY: the handle owns a live result, and the first call sets the pointer to null.
        unsafe {
            vb_result_free(&raw mut handle.0);
            vb_result_free(&raw mut handle.0);
        }
        assert!(handle.0.is_null());
    }

    #[test]
    fn an_early_close_leaves_nothing_for_drop() {
        let source = b"Sub Main()\nEnd Sub\n";
        let mut session = SessionHandle::open(source, &Limits::default()).unwrap();
        assert!(session.call("Main", &[]).is_ok());
        // SAFETY: the handle owns a live session, and the first call sets the pointer to null.
        unsafe {
            vb_session_close(&raw mut session.0);
            vb_session_close(&raw mut session.0);
        }
        assert!(session.0.is_null());
        assert_eq!(
            session.call("Main", &[]).err().map(|f| f.status),
            Some(Status::Invalid)
        );
    }
}
