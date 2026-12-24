//! Raw declarations from `bindings/c/include/visualblood.h`, and the owner of a result.

use crate::{Failure, Limits, Status};
use std::{marker::PhantomData, slice};

/// `VB_ABI_VERSION` of the header that this file follows.
const ABI_VERSION: u32 = 1;

/// The opaque `vb_result`.
#[repr(C)]
struct RawResult {
    _data: [u8; 0],
    _marker: PhantomData<*mut u8>,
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
    fn vb_inspect_office_bytes(data: *const u8, len: usize) -> *mut RawResult;
    fn vb_result_status(result: *const RawResult) -> u32;
    fn vb_result_output_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_output_len(result: *const RawResult) -> usize;
    fn vb_result_diag_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_diag_len(result: *const RawResult) -> usize;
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

    fn call(f: SourceFn, name: &str, source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits {
            source_bytes: limits.source_bytes,
            instructions: limits.instructions,
            output_bytes: limits.output_bytes,
            string_bytes: limits.string_bytes,
            call_frames: limits.call_frames,
        };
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

    pub(crate) fn output(&self) -> String {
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

#[cfg(test)]
mod tests {
    use super::*;
    use std::ptr;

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
}
