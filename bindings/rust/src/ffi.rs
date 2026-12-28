//! Raw declarations from `bindings/c/include/visualblood.h`, and the owners of a
//! result and of a session.

use crate::{
    CapabilityUse, EventHandlerInfo, EventOutput, Failure, Host, HostError, HostHandle, HostValue,
    InvokeKind, Limits, MacroInfo, ModuleKind, ModuleSource, NamedArg, Output, ProgramInfo, Status,
    Value, ValueKind,
};
use std::{
    ffi::c_void,
    marker::PhantomData,
    panic::{AssertUnwindSafe, catch_unwind},
    ptr, slice,
};

/// `VB_ABI_VERSION` of the header that this file follows.
const ABI_VERSION: u32 = 1;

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
    struct_size: u64,
    source_bytes: u64,
    instructions: u64,
    output_bytes: u64,
    string_bytes: u64,
    call_frames: u64,
    max_host_requests: u64,
}

impl From<&Limits> for RawLimits {
    fn from(limits: &Limits) -> Self {
        Self {
            struct_size: size_of::<Self>() as u64,
            source_bytes: limits.source_bytes,
            instructions: limits.instructions,
            output_bytes: limits.output_bytes,
            string_bytes: limits.string_bytes,
            call_frames: limits.call_frames,
            max_host_requests: limits.max_host_requests,
        }
    }
}

type SourceFn =
    unsafe extern "C" fn(*const u8, usize, *const u8, usize, *const RawLimits) -> *mut RawResult;

/// `vb_host_handle`.
#[repr(C)]
#[derive(Clone, Copy)]
struct RawHostHandle {
    session_id: u64,
    object_id: u32,
    generation: u32,
}

/// `vb_host_value`.
#[repr(C)]
#[derive(Clone, Copy)]
struct RawHostValue {
    kind: u32,
    reserved: u32,
    int_val: i64,
    float_val: f64,
    str_data: *const u8,
    str_len: u64,
    obj: RawHostHandle,
    arr_data: *const RawHostValue,
    arr_len: u64,
    arr_rows: u32,
    arr_cols: u32,
    arr_lower_row: i32,
    arr_lower_col: i32,
}

/// `vb_host_error`.
#[repr(C)]
#[derive(Clone, Copy)]
struct RawHostError {
    kind: u32,
    number: i32,
    message: *const u8,
    message_len: u64,
}

type RawGetRootFn = unsafe extern "C" fn(
    user_data: *mut c_void,
    name: *const u8,
    name_len: usize,
    out_handle: *mut RawHostHandle,
    out_error: *mut RawHostError,
) -> u32;

type RawInvokeFn = unsafe extern "C" fn(
    user_data: *mut c_void,
    receiver: RawHostHandle,
    member: *const u8,
    member_len: usize,
    kind: u32,
    args: *const RawHostValue,
    arg_count: usize,
    out_value: *mut RawHostValue,
    out_error: *mut RawHostError,
) -> u32;

/// `vb_host_named_arg`.
#[repr(C)]
#[derive(Clone, Copy)]
struct RawHostNamedArg {
    name: *const u8,
    name_len: u64,
    value: RawHostValue,
}

type RawInvokeNamedFn = unsafe extern "C" fn(
    user_data: *mut c_void,
    receiver: RawHostHandle,
    member: *const u8,
    member_len: usize,
    kind: u32,
    positional: *const RawHostValue,
    positional_count: usize,
    named: *const RawHostNamedArg,
    named_count: usize,
    out_value: *mut RawHostValue,
    out_error: *mut RawHostError,
) -> u32;

/// `vb_host_options`.
#[repr(C)]
struct RawHostOptions {
    typelibs: u32,
    reserved: u32,
    invoke_named: Option<RawInvokeNamedFn>,
}

type RawReleaseHandleFn = unsafe extern "C" fn(user_data: *mut c_void, handle: RawHostHandle);

/// `vb_host`.
#[repr(C)]
struct RawHost {
    session_id: u64,
    roots: *const RawText,
    root_count: u64,
    user_data: *mut c_void,
    get_root: RawGetRootFn,
    invoke: RawInvokeFn,
    release_handle: RawReleaseHandleFn,
}

const HOST_VAL_EMPTY: u32 = 0;
const HOST_VAL_NULL: u32 = 1;
const HOST_VAL_BOOL: u32 = 2;
const HOST_VAL_INT: u32 = 3;
const HOST_VAL_LONG: u32 = 4;
const HOST_VAL_DOUBLE: u32 = 5;
const HOST_VAL_BYTE: u32 = 6;
const HOST_VAL_CURRENCY: u32 = 7;
const HOST_VAL_DATE: u32 = 8;
const HOST_VAL_STRING: u32 = 9;
const HOST_VAL_OBJECT: u32 = 10;
const HOST_VAL_NOTHING: u32 = 11;
const HOST_VAL_ARRAY: u32 = 12;
const HOST_VAL_MISSING: u32 = 13;
const HOST_VAL_ERROR: u32 = 14;
const HOST_VAL_ARRAY2D: u32 = 15;
const HOST_VAL_SINGLE: u32 = 16;

const MAX_HOST_ARRAY_DEPTH: usize = 16;
const MAX_HOST_ARRAY_ELEMS: usize = 65_536;

const HOST_ERR_OK: u32 = 0;
const HOST_ERR_DENIED: u32 = 1;
const HOST_ERR_STALE_HANDLE: u32 = 2;
const HOST_ERR_UNKNOWN_ROOT: u32 = 3;
const HOST_ERR_UNKNOWN_MEMBER: u32 = 4;
const HOST_ERR_INVALID_ARGS: u32 = 5;
const HOST_ERR_VBA: u32 = 6;

impl From<HostHandle> for RawHostHandle {
    fn from(h: HostHandle) -> Self {
        Self {
            session_id: h.session_id,
            object_id: h.object_id,
            generation: h.generation,
        }
    }
}

impl From<RawHostHandle> for HostHandle {
    fn from(h: RawHostHandle) -> Self {
        Self {
            session_id: h.session_id,
            object_id: h.object_id,
            generation: h.generation,
        }
    }
}

fn invoke_kind_from_raw(raw: u32) -> Option<InvokeKind> {
    match raw {
        0 => Some(InvokeKind::Method),
        1 => Some(InvokeKind::PropertyGet),
        2 => Some(InvokeKind::PropertyLet),
        3 => Some(InvokeKind::PropertySet),
        _ => None,
    }
}

fn decode_host_array_items(
    arr_data: *const RawHostValue,
    arr_len: u64,
    depth: usize,
) -> Result<Vec<HostValue>, HostError> {
    if depth >= MAX_HOST_ARRAY_DEPTH {
        return Err(HostError::InvalidArgs(
            "host array nesting exceeds limit".to_owned(),
        ));
    }
    if arr_len == 0 {
        return Ok(Vec::new());
    }
    if arr_data.is_null() {
        return Err(HostError::InvalidArgs(
            "host array pointer is NULL".to_owned(),
        ));
    }
    let len = usize::try_from(arr_len)
        .map_err(|_| HostError::InvalidArgs("host array length overflow".to_owned()))?;
    if len > MAX_HOST_ARRAY_ELEMS {
        return Err(HostError::InvalidArgs(
            "host array length exceeds limit".to_owned(),
        ));
    }
    // SAFETY: the C engine guarantees `arr_data` points to `len` readable `RawHostValue`
    // entries for the duration of the callback.
    let elems = unsafe { slice::from_raw_parts(arr_data, len) };
    let mut out = Vec::with_capacity(len);
    for elem in elems {
        out.push(decode_host_value(elem, depth + 1)?);
    }
    Ok(out)
}

fn decode_host_value(raw: &RawHostValue, depth: usize) -> Result<HostValue, HostError> {
    match raw.kind {
        HOST_VAL_EMPTY => Ok(HostValue::Empty),
        HOST_VAL_NULL => Ok(HostValue::Null),
        HOST_VAL_BOOL => Ok(HostValue::Bool(raw.int_val != 0)),
        HOST_VAL_INT => i16::try_from(raw.int_val)
            .map(HostValue::Int)
            .map_err(|_| HostError::InvalidArgs("host Integer out of range".to_owned())),
        HOST_VAL_LONG => i32::try_from(raw.int_val)
            .map(HostValue::Long)
            .map_err(|_| HostError::InvalidArgs("host Long out of range".to_owned())),
        HOST_VAL_DOUBLE => Ok(HostValue::Double(raw.float_val)),
        HOST_VAL_SINGLE =>
        {
            #[allow(clippy::cast_possible_truncation)]
            Ok(HostValue::Single(raw.float_val as f32))
        }
        HOST_VAL_BYTE => u8::try_from(raw.int_val)
            .map(HostValue::Byte)
            .map_err(|_| HostError::InvalidArgs("host Byte out of range".to_owned())),
        HOST_VAL_CURRENCY => Ok(HostValue::Currency(raw.int_val)),
        HOST_VAL_DATE => Ok(HostValue::Date(raw.float_val)),
        HOST_VAL_STRING => {
            if raw.str_len == 0 {
                return Ok(HostValue::String(String::new()));
            }
            if raw.str_data.is_null() {
                return Err(HostError::InvalidArgs(
                    "host string pointer is NULL".to_owned(),
                ));
            }
            let len = usize::try_from(raw.str_len)
                .map_err(|_| HostError::InvalidArgs("host string length overflow".to_owned()))?;
            // SAFETY: the C engine guarantees `str_data` points to `len` readable bytes for the
            // duration of the `invoke` callback.
            let bytes = unsafe { slice::from_raw_parts(raw.str_data, len) };
            let text = std::str::from_utf8(bytes)
                .map_err(|_| HostError::InvalidArgs("host string is not valid UTF-8".to_owned()))?;
            Ok(HostValue::String(text.to_owned()))
        }
        HOST_VAL_OBJECT => Ok(HostValue::Object(HostHandle::from(raw.obj))),
        HOST_VAL_NOTHING => Ok(HostValue::Nothing),
        HOST_VAL_MISSING => Ok(HostValue::Missing),
        HOST_VAL_ERROR => {
            let code = i32::try_from(raw.int_val)
                .map_err(|_| HostError::InvalidArgs("host Error code out of range".to_owned()))?;
            if code == -2_147_352_572 {
                return Err(HostError::InvalidArgs(
                    "reserved DISP_E_PARAMNOTFOUND error code".to_owned(),
                ));
            }
            Ok(HostValue::Error(code))
        }
        HOST_VAL_ARRAY => Ok(HostValue::Array(decode_host_array_items(
            raw.arr_data,
            raw.arr_len,
            depth,
        )?)),
        HOST_VAL_ARRAY2D => {
            let expected = u64::from(raw.arr_rows).saturating_mul(u64::from(raw.arr_cols));
            if expected != raw.arr_len || raw.arr_len > MAX_HOST_ARRAY_ELEMS as u64 {
                return Err(HostError::InvalidArgs(
                    "host 2D array dimensions do not match length or exceed limit".to_owned(),
                ));
            }
            let items = decode_host_array_items(raw.arr_data, raw.arr_len, depth)?;
            Ok(HostValue::Array2D {
                rows: raw.arr_rows,
                cols: raw.arr_cols,
                lower_row: raw.arr_lower_row,
                lower_col: raw.arr_lower_col,
                items,
            })
        }
        other => Err(HostError::InvalidArgs(format!(
            "unknown host value kind {other}"
        ))),
    }
}

/// Pinned buffers backing returned UTF-8 strings and nested `RawHostValue` arrays until the C
/// engine copies them immediately after the callback returns.
#[derive(Default)]
struct ValueScratch {
    bytes: Vec<Box<[u8]>>,
    arrays: Vec<Box<[RawHostValue]>>,
}

impl ValueScratch {
    fn clear(&mut self) {
        self.arrays.clear();
        self.bytes.clear();
    }
}

fn encode_host_array_items(
    items: Vec<HostValue>,
    scratch: &mut ValueScratch,
    depth: usize,
) -> Result<(*const RawHostValue, u64), HostError> {
    if depth >= MAX_HOST_ARRAY_DEPTH {
        return Err(HostError::InvalidArgs(
            "host array nesting exceeds limit".to_owned(),
        ));
    }
    if items.len() > MAX_HOST_ARRAY_ELEMS {
        return Err(HostError::InvalidArgs(
            "host array length exceeds limit".to_owned(),
        ));
    }
    if items.is_empty() {
        return Ok((ptr::null(), 0));
    }
    let mut encoded = Vec::with_capacity(items.len());
    for item in items {
        encoded.push(encode_host_value(item, scratch, depth + 1)?);
    }
    let boxed = encoded.into_boxed_slice();
    let ptr = boxed.as_ptr();
    let len = boxed.len() as u64;
    scratch.arrays.push(boxed);
    Ok((ptr, len))
}

impl RawHostValue {
    const fn zero() -> Self {
        Self {
            kind: HOST_VAL_EMPTY,
            reserved: 0,
            int_val: 0,
            float_val: 0.0,
            str_data: ptr::null(),
            str_len: 0,
            obj: RawHostHandle {
                session_id: 0,
                object_id: 0,
                generation: 0,
            },
            arr_data: ptr::null(),
            arr_len: 0,
            arr_rows: 0,
            arr_cols: 0,
            arr_lower_row: 0,
            arr_lower_col: 0,
        }
    }
}

fn encode_host_value(
    value: HostValue,
    scratch: &mut ValueScratch,
    depth: usize,
) -> Result<RawHostValue, HostError> {
    let mut raw = RawHostValue::zero();
    match value {
        HostValue::Empty => {}
        HostValue::Null => raw.kind = HOST_VAL_NULL,
        HostValue::Bool(b) => {
            raw.kind = HOST_VAL_BOOL;
            raw.int_val = i64::from(b);
        }
        HostValue::Byte(b) => {
            raw.kind = HOST_VAL_BYTE;
            raw.int_val = i64::from(b);
        }
        HostValue::Int(n) => {
            raw.kind = HOST_VAL_INT;
            raw.int_val = i64::from(n);
        }
        HostValue::Long(n) => {
            raw.kind = HOST_VAL_LONG;
            raw.int_val = i64::from(n);
        }
        HostValue::Currency(c) => {
            raw.kind = HOST_VAL_CURRENCY;
            raw.int_val = c;
        }
        HostValue::Date(d) => {
            raw.kind = HOST_VAL_DATE;
            raw.float_val = d;
        }
        HostValue::Single(x) => {
            raw.kind = HOST_VAL_SINGLE;
            raw.float_val = f64::from(x);
        }
        HostValue::Double(x) => {
            raw.kind = HOST_VAL_DOUBLE;
            raw.float_val = x;
        }
        HostValue::String(s) => {
            raw.kind = HOST_VAL_STRING;
            if !s.is_empty() {
                let boxed = s.into_bytes().into_boxed_slice();
                raw.str_data = boxed.as_ptr();
                raw.str_len = boxed.len() as u64;
                scratch.bytes.push(boxed);
            }
        }
        HostValue::Object(h) => {
            raw.kind = HOST_VAL_OBJECT;
            raw.obj = RawHostHandle::from(h);
        }
        HostValue::Nothing => raw.kind = HOST_VAL_NOTHING,
        HostValue::Missing => raw.kind = HOST_VAL_MISSING,
        HostValue::Error(code) => {
            if code == -2_147_352_572 {
                return Err(HostError::InvalidArgs(
                    "reserved DISP_E_PARAMNOTFOUND error code".to_owned(),
                ));
            }
            raw.kind = HOST_VAL_ERROR;
            raw.int_val = i64::from(code);
        }
        HostValue::Array(items) => {
            raw.kind = HOST_VAL_ARRAY;
            (raw.arr_data, raw.arr_len) = encode_host_array_items(items, scratch, depth)?;
        }
        HostValue::Array2D {
            rows,
            cols,
            lower_row,
            lower_col,
            items,
        } => {
            let expected = u64::from(rows).saturating_mul(u64::from(cols));
            if expected != items.len() as u64 {
                return Err(HostError::InvalidArgs(
                    "host 2D array dimensions do not match length".to_owned(),
                ));
            }
            if rows > 0 && i64::from(lower_row) + i64::from(rows) - 1 > i64::from(i32::MAX) {
                return Err(HostError::InvalidArgs(
                    "host 2D array row bounds overflow".to_owned(),
                ));
            }
            if cols > 0 && i64::from(lower_col) + i64::from(cols) - 1 > i64::from(i32::MAX) {
                return Err(HostError::InvalidArgs(
                    "host 2D array column bounds overflow".to_owned(),
                ));
            }
            raw.kind = HOST_VAL_ARRAY2D;
            raw.arr_rows = rows;
            raw.arr_cols = cols;
            raw.arr_lower_row = lower_row;
            raw.arr_lower_col = lower_col;
            (raw.arr_data, raw.arr_len) = encode_host_array_items(items, scratch, depth)?;
        }
    }
    Ok(raw)
}

fn write_host_error(out: *mut RawHostError, err: HostError, scratch: &mut Vec<u8>) -> u32 {
    let (kind, number, message) = match err {
        HostError::Denied(msg) => (HOST_ERR_DENIED, 0, msg),
        HostError::StaleHandle => (HOST_ERR_STALE_HANDLE, 0, String::new()),
        HostError::UnknownRoot(name) => (HOST_ERR_UNKNOWN_ROOT, 0, name),
        HostError::UnknownMember(name) => (HOST_ERR_UNKNOWN_MEMBER, 0, name),
        HostError::InvalidArgs(msg) => (HOST_ERR_INVALID_ARGS, 0, msg),
        HostError::Vba { number, message } => (HOST_ERR_VBA, number, message),
    };
    *scratch = message.into_bytes();
    if !out.is_null() {
        // SAFETY: `out` is a valid aligned writable `RawHostError` supplied by the C engine.
        unsafe {
            *out = RawHostError {
                kind,
                number,
                message: if scratch.is_empty() {
                    ptr::null()
                } else {
                    scratch.as_ptr()
                },
                message_len: scratch.len() as u64,
            };
        }
    }
    kind
}

enum HostOwner<'a> {
    Borrowed(&'a mut (dyn Host + 'a)),
    Owned(Box<dyn Host + 'static>),
}

impl HostOwner<'_> {
    fn as_mut(&mut self) -> &mut dyn Host {
        match self {
            Self::Borrowed(h) => &mut **h,
            Self::Owned(h) => &mut **h,
        }
    }
}

/// Type-erased callback adapter passed as `user_data` to `vb_host`.
///
/// The `val_scratch` and `err_scratch` buffers keep returned UTF-8 bytes and arrays alive until the
/// C engine copies them immediately after the callback returns.
pub(crate) struct HostAdapter<'a> {
    host: HostOwner<'a>,
    val_scratch: ValueScratch,
    err_scratch: Vec<u8>,
}

/// Owns a single heap-allocated `HostAdapter` for `Engine::open_session_with_host` and
/// `Engine::open_office_with_host`. Dropped only after `vb_session_close`.
pub(crate) struct OwnedHost {
    ctx: *mut HostAdapter<'static>,
}

// SAFETY: `Host: Send` and the adapter is only accessed exclusively through `Session` (`&mut self`),
// never concurrently from multiple threads.
unsafe impl Send for OwnedHost {}

impl Drop for OwnedHost {
    fn drop(&mut self) {
        if !self.ctx.is_null() {
            // SAFETY: `self.ctx` was created with `Box::into_raw`, `SessionHandle::drop` calls
            // `vb_session_close` before dropping `OwnedHost`, and no C callback can access it again.
            unsafe { drop(Box::from_raw(self.ctx)) };
            self.ctx = ptr::null_mut();
        }
    }
}

fn write_static_panic_error(out: *mut RawHostError, msg: &'static [u8]) -> u32 {
    if !out.is_null() {
        // SAFETY: `out` is a valid aligned writable `RawHostError` supplied by the C engine.
        unsafe {
            *out = RawHostError {
                kind: HOST_ERR_DENIED,
                number: 0,
                message: msg.as_ptr(),
                message_len: msg.len() as u64,
            };
        }
    }
    HOST_ERR_DENIED
}

unsafe extern "C" fn host_get_root_cb(
    user_data: *mut c_void,
    name: *const u8,
    name_len: usize,
    out_handle: *mut RawHostHandle,
    out_error: *mut RawHostError,
) -> u32 {
    if user_data.is_null() || out_handle.is_null() {
        return HOST_ERR_DENIED;
    }
    let res = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `user_data` points to the live `HostAdapter` for the lifetime of this session/run.
        let adapter = unsafe { &mut *user_data.cast::<HostAdapter<'_>>() };
        let outcome = {
            let name_bytes = if name_len == 0 || name.is_null() {
                &[][..]
            } else {
                // SAFETY: the C engine guarantees `name` has `name_len` readable bytes during the call.
                unsafe { slice::from_raw_parts(name, name_len) }
            };
            match std::str::from_utf8(name_bytes) {
                Ok(name_str) => adapter.host.as_mut().get_root(name_str),
                Err(_) => Err(HostError::InvalidArgs(
                    "root name is not valid UTF-8".to_owned(),
                )),
            }
        };
        match outcome {
            Ok(handle) => {
                // SAFETY: `out_handle` was checked non-null and is supplied by the C engine.
                unsafe { *out_handle = RawHostHandle::from(handle) };
                HOST_ERR_OK
            }
            Err(err) => write_host_error(out_error, err, &mut adapter.err_scratch),
        }
    }));
    res.unwrap_or_else(|_| write_static_panic_error(out_error, b"host get_root callback panicked"))
}

unsafe extern "C" fn host_invoke_cb(
    user_data: *mut c_void,
    receiver: RawHostHandle,
    member: *const u8,
    member_len: usize,
    kind: u32,
    args: *const RawHostValue,
    arg_count: usize,
    out_value: *mut RawHostValue,
    out_error: *mut RawHostError,
) -> u32 {
    if user_data.is_null() || out_value.is_null() {
        return HOST_ERR_DENIED;
    }
    let res = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `user_data` points to the live `HostAdapter` for the lifetime of this session/run.
        let adapter = unsafe { &mut *user_data.cast::<HostAdapter<'_>>() };
        let outcome = (|| {
            let member_bytes = if member_len == 0 || member.is_null() {
                &[][..]
            } else {
                // SAFETY: the C engine guarantees `member` has `member_len` readable bytes.
                unsafe { slice::from_raw_parts(member, member_len) }
            };
            let Ok(member_str) = std::str::from_utf8(member_bytes) else {
                return Err(HostError::InvalidArgs(
                    "member name is not valid UTF-8".to_owned(),
                ));
            };
            let Some(invoke_kind) = invoke_kind_from_raw(kind) else {
                return Err(HostError::InvalidArgs(format!(
                    "unknown invoke kind {kind}"
                )));
            };
            let mut decoded_args = Vec::with_capacity(arg_count);
            if arg_count > 0 {
                if args.is_null() {
                    return Err(HostError::InvalidArgs(
                        "host argument table pointer is NULL".to_owned(),
                    ));
                }
                // SAFETY: the C engine guarantees `args` holds `arg_count` valid `RawHostValue` items.
                let raw_slice = unsafe { slice::from_raw_parts(args, arg_count) };
                for raw in raw_slice {
                    decoded_args.push(decode_host_value(raw, 0)?);
                }
            }
            adapter.host.as_mut().invoke(
                HostHandle::from(receiver),
                member_str,
                invoke_kind,
                &decoded_args,
            )
        })();
        match outcome {
            Ok(value) => {
                adapter.val_scratch.clear();
                match encode_host_value(value, &mut adapter.val_scratch, 0) {
                    Ok(encoded) => {
                        // SAFETY: `out_value` was checked non-null and is supplied by the C engine.
                        unsafe { *out_value = encoded };
                        HOST_ERR_OK
                    }
                    Err(err) => write_host_error(out_error, err, &mut adapter.err_scratch),
                }
            }
            Err(err) => write_host_error(out_error, err, &mut adapter.err_scratch),
        }
    }));
    res.unwrap_or_else(|_| write_static_panic_error(out_error, b"host invoke callback panicked"))
}

unsafe extern "C" fn host_invoke_named_cb(
    user_data: *mut c_void,
    receiver: RawHostHandle,
    member: *const u8,
    member_len: usize,
    kind: u32,
    positional: *const RawHostValue,
    positional_count: usize,
    named: *const RawHostNamedArg,
    named_count: usize,
    out_value: *mut RawHostValue,
    out_error: *mut RawHostError,
) -> u32 {
    if user_data.is_null() || out_value.is_null() {
        return HOST_ERR_DENIED;
    }
    let res = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `user_data` points to the live `HostAdapter` for the lifetime of this session/run.
        let adapter = unsafe { &mut *user_data.cast::<HostAdapter<'_>>() };
        let outcome = (|| {
            let member_bytes = if member_len == 0 || member.is_null() {
                &[][..]
            } else {
                // SAFETY: the C engine guarantees `member` has `member_len` readable bytes.
                unsafe { slice::from_raw_parts(member, member_len) }
            };
            let Ok(member_str) = std::str::from_utf8(member_bytes) else {
                return Err(HostError::InvalidArgs(
                    "member name is not valid UTF-8".to_owned(),
                ));
            };
            let Some(invoke_kind) = invoke_kind_from_raw(kind) else {
                return Err(HostError::InvalidArgs(format!(
                    "unknown invoke kind {kind}"
                )));
            };
            let mut decoded_pos = Vec::with_capacity(positional_count);
            if positional_count > 0 {
                if positional.is_null() {
                    return Err(HostError::InvalidArgs(
                        "host positional argument pointer is NULL".to_owned(),
                    ));
                }
                // SAFETY: the C engine guarantees `positional` has `positional_count` valid entries.
                let raw_slice = unsafe { slice::from_raw_parts(positional, positional_count) };
                for raw in raw_slice {
                    decoded_pos.push(decode_host_value(raw, 0)?);
                }
            }
            let mut decoded_named = Vec::with_capacity(named_count);
            if named_count > 0 {
                if named.is_null() {
                    return Err(HostError::InvalidArgs(
                        "host named argument pointer is NULL".to_owned(),
                    ));
                }
                // SAFETY: the C engine guarantees `named` has `named_count` valid entries.
                let raw_slice = unsafe { slice::from_raw_parts(named, named_count) };
                for raw in raw_slice {
                    let name_bytes = if raw.name_len == 0 || raw.name.is_null() {
                        &[][..]
                    } else {
                        let len = usize::try_from(raw.name_len).map_err(|_| {
                            HostError::InvalidArgs("named argument name length overflow".to_owned())
                        })?;
                        // SAFETY: the C engine guarantees `raw.name` has `len` readable bytes.
                        unsafe { slice::from_raw_parts(raw.name, len) }
                    };
                    let arg_name = std::str::from_utf8(name_bytes).map_err(|_| {
                        HostError::InvalidArgs("named argument name is not valid UTF-8".to_owned())
                    })?;
                    decoded_named.push(NamedArg {
                        name: arg_name,
                        value: decode_host_value(&raw.value, 0)?,
                    });
                }
            }
            adapter.host.as_mut().invoke_named(
                HostHandle::from(receiver),
                member_str,
                invoke_kind,
                &decoded_pos,
                &decoded_named,
            )
        })();
        match outcome {
            Ok(value) => {
                adapter.val_scratch.clear();
                match encode_host_value(value, &mut adapter.val_scratch, 0) {
                    Ok(encoded) => {
                        // SAFETY: `out_value` was checked non-null and is supplied by the C engine.
                        unsafe { *out_value = encoded };
                        HOST_ERR_OK
                    }
                    Err(err) => write_host_error(out_error, err, &mut adapter.err_scratch),
                }
            }
            Err(err) => write_host_error(out_error, err, &mut adapter.err_scratch),
        }
    }));
    res.unwrap_or_else(|_| {
        write_static_panic_error(out_error, b"host invoke_named callback panicked")
    })
}

unsafe extern "C" fn host_release_handle_cb(user_data: *mut c_void, handle: RawHostHandle) {
    if user_data.is_null() {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        // SAFETY: `user_data` points to the live `HostAdapter` for the lifetime of this session/run.
        let adapter = unsafe { &mut *user_data.cast::<HostAdapter<'_>>() };
        adapter
            .host
            .as_mut()
            .release_handle(HostHandle::from(handle));
    }));
}

fn build_raw_modules(modules: &[ModuleSource<'_>]) -> Vec<RawModule> {
    modules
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
        .collect()
}

fn build_raw_roots(roots: &[&str]) -> Vec<RawText> {
    roots
        .iter()
        .map(|r| RawText {
            data: r.as_ptr(),
            len: r.len() as u64,
        })
        .collect()
}

unsafe extern "C" {
    safe fn vb_abi_version() -> u32;
    fn vb_check_utf8(
        name: *const u8,
        name_len: usize,
        source: *const u8,
        source_len: usize,
        limits: *const RawLimits,
    ) -> *mut RawResult;
    fn vb_check_with_options(
        name: *const u8,
        name_len: usize,
        source: *const u8,
        source_len: usize,
        limits: *const RawLimits,
        typelibs: u32,
    ) -> *mut RawResult;
    fn vb_program_info_utf8(
        name: *const u8,
        name_len: usize,
        source: *const u8,
        source_len: usize,
        limits: *const RawLimits,
        typelibs: u32,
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
    fn vb_session_open_with_host_options(
        modules: *const RawModule,
        module_count: usize,
        limits: *const RawLimits,
        host: *const RawHost,
        options: *const RawHostOptions,
        out_session: *mut *mut RawSession,
    ) -> *mut RawResult;
    fn vb_run_with_host_options(
        modules: *const RawModule,
        module_count: usize,
        entry: *const u8,
        entry_len: usize,
        limits: *const RawLimits,
        host: *const RawHost,
        options: *const RawHostOptions,
    ) -> *mut RawResult;
    fn vb_session_open_office_with_host(
        data: *const u8,
        data_len: usize,
        limits: *const RawLimits,
        host: *const RawHost,
        options: *const RawHostOptions,
        out_session: *mut *mut RawSession,
    ) -> *mut RawResult;
    fn vb_run_office_with_host(
        data: *const u8,
        data_len: usize,
        entry: *const u8,
        entry_len: usize,
        limits: *const RawLimits,
        host: *const RawHost,
        options: *const RawHostOptions,
    ) -> *mut RawResult;
    fn vb_session_call(
        session: *mut RawSession,
        entry: *const u8,
        entry_len: usize,
        args: *const RawText,
        arg_count: usize,
    ) -> *mut RawResult;
    fn vb_session_program_info(session: *mut RawSession) -> *mut RawResult;
    fn vb_session_has_listener(
        session: *mut RawSession,
        source: RawHostHandle,
        event_name: *const u8,
        event_name_len: usize,
    ) -> i32;
    fn vb_session_raise_event(
        session: *mut RawSession,
        source: RawHostHandle,
        event_name: *const u8,
        event_name_len: usize,
        args: *const RawHostValue,
        arg_count: usize,
    ) -> *mut RawResult;
    fn vb_session_cancel(session: *mut RawSession);
    fn vb_session_close(session: *mut *mut RawSession);
    fn vb_inspect_office_bytes(data: *const u8, len: usize) -> *mut RawResult;
    fn vb_result_status(result: *const RawResult) -> u32;
    fn vb_result_output_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_output_len(result: *const RawResult) -> usize;
    fn vb_result_diag_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_diag_len(result: *const RawResult) -> usize;
    fn vb_result_error_code_ptr(result: *const RawResult) -> *const u8;
    fn vb_result_error_code_len(result: *const RawResult) -> usize;
    fn vb_result_error_line(result: *const RawResult) -> u32;
    fn vb_result_vba_error_number(result: *const RawResult) -> i32;
    fn vb_result_arg_count(result: *const RawResult) -> usize;
    fn vb_result_arg(result: *const RawResult, index: usize, out_value: *mut RawHostValue) -> i32;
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

    pub(crate) fn check_with_options(
        name: &str,
        source: &[u8],
        limits: &Limits,
        typelibs: u32,
    ) -> Result<Self, Failure> {
        if typelibs == 0 {
            return Self::check(name, source, limits);
        }
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: pointers and lengths come from live borrows read synchronously.
        Self(unsafe {
            vb_check_with_options(
                name.as_ptr(),
                name.len(),
                source.as_ptr(),
                source.len(),
                &raw const raw,
                typelibs,
            )
        })
        .into_success()
    }

    pub(crate) fn program_info(
        name: &str,
        source: &[u8],
        limits: &Limits,
        typelibs: u32,
    ) -> Result<ProgramInfo, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: pointers and lengths come from live borrows read synchronously.
        let handle = Self(unsafe {
            vb_program_info_utf8(
                name.as_ptr(),
                name.len(),
                source.as_ptr(),
                source.len(),
                &raw const raw,
                typelibs,
            )
        })
        .into_success()?;
        parse_program_info_json(&handle.output())
    }

    pub(crate) fn event_output(&self) -> EventOutput {
        // SAFETY: `vb_result_arg_count` accepts any live result.
        let count = unsafe { vb_result_arg_count(self.0) };
        let mut args = Vec::with_capacity(count);
        for i in 0..count {
            let mut raw = RawHostValue::zero();
            // SAFETY: `self.0` is live and `raw` is writable for the duration of this call.
            let ok = unsafe { vb_result_arg(self.0, i, &raw mut raw) };
            if ok == 1
                && let Ok(val) = decode_host_value(&raw, 0)
            {
                args.push(val);
            } else {
                args.push(HostValue::Empty);
            }
        }
        EventOutput {
            output: self.output(),
            args,
        }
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

    pub(crate) fn run_with_host<H: Host>(
        modules: &[ModuleSource<'_>],
        entry: &str,
        limits: &Limits,
        typelibs: u32,
        host: &mut H,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw_limits = RawLimits::from(limits);
        let raw_modules = build_raw_modules(modules);
        let raw_roots = build_raw_roots(host.roots());
        let session_id = host.session_id();
        let mut adapter = HostAdapter {
            host: HostOwner::Borrowed(host),
            val_scratch: ValueScratch::default(),
            err_scratch: Vec::new(),
        };
        let raw_host = RawHost {
            session_id,
            roots: if raw_roots.is_empty() {
                ptr::null()
            } else {
                raw_roots.as_ptr()
            },
            root_count: raw_roots.len() as u64,
            user_data: (&raw mut adapter).cast::<c_void>(),
            get_root: host_get_root_cb,
            invoke: host_invoke_cb,
            release_handle: host_release_handle_cb,
        };
        let raw_options = RawHostOptions {
            typelibs,
            reserved: 0,
            invoke_named: Some(host_invoke_named_cb),
        };
        // SAFETY: all slices, `raw_host`, `raw_options`, and `adapter` remain live and unmoved
        // for the entire synchronous call to `vb_run_with_host_options`.
        Self(unsafe {
            vb_run_with_host_options(
                raw_modules.as_ptr(),
                raw_modules.len(),
                entry.as_ptr(),
                entry.len(),
                &raw const raw_limits,
                &raw const raw_host,
                &raw const raw_options,
            )
        })
        .into_success()
    }

    pub(crate) fn run_office_with_host<H: Host>(
        data: &[u8],
        entry: &str,
        limits: &Limits,
        typelibs: u32,
        host: &mut H,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw_limits = RawLimits::from(limits);
        let raw_roots = build_raw_roots(host.roots());
        let session_id = host.session_id();
        let mut adapter = HostAdapter {
            host: HostOwner::Borrowed(host),
            val_scratch: ValueScratch::default(),
            err_scratch: Vec::new(),
        };
        let raw_host = RawHost {
            session_id,
            roots: if raw_roots.is_empty() {
                ptr::null()
            } else {
                raw_roots.as_ptr()
            },
            root_count: raw_roots.len() as u64,
            user_data: (&raw mut adapter).cast::<c_void>(),
            get_root: host_get_root_cb,
            invoke: host_invoke_cb,
            release_handle: host_release_handle_cb,
        };
        let raw_options = RawHostOptions {
            typelibs,
            reserved: 0,
            invoke_named: Some(host_invoke_named_cb),
        };
        // SAFETY: all slices, `raw_host`, `raw_options`, and `adapter` remain live and unmoved
        // for the entire synchronous call to `vb_run_office_with_host`.
        Self(unsafe {
            vb_run_office_with_host(
                data.as_ptr(),
                data.len(),
                entry.as_ptr(),
                entry.len(),
                &raw const raw_limits,
                &raw const raw_host,
                &raw const raw_options,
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
                output: self.output(),
                error_code: self.error_code(),
                error_line: self.error_line(),
                vba_error_number: self.vba_error_number(),
            }),
        }
    }

    fn error_code(&self) -> Option<String> {
        // SAFETY: both functions accept null and any live result.
        let (data, len) = unsafe {
            (
                vb_result_error_code_ptr(self.0),
                vb_result_error_code_len(self.0),
            )
        };
        (!data.is_null() && len > 0).then(|| self.text(data, len))
    }

    fn error_line(&self) -> Option<u32> {
        // SAFETY: the function accepts null and any live result.
        let line = unsafe { vb_result_error_line(self.0) };
        (line > 0).then_some(line)
    }

    fn vba_error_number(&self) -> Option<i32> {
        // SAFETY: the function accepts null and any live result.
        let number = unsafe { vb_result_vba_error_number(self.0) };
        (number != 0).then_some(number)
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

/// Owns one `vb_session` and closes it on drop before dropping any attached host.
pub(crate) struct SessionHandle {
    raw: *mut RawSession,
    _owned_host: Option<OwnedHost>,
}

// SAFETY: the header lets a session move between threads. It is not `Sync`, and a call borrows it
// exclusively, so no two calls use it at the same time.
unsafe impl Send for SessionHandle {}

impl Drop for SessionHandle {
    fn drop(&mut self) {
        // SAFETY: this owner has the only copy of the handle, no call is in progress, and
        // `_owned_host` is dropped only after `vb_session_close` finishes releasing all handles.
        unsafe { vb_session_close(&raw mut self.raw) }
    }
}

impl SessionHandle {
    pub(crate) fn open(source: &[u8], limits: &Limits) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        // SAFETY: the source pointer and length come from one live slice, which the call only
        // reads, and `out` is a live place that only this call writes.
        Self::receive(None, |out| unsafe {
            vb_session_open(source.as_ptr(), source.len(), &raw const raw, out)
        })
    }

    pub(crate) fn open_project(
        modules: &[ModuleSource<'_>],
        limits: &Limits,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw = RawLimits::from(limits);
        let table = build_raw_modules(modules);
        // SAFETY: the table and every text in it come from live borrows, which the call only
        // reads, and `out` is a live place that only this call writes.
        Self::receive(None, |out| unsafe {
            vb_session_open_project(table.as_ptr(), table.len(), &raw const raw, out)
        })
    }

    pub(crate) fn open_with_host<H: Host + 'static>(
        modules: &[ModuleSource<'_>],
        limits: &Limits,
        typelibs: u32,
        host: H,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw_limits = RawLimits::from(limits);
        let raw_modules = build_raw_modules(modules);
        let session_id = host.session_id();
        let root_names: Vec<String> = host.roots().iter().map(|r| (*r).to_owned()).collect();
        let raw_roots: Vec<RawText> = root_names
            .iter()
            .map(|r| RawText {
                data: r.as_ptr(),
                len: r.len() as u64,
            })
            .collect();
        let ctx = Box::into_raw(Box::new(HostAdapter {
            host: HostOwner::Owned(Box::new(host)),
            val_scratch: ValueScratch::default(),
            err_scratch: Vec::new(),
        }));
        let owned = OwnedHost { ctx };
        let raw_host = RawHost {
            session_id,
            roots: if raw_roots.is_empty() {
                ptr::null()
            } else {
                raw_roots.as_ptr()
            },
            root_count: raw_roots.len() as u64,
            user_data: ctx.cast::<c_void>(),
            get_root: host_get_root_cb,
            invoke: host_invoke_cb,
            release_handle: host_release_handle_cb,
        };
        let raw_options = RawHostOptions {
            typelibs,
            reserved: 0,
            invoke_named: Some(host_invoke_named_cb),
        };
        // SAFETY: `raw_modules`, `raw_roots`, `raw_host`, and `raw_options` stay valid during the
        // open call, and `owned` keeps the single heap-allocated `HostAdapter` alive until after
        // `vb_session_close`.
        Self::receive(Some(owned), |out| unsafe {
            vb_session_open_with_host_options(
                raw_modules.as_ptr(),
                raw_modules.len(),
                &raw const raw_limits,
                &raw const raw_host,
                &raw const raw_options,
                out,
            )
        })
    }

    pub(crate) fn open_office_with_host<H: Host + 'static>(
        data: &[u8],
        limits: &Limits,
        typelibs: u32,
        host: H,
    ) -> Result<Self, Failure> {
        require_abi()?;
        let raw_limits = RawLimits::from(limits);
        let session_id = host.session_id();
        let root_names: Vec<String> = host.roots().iter().map(|r| (*r).to_owned()).collect();
        let raw_roots: Vec<RawText> = root_names
            .iter()
            .map(|r| RawText {
                data: r.as_ptr(),
                len: r.len() as u64,
            })
            .collect();
        let ctx = Box::into_raw(Box::new(HostAdapter {
            host: HostOwner::Owned(Box::new(host)),
            val_scratch: ValueScratch::default(),
            err_scratch: Vec::new(),
        }));
        let owned = OwnedHost { ctx };
        let raw_host = RawHost {
            session_id,
            roots: if raw_roots.is_empty() {
                ptr::null()
            } else {
                raw_roots.as_ptr()
            },
            root_count: raw_roots.len() as u64,
            user_data: ctx.cast::<c_void>(),
            get_root: host_get_root_cb,
            invoke: host_invoke_cb,
            release_handle: host_release_handle_cb,
        };
        let raw_options = RawHostOptions {
            typelibs,
            reserved: 0,
            invoke_named: Some(host_invoke_named_cb),
        };
        // SAFETY: `data`, `raw_roots`, `raw_host`, and `raw_options` stay valid during the open
        // call, and `owned` keeps the single heap-allocated `HostAdapter` alive until after
        // `vb_session_close`.
        Self::receive(Some(owned), |out| unsafe {
            vb_session_open_office_with_host(
                data.as_ptr(),
                data.len(),
                &raw const raw_limits,
                &raw const raw_host,
                &raw const raw_options,
                out,
            )
        })
    }

    /// Takes over what an open function put into its output place.
    fn receive(
        owned_host: Option<OwnedHost>,
        open: impl FnOnce(*mut *mut RawSession) -> *mut RawResult,
    ) -> Result<Self, Failure> {
        let mut raw = ptr::null_mut();
        let result = Handle(open(&raw mut raw));
        // The owner exists before anything can return, so no path loses a session.
        let session = (!raw.is_null()).then_some(Self {
            raw,
            _owned_host: owned_host,
        });
        result.into_success()?;
        session.ok_or_else(|| Failure {
            status: Status::Internal,
            diagnostics: "Visual Blood returned no session\n".to_owned(),
            output: String::new(),
            error_code: None,
            error_line: None,
            vba_error_number: None,
        })
    }

    pub(crate) fn program_info(&mut self) -> Result<ProgramInfo, Failure> {
        // SAFETY: the session is live and borrowed exclusively.
        let handle = Handle(unsafe { vb_session_program_info(self.raw) }).into_success()?;
        parse_program_info_json(&handle.output())
    }

    pub(crate) fn has_listener(&mut self, source: HostHandle, event: &str) -> bool {
        // SAFETY: the session is live and borrowed exclusively; `event` is a live UTF-8 slice.
        unsafe {
            vb_session_has_listener(
                self.raw,
                RawHostHandle::from(source),
                event.as_ptr(),
                event.len(),
            ) == 1
        }
    }

    pub(crate) fn raise_event(
        &mut self,
        source: HostHandle,
        event: &str,
        args: &[HostValue],
    ) -> Result<EventOutput, Failure> {
        let mut scratch = ValueScratch::default();
        let mut raw_args = Vec::with_capacity(args.len());
        for arg in args {
            let encoded =
                encode_host_value(arg.clone(), &mut scratch, 0).map_err(|err| Failure {
                    status: Status::Invalid,
                    diagnostics: format!("{err:?}\n"),
                    output: String::new(),
                    error_code: None,
                    error_line: None,
                    vba_error_number: None,
                })?;
            raw_args.push(encoded);
        }
        let ptr = if raw_args.is_empty() {
            ptr::null()
        } else {
            raw_args.as_ptr()
        };
        // SAFETY: `self.raw` is live and borrowed exclusively; `event`, `raw_args`, and `scratch`
        // stay live for the synchronous call.
        let handle = Handle(unsafe {
            vb_session_raise_event(
                self.raw,
                RawHostHandle::from(source),
                event.as_ptr(),
                event.len(),
                ptr,
                raw_args.len(),
            )
        })
        .into_success()?;
        Ok(handle.event_output())
    }

    pub(crate) fn cancel(&self) {
        // SAFETY: `self.raw` is a live session handle for the lifetime of `&self`.
        unsafe { vb_session_cancel(self.raw) };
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
                self.raw,
                entry.as_ptr(),
                entry.len(),
                table.as_ptr(),
                table.len(),
            )
        })
        .into_success()
    }
}

struct JsonReader<'a> {
    bytes: &'a [u8],
    pos: usize,
}

impl<'a> JsonReader<'a> {
    fn new(input: &'a str) -> Self {
        Self {
            bytes: input.as_bytes(),
            pos: 0,
        }
    }

    fn skip_ws(&mut self) {
        while self
            .bytes
            .get(self.pos)
            .is_some_and(u8::is_ascii_whitespace)
        {
            self.pos += 1;
        }
    }

    fn eat(&mut self, expected: u8) -> bool {
        self.skip_ws();
        if self.bytes.get(self.pos) == Some(&expected) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn read_hex4(&mut self) -> Option<u32> {
        let slice = self.bytes.get(self.pos..self.pos + 4)?;
        let s = std::str::from_utf8(slice).ok()?;
        self.pos += 4;
        u32::from_str_radix(s, 16).ok()
    }

    fn read_string(&mut self) -> Option<String> {
        if !self.eat(b'"') {
            return None;
        }
        let mut out = String::new();
        while let Some(&b) = self.bytes.get(self.pos) {
            self.pos += 1;
            match b {
                b'"' => return Some(out),
                b'\\' => {
                    let esc = *self.bytes.get(self.pos)?;
                    self.pos += 1;
                    match esc {
                        b'"' => out.push('"'),
                        b'\\' => out.push('\\'),
                        b'/' => out.push('/'),
                        b'b' => out.push('\u{0008}'),
                        b'f' => out.push('\u{000C}'),
                        b'n' => out.push('\n'),
                        b'r' => out.push('\r'),
                        b't' => out.push('\t'),
                        b'u' => {
                            let code = self.read_hex4()?;
                            let ch = if (0xD800..=0xDBFF).contains(&code)
                                && self.bytes.get(self.pos..self.pos + 2) == Some(b"\\u")
                            {
                                self.pos += 2;
                                let low = self.read_hex4()?;
                                if !(0xDC00..=0xDFFF).contains(&low) {
                                    return None;
                                }
                                let scalar = 0x10000 + (((code - 0xD800) << 10) | (low - 0xDC00));
                                char::from_u32(scalar)?
                            } else {
                                char::from_u32(code)?
                            };
                            out.push(ch);
                        }
                        _ => return None,
                    }
                }
                _ if b < 0x80 => out.push(char::from(b)),
                _ => {
                    let start = self.pos - 1;
                    let width = if b & 0xE0 == 0xC0 {
                        2
                    } else if b & 0xF0 == 0xE0 {
                        3
                    } else if b & 0xF8 == 0xF0 {
                        4
                    } else {
                        return None;
                    };
                    let end = start + width;
                    let s = std::str::from_utf8(self.bytes.get(start..end)?).ok()?;
                    self.pos = end;
                    out.push_str(s);
                }
            }
        }
        None
    }

    fn read_u32(&mut self) -> Option<u32> {
        self.skip_ws();
        let start = self.pos;
        while self.bytes.get(self.pos).is_some_and(u8::is_ascii_digit) {
            self.pos += 1;
        }
        let s = std::str::from_utf8(self.bytes.get(start..self.pos)?).ok()?;
        s.parse::<u32>().ok()
    }

    fn read_object(
        &mut self,
        mut on_field: impl FnMut(&mut Self, &str) -> Option<()>,
    ) -> Option<()> {
        if !self.eat(b'{') {
            return None;
        }
        if self.eat(b'}') {
            return Some(());
        }
        loop {
            let key = self.read_string()?;
            if !self.eat(b':') {
                return None;
            }
            on_field(self, &key)?;
            if self.eat(b',') {
                continue;
            }
            return self.eat(b'}').then_some(());
        }
    }

    fn read_array<T>(&mut self, mut item: impl FnMut(&mut Self) -> Option<T>) -> Option<Vec<T>> {
        if !self.eat(b'[') {
            return None;
        }
        let mut out = Vec::new();
        if self.eat(b']') {
            return Some(out);
        }
        loop {
            out.push(item(self)?);
            if self.eat(b',') {
                continue;
            }
            return self.eat(b']').then_some(out);
        }
    }
}

fn parse_program_info_json(input: &str) -> Result<ProgramInfo, Failure> {
    let mut info = ProgramInfo::default();
    let mut reader = JsonReader::new(input);
    let parsed = reader.read_object(|r, key| match key {
        "capabilities" => {
            info.capabilities = r.read_array(|ir| {
                let mut kind = String::new();
                let mut module = String::new();
                let mut line = 0u32;
                let mut detail = String::new();
                ir.read_object(|fr, fk| {
                    match fk {
                        "kind" => kind = fr.read_string()?,
                        "module" => module = fr.read_string()?,
                        "line" => line = fr.read_u32()?,
                        "detail" => detail = fr.read_string()?,
                        _ => return None,
                    }
                    Some(())
                })?;
                Some(CapabilityUse {
                    kind,
                    module,
                    line,
                    detail,
                })
            })?;
            Some(())
        }
        "handlers" => {
            info.handlers = r.read_array(|ir| {
                let mut module = String::new();
                let mut source = String::new();
                let mut event = String::new();
                let mut proc_name = String::new();
                ir.read_object(|fr, fk| {
                    match fk {
                        "module" => module = fr.read_string()?,
                        "source" => source = fr.read_string()?,
                        "event" => event = fr.read_string()?,
                        "proc" => proc_name = fr.read_string()?,
                        _ => return None,
                    }
                    Some(())
                })?;
                Some(EventHandlerInfo {
                    module,
                    source,
                    event,
                    proc_name,
                })
            })?;
            Some(())
        }
        "macros" => {
            info.macros = r.read_array(|ir| {
                let mut module = String::new();
                let mut name = String::new();
                ir.read_object(|fr, fk| {
                    match fk {
                        "module" => module = fr.read_string()?,
                        "name" => name = fr.read_string()?,
                        _ => return None,
                    }
                    Some(())
                })?;
                Some(MacroInfo { module, name })
            })?;
            Some(())
        }
        _ => None,
    });
    if parsed.is_some() {
        Ok(info)
    } else {
        Err(Failure {
            status: Status::Internal,
            diagnostics: "invalid ProgramInfo JSON returned by library\n".to_owned(),
            output: String::new(),
            error_code: None,
            error_line: None,
            vba_error_number: None,
        })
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
        output: String::new(),
        error_code: None,
        error_line: None,
        vba_error_number: None,
    })
}

const _: () = assert!(size_of::<RawLimits>() == 56 && size_of::<usize>() == 8);
const _: () = assert!(size_of::<RawModule>() == 40 && size_of::<RawText>() == 16);
const _: () = assert!(size_of::<RawHostHandle>() == 16 && size_of::<RawHostValue>() == 88);
const _: () = assert!(size_of::<RawHostError>() == 24 && size_of::<RawHost>() == 56);
const _: () = assert!(size_of::<RawHostNamedArg>() == 104 && size_of::<RawHostOptions>() == 16);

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
            vb_session_close(&raw mut session.raw);
            vb_session_close(&raw mut session.raw);
        }
        assert!(session.raw.is_null());
        assert_eq!(
            session.call("Main", &[]).err().map(|f| f.status),
            Some(Status::Invalid)
        );
    }
}
