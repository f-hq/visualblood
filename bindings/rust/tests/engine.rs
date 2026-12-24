//! Runs the shared example programs through the public interface.

use std::thread;
use visualblood::{Failure, Limits, Status, check, inspect_office, run};

const HELLO: &[u8] = include_bytes!("../../../tests/examples/hello.bas");
const FIBONACCI: &[u8] = include_bytes!("../../../tests/examples/fibonacci.bas");
const LOOP: &[u8] = b"Sub Main()\nDim i As Long\nFor i = 1 To 1000\nNext\nDebug.Print i\nEnd Sub\n";

fn run_default(source: &[u8]) -> Result<String, Failure> {
    run("t.bas", source, &Limits::default())
}

fn assert_fails<T: std::fmt::Debug>(result: Result<T, Failure>, status: Status, text: &str) {
    let failure = result.expect_err("the call must fail");
    assert_eq!(failure.status, status, "{failure}");
    assert!(failure.to_string().contains(text), "{failure}");
}

#[test]
fn check_accepts_the_examples() {
    for source in [HELLO, FIBONACCI] {
        assert_eq!(check("t.bas", source, &Limits::default()), Ok(()));
    }
}

#[test]
fn run_returns_the_program_output() {
    assert_eq!(run_default(HELLO).as_deref(), Ok("Hello, Visual Blood\n"));
    assert_eq!(run_default(FIBONACCI).as_deref(), Ok("55\n"));
}

#[test]
fn invalid_input_is_refused() {
    assert_fails(run_default(b"'\xC3\x28"), Status::Invalid, "VB0003");
    assert_fails(run_default(b""), Status::Invalid, "VB2100");
    let late_error = b"Sub Main()\nDebug.Print \"hi\"\nx = = 1\nEnd Sub\n";
    assert_fails(run_default(late_error), Status::Invalid, "t.bas:3:5:");
}

#[test]
fn program_failures_keep_their_status() {
    let overflow = b"Sub Main()\nDebug.Print 2147483647 + 1\nEnd Sub\n";
    assert_fails(run_default(overflow), Status::VbaError, "VB4006");
    let unsupported = b"Sub Main()\nOn Error Resume Next\nEnd Sub\n";
    assert_fails(run_default(unsupported), Status::Unsupported, "VB2911");
}

#[test]
fn limits_apply_to_one_call() {
    let few = Limits {
        instructions: 100,
        ..Limits::default()
    };
    assert_fails(run("t.bas", LOOP, &few), Status::Limit, "VB5002");
    let short = Limits {
        source_bytes: 10,
        ..Limits::default()
    };
    assert_fails(check("t.bas", LOOP, &short), Status::Limit, "10 bytes");
    assert_eq!(run_default(LOOP).as_deref(), Ok("1001\n"));
}

#[test]
fn office_files_that_cannot_be_read_are_refused() {
    assert_fails(inspect_office(b""), Status::Invalid, "Zip");
    assert_fails(inspect_office(b"plain text"), Status::Invalid, "Zip");
}

/// `tools/check-c-abi.sh` packs the workbook and passes its path.
#[test]
fn office_modules_are_listed() {
    let path = std::env::var("VISUALBLOOD_TEST_XLSM").expect("run tools/check-c-abi.sh");
    let project = inspect_office(&std::fs::read(path).unwrap()).unwrap();
    assert_eq!(
        project.modules,
        ["ThisWorkbook", "Sheet1", "hello", "fibonacci"]
    );
    assert!(project.notes.contains("SourceOnly"));
}

#[test]
fn threads_run_independently() {
    let threads: Vec<_> = (0..8)
        .map(|_| thread::spawn(|| (0..50).all(|_| run_default(FIBONACCI).as_deref() == Ok("55\n"))))
        .collect();
    assert!(threads.into_iter().all(|t| t.join().unwrap()));
}
