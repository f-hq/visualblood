//! Runs the shared example programs through the public interface.

use std::thread;
use visualblood::{
    Engine, Failure, Limits, ModuleKind, ModuleSource, Output, Session, Status, Value, ValueKind,
    inspect_office,
};

const HELLO: &[u8] = include_bytes!("../../../tests/examples/hello.bas");
const FIBONACCI: &[u8] = include_bytes!("../../../tests/examples/fibonacci.bas");
const LOOP: &[u8] = b"Sub Main()\nDim i As Long\nFor i = 1 To 1000\nNext\nDebug.Print i\nEnd Sub\n";

fn run_default(source: &[u8]) -> Result<String, Failure> {
    Engine::default().run("t.bas", source)
}

fn assert_fails<T: std::fmt::Debug>(result: Result<T, Failure>, status: Status, text: &str) {
    let failure = result.expect_err("the call must fail");
    assert_eq!(failure.status, status, "{failure}");
    assert!(failure.to_string().contains(text), "{failure}");
}

#[test]
fn check_accepts_the_examples() {
    for source in [HELLO, FIBONACCI] {
        assert_eq!(Engine::default().check("t.bas", source), Ok(()));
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
    let unsupported = b"Sub Main()\nOpen \"a\" For Input As #1\nEnd Sub\n";
    assert_fails(run_default(unsupported), Status::Unsupported, "VB2911");
}

#[test]
fn limits_apply_to_one_call() {
    let few = Limits {
        instructions: 100,
        ..Limits::default()
    };
    assert_fails(Engine::new(few).run("t.bas", LOOP), Status::Limit, "VB5002");
    let short = Limits {
        source_bytes: 10,
        ..Limits::default()
    };
    assert_fails(
        Engine::new(short).check("t.bas", LOOP),
        Status::Limit,
        "10 bytes",
    );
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

// ---- Entries, sessions and projects ----

const PROBES: &[u8] = include_bytes!("../../../tests/probes/VbaProbes.bas");

const COUNTER: &[u8] = b"Private count As Long
Public Function Add(ByVal n As Long) As Long
count = count + n
Add = count
End Function
Public Function Same(ByVal s As String) As String
Same = s
End Function
Public Sub Fail(ByVal n As Long)
count = count + 1
Debug.Print 1 \\ n
End Sub
Public Sub Spin()
Do
Loop
End Sub
";

const STACK_BAS: &[u8] = b"Attribute VB_Name = \"Shop\"
Option Explicit
Public Const FIRST_PRICE As Long = 10
Public Trace As String
Private shelf As Item
Public Sub Stock(ByVal label As String)
Set shelf = New Item
shelf.Label = label
End Sub
Public Function Price(ByVal rise As Long) As Long
shelf.Price = shelf.Price + rise
Price = shelf.Price
End Function
Public Sub Pair()
Set shelf.Partner = New Item
shelf.Partner.Label = \"partner\"
End Sub
Public Sub Clear()
Set shelf = Nothing
End Sub
Public Function Log() As String
Log = Trace
End Function
";

const ITEM_CLS: &[u8] = b"VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = \"Item\"
Option Explicit
Public Label As String
Private mPrice As Long
Private mPartner As Item
Private Sub Class_Initialize()
mPrice = FIRST_PRICE
Trace = Trace & \"new \"
End Sub
Private Sub Class_Terminate()
Trace = Trace & \"end:\" & Label & \" \"
End Sub
Public Property Get Price() As Long
Price = mPrice
End Property
Public Property Let Price(ByVal n As Long)
mPrice = n
End Property
Public Property Get Partner() As Item
Set Partner = mPartner
End Property
Public Property Set Partner(ByVal other As Item)
Set mPartner = other
End Property
";

fn returned(kind: ValueKind, text: &str) -> Output {
    Output {
        printed: String::new(),
        value: Some(Value {
            kind,
            text: text.to_owned(),
        }),
    }
}

fn long(n: i32) -> Output {
    returned(ValueKind::Long, &n.to_string())
}

fn counter() -> Session {
    Engine::default().open_session(COUNTER).unwrap()
}

/// `tools/check-c-abi.sh` writes what Excel returned and passes the path.
#[test]
fn the_probes_match_excel() {
    let path = std::env::var("VISUALBLOOD_TEST_PROBES").expect("run tools/check-c-abi.sh");
    let rows = std::fs::read_to_string(path).unwrap();
    assert_eq!(rows.lines().count(), 12);
    let output = Engine::default().run_entry(PROBES, "VbaProbes.ProbeReport");
    assert_eq!(output, Ok(returned(ValueKind::String, &rows)));
}

#[test]
fn an_entry_gives_text_and_value_apart() {
    let engine = Engine::default();
    let source = b"Function F() As Integer\nDebug.Print \"p\"\nF = 7\nEnd Function\nSub S()\nEnd Sub\nFunction N()\nN = Null\nEnd Function\n";
    let output = engine.run_entry(source, "F").unwrap();
    assert_eq!(output.printed, "p\n");
    assert_eq!(output.value, returned(ValueKind::Integer, "7").value);
    assert_eq!(engine.run_entry(source, "S"), Ok(Output::default()));
    assert_eq!(
        engine.run_entry(source, "N"),
        Ok(returned(ValueKind::Null, "Null"))
    );
    assert_fails(
        engine.run_entry(source, "Missing"),
        Status::Invalid,
        "no procedure 'Missing'",
    );
}

#[test]
fn a_session_keeps_its_variables() {
    let (mut one, mut two) = (counter(), counter());
    assert_eq!(one.call("Add", &["5"]), Ok(long(5)));
    assert_eq!(one.call("module.Add", &["7"]), Ok(long(12)));
    assert_eq!(two.call("Add", &["1"]), Ok(long(1)));
    drop(one);
    assert_eq!(two.call("Add", &["1"]), Ok(long(2)));
    for text in ["", "a\"b\r\n\0", "Gr\u{f6}\u{df}e \u{8840}"] {
        assert_eq!(
            two.call("Same", &[text]),
            Ok(returned(ValueKind::String, text))
        );
    }
}

#[test]
fn an_error_keeps_the_session_and_a_stop_ends_it() {
    let engine = Engine::new(Limits {
        instructions: 5000,
        ..Limits::default()
    });
    let mut session = engine.open_session(COUNTER).unwrap();
    assert_fails(session.call("Fail", &["0"]), Status::VbaError, "[run/");
    assert_fails(
        session.call("Add", &["many"]),
        Status::Invalid,
        "argument 1",
    );
    assert_fails(session.call("Add", &[]), Status::Invalid, "has parameters");
    assert_fails(session.call("Add", &["1"; 61]), Status::Limit, "count 61");
    assert_eq!(session.call("Add", &["1"]), Ok(long(2)));
    assert_fails(session.call("Spin", &[]), Status::Limit, "VB5002");
    assert_fails(session.call("Add", &["1"]), Status::Limit, "VB5005");
}

#[test]
fn a_project_runs_its_classes() {
    let modules = [
        ModuleSource::standard("Shop.bas", STACK_BAS),
        ModuleSource::class("Item.cls", ITEM_CLS),
    ];
    let mut session = Engine::default().open_project(&modules).unwrap();
    session.call("Shop.Stock", &["a"]).unwrap();
    assert_eq!(session.call("Price", &["5"]), Ok(long(15)));
    assert_eq!(session.call("Price", &["5"]), Ok(long(20)));
    session.call("Pair", &[]).unwrap();
    session.call("Stock", &["b"]).unwrap();
    session.call("Clear", &[]).unwrap();
    assert_eq!(
        session.call("Log", &[]),
        Ok(returned(
            ValueKind::String,
            "new new new end:a end:partner end:b "
        ))
    );
    assert_fails(session.call("Price", &["1"]), Status::VbaError, "Shop.bas:");
}

#[test]
fn a_project_that_does_not_compile_opens_nothing() {
    let engine = Engine::default();
    let broken = ModuleSource {
        name: "Bad.cls",
        kind: ModuleKind::Class,
        source: b"x = = 1\n",
    };
    assert_fails(
        engine.open_project(&[broken]),
        Status::Invalid,
        "Bad.cls:1:",
    );
    assert_fails(engine.open_project(&[]), Status::Invalid, "VB2133");
    assert_fails(
        engine.open_session(b"x = = 1\n"),
        Status::Invalid,
        "module:1:",
    );
}

#[test]
fn sessions_end_in_any_order_and_on_any_thread() {
    let mut sessions: Vec<Session> = (0..20).map(|_| counter()).collect();
    for i in [19, 0, 9, 4] {
        drop(sessions.remove(i.min(sessions.len() - 1)));
    }
    let threads: Vec<_> = sessions
        .into_iter()
        .map(|mut session| {
            thread::spawn(move || (1..=200).all(|n| session.call("Add", &["1"]) == Ok(long(n))))
        })
        .collect();
    assert!(threads.into_iter().all(|t| t.join().unwrap()));
}

#[test]
fn a_panic_in_the_caller_still_ends_the_session() {
    let result = thread::spawn(|| {
        let mut session = counter();
        session.call("Add", &["1"]).unwrap();
        panic!("on purpose");
    })
    .join();
    assert!(result.is_err());
    assert_eq!(counter().call("Add", &["1"]), Ok(long(1)));
}
