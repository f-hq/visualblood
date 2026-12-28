//! End-to-end Rust `Host` tests including a Word-style document model.

use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex};
use visualblood::{
    Engine, Host, HostError, HostHandle, HostValue, InvokeKind, Limits, ModuleSource, NamedArg,
    Status, TypeLibrary,
};

struct WordRange {
    object_id: u32,
    generation: u32,
    start: usize,
    end: usize,
}

struct WordFont {
    generation: u32,
    range_id: u32,
}

struct MockWordHost {
    session_id: u64,
    doc_generation: u32,
    closed: bool,
    units: Vec<u16>,
    bold: Vec<bool>,
    next_id: u32,
    ranges: HashMap<u32, WordRange>,
    fonts: HashMap<u32, WordFont>,
    live: Arc<Mutex<HashSet<HostHandle>>>,
    double_releases: Arc<Mutex<usize>>,
    seen_values: Vec<HostValue>,
    panic_next: bool,
    forge_foreign: bool,
}

impl MockWordHost {
    fn new(session_id: u64, text: &str) -> Self {
        let mut units: Vec<u16> = text.encode_utf16().collect();
        if units.last() != Some(&0x000D) {
            units.push(0x000D);
        }
        let bold = vec![false; units.len()];
        Self {
            session_id,
            doc_generation: 1,
            closed: false,
            units,
            bold,
            next_id: 2,
            ranges: HashMap::new(),
            fonts: HashMap::new(),
            live: Arc::new(Mutex::new(HashSet::new())),
            double_releases: Arc::new(Mutex::new(0)),
            seen_values: Vec::new(),
            panic_next: false,
            forge_foreign: false,
        }
    }

    fn text(&self) -> String {
        String::from_utf16_lossy(&self.units)
    }

    fn bold_mask(&self) -> String {
        self.bold
            .iter()
            .map(|&b| if b { 'b' } else { '-' })
            .collect()
    }

    fn long_of(v: &HostValue) -> Result<i64, HostError> {
        match v {
            HostValue::Long(n) => Ok(i64::from(*n)),
            HostValue::Int(n) => Ok(i64::from(*n)),
            HostValue::Byte(b) => Ok(i64::from(*b)),
            _ => Err(HostError::Vba {
                number: 13,
                message: "Type mismatch".to_owned(),
            }),
        }
    }

    fn check_handle(&self, receiver: HostHandle) -> Result<(), HostError> {
        if self.closed
            || receiver.session_id != self.session_id
            || receiver.generation != self.doc_generation
        {
            return Err(HostError::StaleHandle);
        }
        Ok(())
    }

    fn replace_range(&mut self, range_id: u32, replacement: &str) -> Result<(), HostError> {
        let r = self.ranges.get(&range_id).ok_or(HostError::StaleHandle)?;
        let (start, end) = (r.start.min(self.units.len()), r.end.min(self.units.len()));
        let rep: Vec<u16> = replacement.encode_utf16().collect();
        let preserve_cr = self.units.last() == Some(&0x000D) && end == self.units.len();
        let rep_end = if preserve_cr && end > 0 && rep.last() != Some(&0x000D) {
            end - 1
        } else {
            end
        };
        let rep_start = start.min(rep_end);
        let inherit = self.bold.get(rep_start).copied().unwrap_or(false);
        self.units.splice(rep_start..rep_end, rep.iter().copied());
        self.bold
            .splice(rep_start..rep_end, std::iter::repeat_n(inherit, rep.len()));
        let new_end = rep_start + rep.len() + (end - rep_end);
        if let Some(rm) = self.ranges.get_mut(&range_id) {
            rm.start = rep_start;
            rm.end = new_end;
        }
        Ok(())
    }

    fn invoke_document(
        &mut self,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if member.eq_ignore_ascii_case("Range") {
            if !matches!(kind, InvokeKind::Method | InvokeKind::PropertyGet) || args.len() != 2 {
                return Err(HostError::InvalidArgs(
                    "Range expects (start, end)".to_owned(),
                ));
            }
            let start = Self::long_of(&args[0])?;
            let end = Self::long_of(&args[1])?;
            let doc_len = i64::try_from(self.units.len()).expect("doc length fits i64");
            if start < 0 || start >= doc_len || end < start || end > doc_len {
                return Err(HostError::Vba {
                    number: 4608,
                    message: "Value out of range".to_owned(),
                });
            }
            let oid = self.next_id;
            self.next_id += 1;
            self.ranges.insert(
                oid,
                WordRange {
                    object_id: oid,
                    generation: self.doc_generation,
                    start: usize::try_from(start).expect("non-negative"),
                    end: usize::try_from(end).expect("non-negative"),
                },
            );
            let h = HostHandle {
                session_id: self.session_id,
                object_id: oid,
                generation: self.doc_generation,
            };
            self.live.lock().unwrap().insert(h);
            return Ok(HostValue::Object(h));
        }
        if member.eq_ignore_ascii_case("Close") && kind == InvokeKind::Method {
            self.closed = true;
            self.doc_generation += 1;
            return Ok(HostValue::Empty);
        }
        if member.eq_ignore_ascii_case("Echo") {
            if let Some(v) = args.first() {
                self.seen_values.push(v.clone());
                return Ok(v.clone());
            }
            return Ok(HostValue::Empty);
        }
        Err(HostError::Denied(format!(
            "denied Document member: {member}"
        )))
    }

    fn invoke_range(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        let r = self
            .ranges
            .get(&receiver.object_id)
            .ok_or(HostError::StaleHandle)?;
        if r.generation != receiver.generation {
            return Err(HostError::StaleHandle);
        }
        let (rid, start, end) = (r.object_id, r.start, r.end);
        if member.eq_ignore_ascii_case("Text") || member.is_empty() {
            return match kind {
                InvokeKind::PropertyGet => {
                    let slice = &self.units[start..end.min(self.units.len())];
                    Ok(HostValue::String(String::from_utf16_lossy(slice)))
                }
                InvokeKind::PropertyLet => {
                    let Some(HostValue::String(text)) = args.first() else {
                        return Err(HostError::InvalidArgs("Text expects String".to_owned()));
                    };
                    self.replace_range(rid, text)?;
                    Ok(HostValue::Empty)
                }
                _ => Err(HostError::InvalidArgs(
                    "invalid access to Range.Text".to_owned(),
                )),
            };
        }
        if member.eq_ignore_ascii_case("Font") && kind == InvokeKind::PropertyGet {
            let oid = self.next_id;
            self.next_id += 1;
            self.fonts.insert(
                oid,
                WordFont {
                    generation: self.doc_generation,
                    range_id: rid,
                },
            );
            let h = HostHandle {
                session_id: self.session_id,
                object_id: oid,
                generation: self.doc_generation,
            };
            self.live.lock().unwrap().insert(h);
            return Ok(HostValue::Object(h));
        }
        Err(HostError::Denied(format!("denied Range member: {member}")))
    }

    fn invoke_font(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        let font = self
            .fonts
            .get(&receiver.object_id)
            .ok_or(HostError::StaleHandle)?;
        if font.generation != receiver.generation {
            return Err(HostError::StaleHandle);
        }
        let range = self
            .ranges
            .get(&font.range_id)
            .ok_or(HostError::StaleHandle)?;
        let (start, end) = (range.start, range.end.min(self.bold.len()));
        if member.eq_ignore_ascii_case("Bold") {
            return match kind {
                InvokeKind::PropertyGet => {
                    let any_true = self.bold[start..end].iter().any(|&b| b);
                    let any_false = self.bold[start..end].iter().any(|&b| !b);
                    let val = if any_true && any_false {
                        9_999_999
                    } else if any_true {
                        -1
                    } else {
                        0
                    };
                    Ok(HostValue::Long(val))
                }
                InvokeKind::PropertyLet => {
                    let flag = match args.first() {
                        Some(HostValue::Bool(b)) => *b,
                        Some(HostValue::Long(n)) => *n != 0,
                        _ => return Err(HostError::InvalidArgs("Bold expects Bool".to_owned())),
                    };
                    for is_bold in &mut self.bold[start..end] {
                        *is_bold = flag;
                    }
                    Ok(HostValue::Empty)
                }
                _ => Err(HostError::InvalidArgs(
                    "invalid access to Font.Bold".to_owned(),
                )),
            };
        }
        Err(HostError::Denied(format!("denied Font member: {member}")))
    }
}

impl Host for MockWordHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["ActiveDocument"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        assert!(!self.panic_next, "boom inside get_root");
        if name.eq_ignore_ascii_case("ActiveDocument") {
            if self.closed {
                return Err(HostError::StaleHandle);
            }
            let sid = if self.forge_foreign {
                self.session_id + 999
            } else {
                self.session_id
            };
            let h = HostHandle {
                session_id: sid,
                object_id: 1,
                generation: self.doc_generation,
            };
            if !self.forge_foreign {
                self.live.lock().unwrap().insert(h);
            }
            return Ok(h);
        }
        Err(HostError::Denied(format!("root not permitted: {name}")))
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        self.check_handle(receiver)?;
        if receiver.object_id == 1 {
            return self.invoke_document(member, kind, args);
        }
        if self.ranges.contains_key(&receiver.object_id) {
            return self.invoke_range(receiver, member, kind, args);
        }
        if self.fonts.contains_key(&receiver.object_id) {
            return self.invoke_font(receiver, member, kind, args);
        }
        Err(HostError::StaleHandle)
    }

    fn release_handle(&mut self, handle: HostHandle) {
        if handle.session_id == self.session_id && handle.object_id != 0 {
            if !self.live.lock().unwrap().remove(&handle) {
                *self.double_releases.lock().unwrap() += 1;
            }
            self.fonts.remove(&handle.object_id);
            let active_ranges: Vec<u32> = self.fonts.values().map(|f| f.range_id).collect();
            if handle.object_id != 1 && !active_ranges.contains(&handle.object_id) {
                self.ranges.remove(&handle.object_id);
            }
        }
    }
}

#[test]
fn word_macro_edits_text_and_bold_and_releases_handles() {
    let source = b"Option Explicit\n\
Public Sub Main()\n\
    Dim part As Object\n\
    Set part = ActiveDocument.Range(0, 5)\n\
    part.Text = \"Done\"\n\
    Set part = ActiveDocument.Range(0, 4)\n\
    part.Font.Bold = True\n\
    Debug.Print ActiveDocument.Range(0, 4).Text & \"|\" & ActiveDocument.Range(0, 4).Font.Bold\n\
End Sub\n";
    let mut host = MockWordHost::new(7, "draft\r");
    let modules = [ModuleSource::standard("Main.bas", source)];
    let out = Engine::default()
        .run_with_host(&modules, "Main", &mut host)
        .unwrap();
    assert_eq!(out.printed, "Done|-1\n");
    assert_eq!(host.text(), "Done\r");
    assert_eq!(host.bold_mask(), "bbbb-");
    assert_eq!(host.live.lock().unwrap().len(), 0);
    assert_eq!(*host.double_releases.lock().unwrap(), 0);
}

#[test]
fn host_vba_error_is_catchable_and_stale_or_denied_stop_the_run() {
    let vba_err = b"Public Sub Main()\n\
On Error Resume Next\n\
ActiveDocument.Range(0, 99).Text = \"x\"\n\
Debug.Print Err.Number & \":\" & Err.Description\n\
End Sub\n";
    let mut host = MockWordHost::new(1, "draft\r");
    let modules = [ModuleSource::standard("Main.bas", vba_err)];
    let out = Engine::default()
        .run_with_host(&modules, "Main", &mut host)
        .unwrap();
    assert_eq!(out.printed, "4608:Value out of range\n");
    assert_eq!(host.live.lock().unwrap().len(), 0);
    assert_eq!(*host.double_releases.lock().unwrap(), 0);

    let stale = b"Public Sub Main()\n\
Dim r As Object\n\
Set r = ActiveDocument.Range(0, 5)\n\
ActiveDocument.Close\n\
On Error Resume Next\n\
r.Text = \"late\"\n\
Debug.Print \"never\"\n\
End Sub\n";
    let mut host = MockWordHost::new(2, "draft\r");
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", stale)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("VB4002"), "{err}");
    assert_eq!(host.live.lock().unwrap().len(), 0);
    assert_eq!(*host.double_releases.lock().unwrap(), 0);

    let denied = b"Public Sub Main()\n\
On Error Resume Next\n\
ActiveDocument.SaveAs \"x.docx\"\n\
Debug.Print \"never\"\n\
End Sub\n";
    let mut host = MockWordHost::new(3, "draft\r");
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", denied)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("VB4001"), "{err}");
    assert_eq!(host.live.lock().unwrap().len(), 0);
    assert_eq!(*host.double_releases.lock().unwrap(), 0);
}

#[test]
fn limit_stop_and_session_drop_release_all_handles() {
    let spin = b"Public Sub Main()\n\
Dim a As Object, b As Object\n\
Set a = ActiveDocument.Range(0, 2)\n\
Set b = ActiveDocument.Range(2, 4)\n\
Do\n\
Loop\n\
End Sub\n";
    let mut host = MockWordHost::new(10, "draft\r");
    let engine = Engine::new(Limits {
        instructions: 5000,
        ..Limits::default()
    });
    let err = engine
        .run_with_host(
            &[ModuleSource::standard("Main.bas", spin)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("VB5002"), "{err}");
    assert_eq!(host.next_id, 4);
    assert_eq!(host.live.lock().unwrap().len(), 0);
    assert_eq!(*host.double_releases.lock().unwrap(), 0);

    let keep = b"Private held As Object\n\
Public Sub Hold()\n\
Set held = ActiveDocument.Range(0, 5)\n\
End Sub\n\
Public Function ReadText() As String\n\
ReadText = held.Text\n\
End Function\n";
    let owned_host = MockWordHost::new(11, "saved\r");
    let live = Arc::clone(&owned_host.live);
    let double_releases = Arc::clone(&owned_host.double_releases);
    let mut session = Engine::default()
        .open_session_with_host(&[ModuleSource::standard("Main.bas", keep)], owned_host)
        .unwrap();
    session.call("Hold", &[]).unwrap();
    let out = session.call("ReadText", &[]).unwrap();
    assert_eq!(out.value.map(|v| v.text).as_deref(), Some("saved"));
    assert!(!live.lock().unwrap().is_empty());
    drop(session);
    assert_eq!(live.lock().unwrap().len(), 0);
    assert_eq!(*double_releases.lock().unwrap(), 0);
}

#[test]
fn forged_handle_missing_root_and_callback_panic_fail_safely() {
    let basic = b"Public Sub Main()\n\
ActiveDocument.Range(0, 1).Text = \"X\"\n\
End Sub\n";
    let mut host = MockWordHost::new(20, "draft\r");
    host.forge_foreign = true;
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", basic)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("VB4002"), "{err}");

    let missing_root = b"Option Explicit\n\
Public Sub Main()\n\
OtherApp.Run\n\
End Sub\n";
    let mut host = MockWordHost::new(21, "draft\r");
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", missing_root)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Invalid);
    assert!(err.to_string().contains("VB2103"), "{err}");

    let mut host = MockWordHost::new(22, "draft\r");
    host.panic_next = true;
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", basic)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("panicked"), "{err}");
}

#[test]
fn all_host_value_variants_round_trip() {
    let source = b"Public Sub Main()\n\
Dim b As Byte, i As Integer, l As Long, c As Currency, dt As Date, d As Double\n\
Dim bl As Boolean, vEmpty, vNull, o As Object\n\
b = 200: i = -42: l = 100000: c = CCur(12.3456): dt = 45000.5: d = 3.25: bl = True\n\
vNull = Null: Set o = Nothing\n\
Debug.Print ActiveDocument.Echo(vEmpty) = Empty\n\
Debug.Print IsNull(ActiveDocument.Echo(vNull))\n\
Debug.Print ActiveDocument.Echo(bl) & \"|\" & ActiveDocument.Echo(b) & \"|\" & ActiveDocument.Echo(i) & \"|\" & ActiveDocument.Echo(l)\n\
Debug.Print ActiveDocument.Echo(c) & \"|\" & CDbl(ActiveDocument.Echo(dt)) & \"|\" & ActiveDocument.Echo(d) & \"|\" & ActiveDocument.Echo(\"hi\")\n\
Debug.Print ActiveDocument.Echo(o) Is Nothing\n\
End Sub\n";
    let mut host = MockWordHost::new(30, "draft\r");
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", source)],
            "Main",
            &mut host,
        )
        .unwrap();
    assert_eq!(
        out.printed,
        "True\nTrue\nTrue|200|-42|100000\n12.3456|45000.5|3.25|hi\nTrue\n"
    );
    assert_eq!(
        host.seen_values,
        vec![
            HostValue::Empty,
            HostValue::Null,
            HostValue::Bool(true),
            HostValue::Byte(200),
            HostValue::Int(-42),
            HostValue::Long(100_000),
            HostValue::Currency(123_456),
            HostValue::Date(45_000.5),
            HostValue::Double(3.25),
            HostValue::String("hi".to_owned()),
            HostValue::Nothing,
        ]
    );
}

struct CreateObjectHost {
    session_id: u64,
    next_id: u32,
    dicts: HashMap<u32, HashMap<String, String>>,
    released: Vec<HostHandle>,
}

impl Host for CreateObjectHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["Scripting.Dictionary"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        if name.eq_ignore_ascii_case("Scripting.Dictionary") {
            let id = self.next_id;
            self.next_id += 1;
            self.dicts.insert(id, HashMap::new());
            return Ok(HostHandle {
                session_id: self.session_id,
                object_id: id,
                generation: 1,
            });
        }
        Err(HostError::Denied(format!("ProgID denied: {name}")))
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        let Some(dict) = self.dicts.get_mut(&receiver.object_id) else {
            return Err(HostError::StaleHandle);
        };
        if member.eq_ignore_ascii_case("Add") && kind == InvokeKind::Method && args.len() == 2 {
            if let (HostValue::String(k), HostValue::String(v)) = (&args[0], &args[1]) {
                dict.insert(k.clone(), v.clone());
                return Ok(HostValue::Empty);
            }
        }
        if member.is_empty() && kind == InvokeKind::PropertyGet && args.len() == 1 {
            if let HostValue::String(k) = &args[0] {
                return Ok(dict
                    .get(k)
                    .cloned()
                    .map_or(HostValue::Empty, HostValue::String));
            }
        }
        Err(HostError::UnknownMember(member.to_owned()))
    }

    fn release_handle(&mut self, handle: HostHandle) {
        self.dicts.remove(&handle.object_id);
        self.released.push(handle);
    }
}

#[test]
fn create_object_routes_through_rust_host_and_denies_shell() {
    let ok_src = b"Public Sub Main()\n\
Dim d\n\
Set d = CreateObject(\"Scripting.Dictionary\")\n\
d.Add \"lang\", \"Visual Blood\"\n\
Debug.Print d(\"lang\")\n\
End Sub\n";
    let mut host = CreateObjectHost {
        session_id: 99,
        next_id: 1,
        dicts: HashMap::new(),
        released: Vec::new(),
    };
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", ok_src)],
            "Main",
            &mut host,
        )
        .unwrap();
    assert_eq!(out.printed, "Visual Blood\n");
    assert_eq!(host.released.len(), 1);
    assert!(host.dicts.is_empty());

    let deny_src = b"Public Sub Main()\n\
On Error Resume Next\n\
Dim x\n\
Set x = CreateObject(\"WScript.Shell\")\n\
Debug.Print \"escaped\"\n\
End Sub\n";
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", deny_src)],
            "Main",
            &mut host,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("VB4001"), "{err}");
    assert!(err.to_string().contains("WScript.Shell"), "{err}");
}

struct WordTypelibHost {
    session_id: u64,
    events: Vec<String>,
    released: Vec<HostHandle>,
}

impl Host for WordTypelibHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["ActiveDocument", "VBA"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        let oid = if name.eq_ignore_ascii_case("ActiveDocument") {
            1
        } else if name.eq_ignore_ascii_case("VBA") {
            2
        } else {
            return Err(HostError::UnknownRoot(name.to_owned()));
        };
        Ok(HostHandle {
            session_id: self.session_id,
            object_id: oid,
            generation: 1,
        })
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if receiver.object_id == 2 && member.eq_ignore_ascii_case("MsgBox") {
            self.events.push(format!("MsgBox({kind:?},{})", args.len()));
            return Ok(HostValue::Long(1));
        }
        Err(HostError::Denied(format!("unexpected invoke: {member}")))
    }

    fn invoke_named(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        positional: &[HostValue],
        named: &[NamedArg<'_>],
    ) -> Result<HostValue, HostError> {
        if receiver.object_id == 1 && member.eq_ignore_ascii_case("SaveAs2") {
            let formatted: Vec<String> = named
                .iter()
                .map(|n| format!("{}:={:?}", n.name, n.value))
                .collect();
            self.events.push(format!(
                "SaveAs2({kind:?},pos={},[{}])",
                positional.len(),
                formatted.join(",")
            ));
            return Ok(HostValue::Empty);
        }
        Err(HostError::Denied(format!(
            "unexpected invoke_named: {member}"
        )))
    }

    fn release_handle(&mut self, handle: HostHandle) {
        self.released.push(handle);
    }
}

#[test]
fn word_typelib_and_named_args_route_through_rust_host() {
    let source = b"Option Explicit\n\
Public Sub Main()\n\
    Dim doc As Word.Document\n\
    Dim rep As WdReplace\n\
    rep = WdReplace.wdReplaceAll\n\
    ActiveDocument.SaveAs2 FileName:=\"report.docx\", FileFormat:=wdFormatXMLDocument\n\
    MsgBox \"done\"\n\
    Debug.Print rep\n\
End Sub\n";
    let mut host = WordTypelibHost {
        session_id: 202,
        events: Vec::new(),
        released: Vec::new(),
    };
    let engine = Engine::default().with_type_library(TypeLibrary::Word);
    let out = engine
        .run_with_host(
            &[ModuleSource::standard("Main.bas", source)],
            "Main",
            &mut host,
        )
        .unwrap();
    assert_eq!(out.printed, "2\n");
    assert_eq!(
        host.events,
        vec![
            "SaveAs2(Method,pos=0,[FileName:=String(\"report.docx\"),FileFormat:=Long(12)])",
            "MsgBox(PropertyGet,1)",
        ]
    );
    assert_eq!(host.released.len(), 2);
}

struct ArrayAndInputHost {
    session_id: u64,
    sum_seen: Option<i64>,
    input_seen: bool,
    released: Vec<HostHandle>,
}

impl Host for ArrayAndInputHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["Items", "VBA", "ThisWorkbook", "Sheet1"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        let oid = if name.eq_ignore_ascii_case("Items") {
            1
        } else if name.eq_ignore_ascii_case("VBA") {
            2
        } else if name.eq_ignore_ascii_case("ThisWorkbook") {
            3
        } else if name.eq_ignore_ascii_case("Sheet1") {
            4
        } else {
            return Err(HostError::UnknownRoot(name.to_owned()));
        };
        Ok(HostHandle {
            session_id: self.session_id,
            object_id: oid,
            generation: 1,
        })
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if receiver.object_id == 1 && member.eq_ignore_ascii_case("_NewEnum") {
            return Ok(HostValue::Array(vec![
                HostValue::String("x".to_owned()),
                HostValue::String("y".to_owned()),
                HostValue::String("z".to_owned()),
            ]));
        }
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("Sum")
            && let [HostValue::Array(items)] = args
        {
            let mut total = 0i64;
            for item in items {
                match item {
                    HostValue::Long(n) => total += i64::from(*n),
                    HostValue::Int(n) => total += i64::from(*n),
                    _ => return Err(HostError::InvalidArgs("expected number".to_owned())),
                }
            }
            self.sum_seen = Some(total);
            return Ok(HostValue::Long(i32::try_from(total).expect("fits i32")));
        }
        if receiver.object_id == 2 && member.eq_ignore_ascii_case("InputBox") {
            self.input_seen = true;
            return Ok(HostValue::String("Bob".to_owned()));
        }
        Err(HostError::Denied(format!("unexpected call: {member}")))
    }

    fn release_handle(&mut self, handle: HostHandle) {
        self.released.push(handle);
    }
}

#[test]
fn host_array_foreach_inputbox_excel_typelib_and_office_runners() {
    let excel_src = b"Option Explicit\n\
Sub Main()\n\
    Dim ws As Excel.Worksheet\n\
    Dim d As XlDirection\n\
    d = xlUp\n\
End Sub\n";
    assert!(Engine::default().check("e.bas", excel_src).is_err());
    Engine::default()
        .with_type_library(TypeLibrary::Excel)
        .check("e.bas", excel_src)
        .unwrap();

    let word_src = b"Option Explicit\n\
Sub Main()\n\
    Dim doc As Word.Document\n\
    Dim fmt As WdSaveFormat\n\
    fmt = wdFormatXMLDocument\n\
End Sub\n";
    Engine::default()
        .with_type_library(TypeLibrary::Word)
        .with_type_library(TypeLibrary::Excel)
        .check("w.bas", word_src)
        .unwrap();

    let src = b"Option Explicit\n\
Public Sub Main()\n\
    Dim it, s As String, nm As String, a(2) As Long\n\
    For Each it In Items\n\
        s = s & it\n\
    Next\n\
    a(0) = 10: a(1) = 20: a(2) = 30\n\
    nm = InputBox(\"Who?\")\n\
    Debug.Print s & \"|\" & Items.Sum(a) & \"|\" & nm\n\
End Sub\n";
    let mut host = ArrayAndInputHost {
        session_id: 303,
        sum_seen: None,
        input_seen: false,
        released: Vec::new(),
    };
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", src)],
            "Main",
            &mut host,
        )
        .unwrap();
    assert_eq!(out.printed, "xyz|60|Bob\n");
    assert_eq!(host.sum_seen, Some(60));
    assert!(host.input_seen);
    assert_eq!(host.released.len(), 3);

    if let Ok(xlsm_path) = std::env::var("VISUALBLOOD_TEST_XLSM") {
        let data = std::fs::read(xlsm_path).unwrap();
        let mut h_run = ArrayAndInputHost {
            session_id: 304,
            sum_seen: None,
            input_seen: false,
            released: Vec::new(),
        };
        let out_run = Engine::default()
            .run_office_with_host(&data, "Hello.Main", &mut h_run)
            .unwrap();
        assert_eq!(out_run.printed, "Hello, Visual Blood\n");

        let h_sess = ArrayAndInputHost {
            session_id: 305,
            sum_seen: None,
            input_seen: false,
            released: Vec::new(),
        };
        let mut session = Engine::default()
            .open_office_with_host(&data, h_sess)
            .unwrap();
        let out_sess = session.call("Fibonacci.Main", &[]).unwrap();
        assert_eq!(out_sess.printed, "55\n");
    }
}

#[derive(Default)]
struct PanicHost {
    session_id: u64,
    panic_invoke: bool,
    panic_named: bool,
    panic_release: bool,
    released: usize,
}

impl Host for PanicHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["Obj"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        if name.eq_ignore_ascii_case("Obj") {
            return Ok(HostHandle {
                session_id: self.session_id,
                object_id: 1,
                generation: 1,
            });
        }
        Err(HostError::UnknownRoot(name.to_owned()))
    }

    fn invoke(
        &mut self,
        _receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        _args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        assert!(!self.panic_invoke, "panic in invoke: {member}");
        if member.eq_ignore_ascii_case("DeepArray") {
            let mut val = HostValue::Long(1);
            for _ in 0..20 {
                val = HostValue::Array(vec![val]);
            }
            return Ok(val);
        }
        Ok(HostValue::Empty)
    }

    fn invoke_named(
        &mut self,
        _receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        _positional: &[HostValue],
        _named: &[NamedArg<'_>],
    ) -> Result<HostValue, HostError> {
        assert!(!self.panic_named, "panic in invoke_named: {member}");
        Ok(HostValue::Empty)
    }

    fn release_handle(&mut self, _handle: HostHandle) {
        self.released += 1;
        assert!(!self.panic_release, "panic in release_handle");
    }
}

#[test]
fn combined_typelibs_preserve_word_and_excel_globals_across_engine_methods() {
    let both_globals = b"Option Explicit\n\
Sub Main()\n\
    Dim d As Word.Document\n\
    Dim ws As Excel.Worksheet\n\
    Set d = ActiveDocument\n\
    Set ws = ActiveSheet\n\
End Sub\n";
    let eng = Engine::default()
        .with_type_library(TypeLibrary::Word)
        .with_type_library(TypeLibrary::Excel);
    eng.check("both.bas", both_globals).unwrap();

    let both_types = b"Option Explicit\n\
Public Sub Main()\n\
    Dim d As Word.Document\n\
    Dim ws As Excel.Worksheet\n\
    Debug.Print wdFormatXMLDocument & \",\" & xlUp\n\
End Sub\n";
    assert!(Engine::default().run("both.bas", both_types).is_err());
    assert_eq!(eng.run("both.bas", both_types).unwrap(), "12,-4162\n");
    assert_eq!(
        eng.run_entry(both_types, "Main").unwrap().printed,
        "12,-4162\n"
    );
    let mut sess = eng.open_session(both_types).unwrap();
    assert_eq!(sess.call("Main", &[]).unwrap().printed, "12,-4162\n");
    drop(sess);
    let mut proj = eng
        .open_project(&[ModuleSource::standard("Main.bas", both_types)])
        .unwrap();
    assert_eq!(proj.call("Main", &[]).unwrap().printed, "12,-4162\n");
}

#[test]
fn callback_panics_in_invoke_named_and_release_are_contained() {
    let call_src = b"Public Sub Main()\nObj.Ping\nEnd Sub\n";
    let mut h_inv = PanicHost {
        session_id: 501,
        panic_invoke: true,
        ..PanicHost::default()
    };
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", call_src)],
            "Main",
            &mut h_inv,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("panicked"), "{err}");
    assert_eq!(h_inv.released, 1);

    let named_src = b"Public Sub Main()\nObj.Ping Foo:=1\nEnd Sub\n";
    let mut h_named = PanicHost {
        session_id: 502,
        panic_named: true,
        ..PanicHost::default()
    };
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", named_src)],
            "Main",
            &mut h_named,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Limit);
    assert!(err.to_string().contains("panicked"), "{err}");
    assert_eq!(h_named.released, 1);

    let mut h_rel = PanicHost {
        session_id: 503,
        panic_release: true,
        ..PanicHost::default()
    };
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", call_src)],
            "Main",
            &mut h_rel,
        )
        .unwrap();
    assert_eq!(out.printed, "");
    assert_eq!(h_rel.released, 1);

    let deep_src = b"Public Sub Main()\nDim v\nOn Error Resume Next\nv = Obj.DeepArray\nDebug.Print Err.Number\nEnd Sub\n";
    let mut h_deep = PanicHost {
        session_id: 504,
        ..PanicHost::default()
    };
    let err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", deep_src)],
            "Main",
            &mut h_deep,
        )
        .unwrap_err();
    assert_eq!(err.status, Status::Unsupported);
    assert!(err.to_string().contains("VB4003"), "{err}");
    assert_eq!(h_deep.released, 1);
}

struct AlphaHost {
    session_id: u64,
    saw_missing: bool,
    pings: u64,
    released: usize,
}

impl Host for AlphaHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["Doc"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        if name.eq_ignore_ascii_case("Doc") {
            return Ok(HostHandle {
                session_id: self.session_id,
                object_id: 1,
                generation: 1,
            });
        }
        Err(HostError::UnknownRoot(name.to_owned()))
    }

    fn invoke(
        &mut self,
        _receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if member.eq_ignore_ascii_case("Opt") {
            if matches!(
                args,
                [
                    HostValue::Int(1) | HostValue::Long(1),
                    HostValue::Missing,
                    HostValue::Int(3) | HostValue::Long(3),
                ]
            ) {
                self.saw_missing = true;
                return Ok(HostValue::Missing);
            }
            return Err(HostError::InvalidArgs("expected Missing".to_owned()));
        }
        if member.eq_ignore_ascii_case("Ping") {
            self.pings += 1;
            return Ok(HostValue::Long(
                i32::try_from(self.pings).expect("pings fit i32"),
            ));
        }
        if member.eq_ignore_ascii_case("CustomErr") {
            return Err(HostError::Vba {
                number: 4608,
                message: "Out of range".to_owned(),
            });
        }
        Err(HostError::Denied(member.to_owned()))
    }

    fn release_handle(&mut self, _handle: HostHandle) {
        self.released += 1;
    }
}

#[test]
fn alpha_abi_missing_limits_structured_errors_and_cancel() {
    let parse_err = Engine::default()
        .run("p.bas", b"Sub Main()\nDim x As Long\nx = = 1\nEnd Sub\n")
        .unwrap_err();
    assert_eq!(parse_err.error_code.as_deref(), Some("VB2001"));
    assert_eq!(parse_err.error_line, Some(3));
    assert_eq!(parse_err.vba_error_number, None);

    let ovf_err = Engine::default()
        .run(
            "o.bas",
            b"Sub Main()\nDebug.Print 2147483647 + 1\nEnd Sub\n",
        )
        .unwrap_err();
    assert_eq!(ovf_err.error_code.as_deref(), Some("VB4006"));
    assert_eq!(ovf_err.error_line, Some(2));
    assert_eq!(ovf_err.vba_error_number, Some(6));

    let missing_src =
        b"Public Sub Main()\nDim v\nv = Doc.Opt(1, , 3)\nDebug.Print IsMissing(v)\nEnd Sub\n";
    let mut h = AlphaHost {
        session_id: 601,
        saw_missing: false,
        pings: 0,
        released: 0,
    };
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", missing_src)],
            "Main",
            &mut h,
        )
        .unwrap();
    assert_eq!(out.printed, "True\n");
    assert!(h.saw_missing);
    assert_eq!(h.released, 1);

    let custom_err = Engine::default()
        .run_with_host(
            &[ModuleSource::standard(
                "Main.bas",
                b"Public Sub Main()\nDoc.CustomErr\nEnd Sub\n",
            )],
            "Main",
            &mut h,
        )
        .unwrap_err();
    assert_eq!(custom_err.error_code.as_deref(), Some("VB4999"));
    assert_eq!(custom_err.vba_error_number, Some(4608));

    let ping_src =
        b"Public Sub Main()\nDim i As Long, d As Object\nSet d = Doc\nFor i = 1 To 1100\nd.Ping\nNext\nEnd Sub\n";
    let mut h_lim = AlphaHost {
        session_id: 602,
        saw_missing: false,
        pings: 0,
        released: 0,
    };
    let err_lim = Engine::new(Limits {
        max_host_requests: 5,
        ..Limits::default()
    })
    .run_with_host(
        &[ModuleSource::standard("Main.bas", ping_src)],
        "Main",
        &mut h_lim,
    )
    .unwrap_err();
    assert_eq!(err_lim.error_code.as_deref(), Some("VB5006"));

    let mut h_big = AlphaHost {
        session_id: 603,
        saw_missing: false,
        pings: 0,
        released: 0,
    };
    Engine::new(Limits {
        max_host_requests: 1200,
        ..Limits::default()
    })
    .run_with_host(
        &[ModuleSource::standard("Main.bas", ping_src)],
        "Main",
        &mut h_big,
    )
    .unwrap();
    assert_eq!(h_big.pings, 1100);

    let h_sess = AlphaHost {
        session_id: 604,
        saw_missing: false,
        pings: 0,
        released: 0,
    };
    let mut sess = Engine::default()
        .open_session_with_host(&[ModuleSource::standard("Main.bas", ping_src)], h_sess)
        .unwrap();
    sess.cancel();
    let cancel_err = sess.call("Main", &[]).unwrap_err();
    assert_eq!(cancel_err.status, Status::Limit);
    assert_eq!(cancel_err.error_code.as_deref(), Some("VB5004"));
}

const WORD_EVENT_DOCM_B64: &str = "\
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
SwUGAAAAAAUABQBEAQAAKwcAAAAA";

fn decode_b64(input: &str) -> Vec<u8> {
    let mut table = [255u8; 256];
    for (i, b) in b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
        .iter()
        .enumerate()
    {
        table[*b as usize] = u8::try_from(i).expect("index fits u8");
    }
    let mut out = Vec::new();
    let mut buf = 0u32;
    let mut bits = 0u32;
    for b in input.bytes() {
        if b.is_ascii_whitespace() || b == b'=' {
            continue;
        }
        let v = table[b as usize];
        assert_ne!(v, 255, "bad base64 byte");
        buf = (buf << 6) | u32::from(v);
        bits += 6;
        if bits >= 8 {
            bits -= 8;
            out.push(((buf >> bits) & 0xFF) as u8);
        }
    }
    out
}

struct WordEventHost {
    session_id: u64,
    live: Arc<Mutex<HashSet<u32>>>,
}

impl Host for WordEventHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["ThisDocument", "ActiveDocument", "Application"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        let oid = if name.eq_ignore_ascii_case("ThisDocument")
            || name.eq_ignore_ascii_case("ActiveDocument")
        {
            1
        } else if name.eq_ignore_ascii_case("Application") {
            2
        } else {
            return Err(HostError::UnknownRoot(name.to_owned()));
        };
        self.live.lock().unwrap().insert(oid);
        Ok(HostHandle {
            session_id: self.session_id,
            object_id: oid,
            generation: 1,
        })
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        _kind: InvokeKind,
        _args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if receiver.object_id == 1 && member.eq_ignore_ascii_case("Name") {
            return Ok(HostValue::String("Spec.docm".to_owned()));
        }
        Err(HostError::Denied(member.to_owned()))
    }

    fn release_handle(&mut self, handle: HostHandle) {
        self.live.lock().unwrap().remove(&handle.object_id);
    }
}

#[test]
fn docm_host_type_events_byref_cancel_and_program_info() {
    let info = Engine::default()
        .program_info(
            "cap.bas",
            b"Public Sub Greet()\n  Debug.Print Now\nEnd Sub\nPublic Sub DoFile()\n  Open \"a.txt\" For Input As #1\nEnd Sub\n",
        )
        .unwrap();
    assert!(info.capabilities.iter().any(|c| c.kind == "Clock"));
    assert!(info.capabilities.iter().any(|c| c.kind == "FileSystem"));
    assert_eq!(info.macros.len(), 2);

    let docm = decode_b64(WORD_EVENT_DOCM_B64);
    let live = Arc::new(Mutex::new(HashSet::new()));
    let host = WordEventHost {
        session_id: 777,
        live: Arc::clone(&live),
    };
    let mut sess = Engine::default()
        .with_type_library(TypeLibrary::Word)
        .open_office_with_host(&docm, host)
        .unwrap();

    let sinfo = sess.program_info().unwrap();
    assert_eq!(sinfo.handlers.len(), 2);
    assert!(
        sinfo
            .handlers
            .iter()
            .any(|h| h.source == "Word.Document" && h.event == "Open")
    );
    assert!(
        sinfo
            .handlers
            .iter()
            .any(|h| h.event == "DocumentBeforeSave")
    );

    let doc_h = HostHandle {
        session_id: 777,
        object_id: 1,
        generation: 1,
    };
    let app_h = HostHandle {
        session_id: 777,
        object_id: 2,
        generation: 1,
    };

    assert!(sess.has_listener(doc_h, "Open"));
    assert!(!sess.has_listener(doc_h, "UnknownEvent"));

    let id_out = sess.call("ThisDocument.CheckIdentity", &[]).unwrap();
    assert_eq!(id_out.printed, "Spec.docm|True\n");

    let open_ev = sess.raise_event(doc_h, "Open", &[]).unwrap();
    assert_eq!(open_ev.output, "opened\n");

    sess.call("ThisDocument.Hook", &[]).unwrap();
    assert!(sess.has_listener(app_h, "DocumentBeforeSave"));
    let save_ev = sess
        .raise_event(
            app_h,
            "DocumentBeforeSave",
            &[
                HostValue::Object(doc_h),
                HostValue::Bool(false),
                HostValue::Bool(false),
            ],
        )
        .unwrap();
    assert_eq!(save_ev.output, "before-save\n");
    assert_eq!(save_ev.args.len(), 3);
    assert_eq!(save_ev.args[2], HostValue::Bool(true));

    drop(sess);
    assert!(live.lock().unwrap().is_empty());
}

struct MatrixHost {
    session_id: u64,
    written_matrix: Option<HostValue>,
    written_error: Option<HostValue>,
    live: HashSet<u32>,
}

impl Host for MatrixHost {
    fn session_id(&self) -> u64 {
        self.session_id
    }

    fn roots(&self) -> &[&str] {
        &["Sheet"]
    }

    fn get_root(&mut self, name: &str) -> Result<HostHandle, HostError> {
        if name.eq_ignore_ascii_case("Sheet") {
            self.live.insert(1);
            return Ok(HostHandle {
                session_id: self.session_id,
                object_id: 1,
                generation: 1,
            });
        }
        Err(HostError::UnknownRoot(name.to_owned()))
    }

    fn invoke(
        &mut self,
        receiver: HostHandle,
        member: &str,
        kind: InvokeKind,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("Matrix")
            && kind == InvokeKind::PropertyGet
        {
            return Ok(HostValue::Array2D {
                rows: 2,
                cols: 2,
                lower_row: 2,
                lower_col: -1,
                items: vec![
                    HostValue::Long(10),
                    HostValue::Error(2042),
                    HostValue::String("ok".to_owned()),
                    HostValue::Bool(true),
                ],
            });
        }
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("Matrix")
            && kind == InvokeKind::PropertyLet
            && args.len() == 1
        {
            self.written_matrix = Some(args[0].clone());
            return Ok(HostValue::Empty);
        }
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("CellErr")
            && kind == InvokeKind::PropertyLet
            && args.len() == 1
        {
            self.written_error = Some(args[0].clone());
            return Ok(HostValue::Empty);
        }
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("FontSize")
            && kind == InvokeKind::PropertyGet
        {
            return Ok(HostValue::Single(12.5));
        }
        if receiver.object_id == 1
            && member.eq_ignore_ascii_case("FontSize")
            && kind == InvokeKind::PropertyLet
            && args.len() == 1
        {
            assert_eq!(args[0], HostValue::Single(14.25));
            return Ok(HostValue::Empty);
        }
        Err(HostError::UnknownMember(member.to_owned()))
    }

    fn release_handle(&mut self, handle: HostHandle) {
        self.live.remove(&handle.object_id);
    }
}

#[test]
fn host_value_error_and_array2d_round_trip_in_rust() {
    let src = b"Option Explicit\n\
Public Sub Main()\n\
  Dim m As Variant\n\
  m = Sheet.Matrix\n\
  Debug.Print LBound(m, 1) & \":\" & UBound(m, 1) & \",\" & LBound(m, 2) & \":\" & UBound(m, 2)\n\
  Debug.Print m(2, -1) & \"|\" & IsError(m(2, 0)) & \"|\" & CStr(m(2, 0)) & \"|\" & m(3, -1)\n\
  Dim fs As Variant: fs = Sheet.FontSize\n\
  Debug.Print VarType(fs) & \"|\" & CStr(fs)\n\
  Dim s As Single: s = 14.25!\n\
  Sheet.FontSize = s\n\
  Dim out(1 To 2, 1 To 2) As Variant\n\
  out(1, 1) = 77: out(1, 2) = CVErr(2007): out(2, 1) = \"hi\": out(2, 2) = False\n\
  Sheet.Matrix = out\n\
  Sheet.CellErr = CVErr(2042)\n\
End Sub\n";
    let mut host = MatrixHost {
        session_id: 808,
        written_matrix: None,
        written_error: None,
        live: HashSet::new(),
    };
    let out = Engine::default()
        .run_with_host(
            &[ModuleSource::standard("Main.bas", src)],
            "Main",
            &mut host,
        )
        .unwrap();
    assert_eq!(out.printed, "2:3,-1:0\n10|True|Error 2042|ok\n4|12.5\n");
    assert_eq!(host.written_error, Some(HostValue::Error(2042)));
    assert_eq!(
        host.written_matrix,
        Some(HostValue::Array2D {
            rows: 2,
            cols: 2,
            lower_row: 1,
            lower_col: 1,
            items: vec![
                HostValue::Int(77),
                HostValue::Error(2007),
                HostValue::String("hi".to_owned()),
                HostValue::Bool(false),
            ],
        })
    );
    assert!(host.live.is_empty());
}
