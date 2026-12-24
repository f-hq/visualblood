//! Runs the programs of a plan through the crate, for `tools/diff/check_portable_parity.py`.
//! `bindings/c/tests/parity_runner.c` describes the plan and the report.

use std::{env, error::Error, fmt::Write, fs};
use visualblood::{Engine, Failure, Limits, ModuleKind, ModuleSource, Status};

fn hex(bytes: &[u8]) -> String {
    bytes.iter().fold(String::new(), |mut out, byte| {
        let _ = write!(out, "{byte:02x}");
        out
    })
}

/// The exit code of `vb` for a failure.
fn code(status: Status) -> u8 {
    match status {
        Status::Invalid => 3,
        Status::VbaError => 4,
        Status::Limit => 5,
        Status::Unsupported => 6,
        _ => 70,
    }
}

/// What `vb run` writes: the program text, and then the value with a line end unless it has one.
fn run(modules: &[ModuleSource<'_>], entry: &str, instructions: u64) -> Result<String, Failure> {
    let engine = Engine::new(Limits {
        instructions,
        ..Limits::default()
    });
    let output = engine.open_project(modules)?.call(entry, &[])?;
    let mut text = output.printed;
    if let Some(value) = output.value {
        text.push_str(&value.text);
        if !value.text.ends_with('\n') {
            text.push('\n');
        }
    }
    Ok(text)
}

fn main() -> Result<(), Box<dyn Error>> {
    let path = env::args().nth(1).ok_or("usage: parity PLAN")?;
    for line in fs::read_to_string(path)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [name, entry, limit, modules @ ..] = fields.as_slice() else {
            return Err(format!("bad plan line: {line}").into());
        };
        let sources = modules
            .chunks_exact(2)
            .map(|module| fs::read(module[1]))
            .collect::<Result<Vec<_>, _>>()?;
        let project: Vec<ModuleSource<'_>> = modules
            .chunks_exact(2)
            .zip(&sources)
            .map(|(module, source)| ModuleSource {
                name: module[1],
                kind: if module[0] == "class" {
                    ModuleKind::Class
                } else {
                    ModuleKind::Standard
                },
                source,
            })
            .collect();
        let (status, output, diagnostics) = match run(&project, entry, limit.parse()?) {
            Ok(text) => (0, text, String::new()),
            Err(failure) => (code(failure.status), String::new(), failure.diagnostics),
        };
        println!(
            "{name}\t{status}\t{}\t{}",
            hex(output.as_bytes()),
            hex(diagnostics.as_bytes())
        );
    }
    Ok(())
}
