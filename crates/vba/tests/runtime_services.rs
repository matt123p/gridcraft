//! Wall-clock and text-to-date intrinsics with host-injected services.
use gridcraft_engine::Session;
use gridcraft_vba::{Action, Bridge, Ide, Mode};
type R = Result<(), Box<dyn std::error::Error>>;

fn prepare(source: &str) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut session = Session::new();
    session.new_workbook();
    let mut bridge = Bridge::new(&session)?;
    bridge.consent(true);
    let mut ide = Ide::new();
    ide.add_module("Services.bas", source)?;
    bridge.configure(&mut ide)?;
    bridge.dispatch(&mut session, &mut ide, Action::Run)?;
    for _ in 0..1000 {
        bridge.tick(&mut session, &mut ide)?;
        if !matches!(ide.mode(), Mode::Running | Mode::Waiting) {
            break;
        }
    }
    assert_eq!(ide.mode(), Mode::Completed, "{:?}", ide.diagnostics);
    Ok(ide.output().iter().map(|line| line.trim().to_owned()).collect())
}

fn expect(output: &[String], expected: &str) {
    assert!(output.iter().any(|line| line == expected), "expected {expected}, got {output:?}");
}

fn run(source: &str, expected: &[&str]) -> R {
    let output = prepare(source)?;
    for line in expected {
        expect(&output, line);
    }
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn now_and_date_come_from_the_host_clock() -> R {
    run(
        "Sub Main()\nDebug.Print CDbl(Now) >= CDbl(Date)\nDebug.Print CDbl(Now) - CDbl(Date) < 1\nDebug.Print Timer >= 0\nEnd Sub",
        &["True", "True", "True"],
    )
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn datevalue_parses_host_locale_text_against_dateserial() -> R {
    run(
        "Sub Main()\nDebug.Print CLng(DateValue(\"December 23, 2026\")) = CLng(DateSerial(2026, 12, 23))\nDebug.Print CLng(DateValue(\"2026-12-23\")) = CLng(DateSerial(2026, 12, 23))\nEnd Sub",
        &["True", "True"],
    )
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn timevalue_and_cdate_parse_host_text_forms() -> R {
    run(
        "Sub Main()\nDebug.Print Abs(CDbl(TimeValue(\"14:30\")) - 14.5 / 24) < 0.00001\nDebug.Print CDate(\"2026-12-23 14:30\") >= DateSerial(2026, 12, 23)\nEnd Sub",
        &["True", "True"],
    )
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn isnumeric_accepts_host_numeric_text() -> R {
    run(
        "Sub Main()\nDebug.Print IsNumeric(\"123\")\nDebug.Print IsNumeric(\"1.5e2\")\nDebug.Print Not IsNumeric(\"abc\")\nEnd Sub",
        &["True", "True", "True"],
    )
}
