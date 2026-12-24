//! ELIGIBLE_NATIVE object-model extensions: members whose backing engine state already
//! exists (`docs/vba/reference/vba-object-model-high-extension-review.md`), so each test
//! projects real state — unit conversions, Application preferences, `Worksheet.Tab`,
//! sheet navigation, `Range.Text`, `Range.BorderAround`, `Range.InsertIndent`, theme
//! borders, `Window.DisplayFormulas` and `Workbook.FileFormat`.

use gridcraft_engine::{
    Session,
    core::{CellRef, Value as CellValue},
};
use gridcraft_vba::{Action, Bridge, Ide, Mode};
type R = Result<(), Box<dyn std::error::Error>>;
fn session() -> Session {
    let mut s = Session::new();
    s.new_workbook();
    s
}
fn run(s: &mut Session, source: &str) -> R {
    let mut bridge = Bridge::new(s)?;
    let mut ide = Ide::new();
    ide.add_module("Main.bas", source)?;
    bridge.configure(&mut ide)?;
    bridge.dispatch(s, &mut ide, Action::Run)?;
    for _ in 0..20000 {
        bridge.tick(s, &mut ide)?;
        if !matches!(ide.mode(), Mode::Running | Mode::Waiting) {
            break;
        }
    }
    assert_eq!(ide.mode(), Mode::Completed, "{:?}", ide.diagnostics);
    Ok(())
}
fn value(s: &Session, addr: &str) -> CellValue {
    s.doc().unwrap().wb.sheet(0).unwrap().value(CellRef::parse(addr).unwrap())
}
fn number(s: &Session, addr: &str, want: f64) {
    match value(s, addr) {
        CellValue::Number(n) => assert!((n - want).abs() < 1e-9, "{addr}: {n} != {want}"),
        other => panic!("{addr}: expected a number, got {other:?}"),
    }
}
fn boolean(s: &Session, addr: &str, want: bool) {
    assert_eq!(value(s, addr), CellValue::Bool(want), "{addr}");
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn application_conversions_project_excel_points() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Range("A1").Value2 = Application.InchesToPoints(1)
Range("A2").Value2 = Application.InchesToPoints(0.5)
Range("A3").Value2 = Application.CentimetersToPoints(2.54)
Range("A4").Value2 = Application.CentimetersToPoints(1)
End Sub
"#,
    )?;
    number(&s, "A1", 72.0);
    number(&s, "A2", 36.0);
    number(&s, "A3", 72.0);
    number(&s, "A4", 28.3464566929134);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn application_preferences_project_engine_state() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Range("A1").Value2 = Application.DisplayFormulaBar
Application.DisplayFormulaBar = False
Range("A2").Value2 = Application.DisplayFormulaBar
Application.DisplayFormulaBar = True
Range("A3").Value2 = Application.DisplayFormulaBar
Range("A4").Value2 = Application.SheetsInNewWorkbook
Range("A5").Value2 = Len(Application.UserName) > 0
On Error Resume Next
Application.SheetsInNewWorkbook = 4
Range("B1").Value2 = Err.Number
Err.Clear
Application.UserName = "x"
Range("B2").Value2 = Err.Number
Err.Clear
On Error GoTo 0
End Sub
"#,
    )?;
    boolean(&s, "A1", true);
    boolean(&s, "A2", false);
    boolean(&s, "A3", true);
    number(&s, "A4", 1.0);
    boolean(&s, "A5", true);
    number(&s, "B1", 1004.0);
    number(&s, "B2", 1004.0);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn worksheet_tab_projects_color_theme_tint_and_identity() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Dim ws As Worksheet
Dim sheetTab As Excel.Tab
Set ws = ActiveSheet
Set sheetTab = ws.Tab
sheetTab.Color = 255
Range("A1").Value2 = ws.Tab.Color
ws.Tab.ThemeColor = xlThemeColorAccent2
Range("A2").Value2 = ws.Tab.ThemeColor
ws.Tab.TintAndShade = 0.5
Range("A3").Value2 = ws.Tab.TintAndShade
Range("A4").Value2 = ws.Tab.Parent Is ws
Range("A5").Value2 = ws.Tab.Application Is Application
End Sub
"#,
    )?;
    number(&s, "A1", 255.0);
    number(&s, "A2", 6.0);
    number(&s, "A3", 0.5);
    boolean(&s, "A4", true);
    boolean(&s, "A5", true);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn worksheet_navigation_type_and_standard_height() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Dim ws1 As Worksheet, ws2 As Worksheet
Set ws1 = Sheets(1)
Set ws2 = Sheets.Add(After:=Sheets(1))
ws1.Activate
Range("A1").Value2 = ws1.Next Is ws2
Range("A2").Value2 = ws2.Previous Is ws1
Range("A3").Value2 = ws2.Next Is Nothing
Range("A4").Value2 = ws1.Previous Is Nothing
Range("A5").Value2 = ws1.Type
Range("A6").Value2 = ws1.StandardHeight
End Sub
"#,
    )?;
    boolean(&s, "A1", true);
    boolean(&s, "A2", true);
    boolean(&s, "A3", true);
    boolean(&s, "A4", true);
    number(&s, "A5", -4167.0);
    number(&s, "A6", 15.0);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn range_text_projects_formatted_display() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Dim t As Variant
Range("A5").Value2 = 1.5
Range("A5").NumberFormat = "0.00"
t = Range("A5").Text
Range("B1").Value2 = (t = "1.50")
t = Range("A5:C5").Text
Range("B2").Value2 = IsNull(t)
Range("A6").Value2 = 1.5
Range("A6").NumberFormat = "0.00"
t = Range("A5:A6").Text
Range("B3").Value2 = (t = "1.50")
Range("A7").Value2 = 2
t = Range("A5:A7").Text
Range("B4").Value2 = IsNull(t)
t = Range("B9").Text
Range("B5").Value2 = (t = "")
End Sub
"#,
    )?;
    boolean(&s, "B1", true);
    boolean(&s, "B2", true);
    boolean(&s, "B3", true);
    boolean(&s, "B4", true);
    boolean(&s, "B5", true);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn borderaround_draws_perimeter_and_insertindent_moves_level() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Dim r As Range
Set r = Range("B2:C3")
r.BorderAround LineStyle:=xlContinuous, Color:=255
Range("A1").Value2 = r.Borders(xlEdgeTop).LineStyle
Range("A2").Value2 = r.Borders(xlEdgeLeft).LineStyle
Range("A3").Value2 = r.Borders(xlEdgeBottom).LineStyle
Range("A4").Value2 = r.Borders(xlEdgeRight).LineStyle
Range("A5").Value2 = r.Borders(xlEdgeTop).Color
Range("D2").Value2 = "x"
Range("D2").InsertIndent 1
Range("A6").Value2 = Range("D2").IndentLevel
Range("D2").InsertIndent -1
Range("A7").Value2 = Range("D2").IndentLevel
End Sub
"#,
    )?;
    number(&s, "A1", 1.0);
    number(&s, "A2", 1.0);
    number(&s, "A3", 1.0);
    number(&s, "A4", 1.0);
    number(&s, "A5", 255.0);
    number(&s, "A6", 1.0);
    number(&s, "A7", 0.0);
    assert!(!s.doc()?.undo.is_empty());
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn border_theme_color_and_tint_round_trip() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Dim r As Range
Set r = Range("B2")
r.Borders(xlEdgeBottom).ThemeColor = xlThemeColorAccent1
Range("A1").Value2 = r.Borders(xlEdgeBottom).ThemeColor
r.Borders(xlEdgeBottom).TintAndShade = 0.4
Range("A2").Value2 = r.Borders(xlEdgeBottom).TintAndShade
r.Borders.ThemeColor = xlThemeColorDark2
Range("A3").Value2 = r.Borders(xlEdgeLeft).ThemeColor
r.Borders.TintAndShade = -0.25
Range("A4").Value2 = r.Borders(xlEdgeTop).TintAndShade
On Error Resume Next
r.Borders(xlEdgeBottom).TintAndShade = 2
Range("A5").Value2 = Err.Number
Err.Clear
On Error GoTo 0
End Sub
"#,
    )?;
    number(&s, "A1", 5.0);
    number(&s, "A2", 0.4);
    number(&s, "A3", 3.0);
    number(&s, "A4", -0.25);
    number(&s, "A5", 1004.0);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn window_display_formulas_round_trip() -> R {
    let mut s = session();
    run(
        &mut s,
        r#"Option Explicit
Sub Main()
Range("A1").Value2 = ActiveWindow.DisplayFormulas
ActiveWindow.DisplayFormulas = True
Range("A2").Value2 = ActiveWindow.DisplayFormulas
ActiveWindow.DisplayFormulas = False
Range("A3").Value2 = ActiveWindow.DisplayFormulas
End Sub
"#,
    )?;
    boolean(&s, "A1", false);
    boolean(&s, "A2", true);
    boolean(&s, "A3", false);
    Ok(())
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn workbook_fileformat_reports_default_and_saved_kind() -> R {
    let folder = std::env::temp_dir().join(format!("gridcraft-native-ext-{}", std::process::id()));
    std::fs::create_dir_all(&folder)?;
    let path = folder.join("native-ext.xlsm").to_string_lossy().into_owned();
    let mut s = session();
    run(
        &mut s,
        &format!(
            r#"Option Explicit
Sub Main()
Range("A1").Value2 = ThisWorkbook.FileFormat
ThisWorkbook.SaveAs "{path}", xlOpenXMLWorkbookMacroEnabled
Range("A2").Value2 = ThisWorkbook.FileFormat
End Sub
"#,
            path = path.replace('\\', "\\\\").replace('"', "\"\"")
        ),
    )?;
    number(&s, "A1", 51.0);
    number(&s, "A2", 52.0);
    assert_eq!(s.doc()?.path.as_deref(), Some(path.as_str()));
    let _ = std::fs::remove_file(&path);
    let _ = std::fs::remove_dir(&folder);
    Ok(())
}
