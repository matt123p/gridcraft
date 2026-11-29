//! Workbook-bound VBA project state shared by GUI and headless hosts.

use gridcraft_engine::{Session, cmd::CommandInfo, io::ScriptSandbox};
use serde_json::{Value as Json, json};

use crate::{Action, Bridge, Ide, Mode, Result, diagnostic, worksheet::Project};

pub struct WorkbookProject {
    pub ide: Ide,
    pub bridge: Bridge,
}

impl WorkbookProject {
    pub fn open(session: &Session, params: &Json) -> Result<Self> {
        let bridge = Bridge::new(session)?;
        let doc = session.doc().map_err(diagnostic)?;
        let source = match params.get("source") {
            None => None,
            Some(Json::String(source)) => Some(source.as_str()),
            Some(_) => return Err(diagnostic("source must be VBA text")),
        };
        let import = params.get("project").and_then(Json::as_bool).unwrap_or(false);
        let stored = if source.is_none() && !import { Project::read(&doc.wb)? } else { None };
        let mut ide = if let Some(stored) = stored {
            stored.ide(&bridge)?
        } else if import || (source.is_none() && doc.wb.vba_project.is_some()) {
            bridge.import_project(session)?
        } else {
            let mut ide = Ide::new();
            ide.add_module("Module1.bas", source.unwrap_or("Option Explicit\n"))?;
            ide
        };
        ide.title = format!("VBAProject ({})", doc.title);
        bridge.configure_document(&mut ide, &doc.wb)?;
        let mut project = Self { ide, bridge };
        if let Some(entry) = params.get("entry").and_then(Json::as_str) {
            project.navigate(entry)?;
        }
        Ok(project)
    }

    pub fn navigate(&mut self, entry: &str) -> Result<()> {
        for (index, module) in self.ide.modules.iter_mut().enumerate() {
            if let Some(procedure) = module.procedures.iter().find(|p| p.name.eq_ignore_ascii_case(entry)) {
                self.ide.active = index;
                module.caret = procedure.start;
                self.ide.entry = procedure.name.clone();
                return Ok(());
            }
        }
        Err(diagnostic("No such VBA procedure"))
    }

    pub fn status(&self) -> Json {
        json!({
            "mode": self.ide.mode().label(),
            "output": self.ide.output(),
            "diagnostics": self.ide.diagnostics.iter().map(ToString::to_string).collect::<Vec<_>>(),
        })
    }

    pub fn entries(&self) -> Result<Json> {
        Ok(json!(
            Project::ide_entries(&self.ide)?
                .into_iter()
                .map(|entry| { json!({"name":entry.name,"signature":entry.signature,"function":entry.function}) })
                .collect::<Vec<_>>()
        ))
    }

    pub fn select_sub(&mut self, params: &Json) -> Result<()> {
        let entry = params.get("entry").and_then(Json::as_str).ok_or_else(|| diagnostic("entry is required"))?;
        if !Project::ide_entries(&self.ide)?.iter().any(|e| !e.function && e.name.eq_ignore_ascii_case(entry)) {
            return Err(diagnostic("Select a public Sub with no parameters."));
        }
        if matches!(self.ide.mode(), Mode::Running | Mode::Waiting | Mode::Break | Mode::Stale) {
            return Err(diagnostic("Finish or reset the current macro first."));
        }
        // Match the compiler's entry name without navigating to an unrelated
        // private procedure with the same name in another module.
        self.ide.entry = entry.into();
        Ok(())
    }

    pub fn dispatch(&mut self, session: &mut Session, action: Action, params: &Json) -> Result<()> {
        if let Some(entry) = params.get("entry") {
            self.ide.entry = entry.as_str().ok_or_else(|| diagnostic("entry must be a procedure name"))?.into();
        }
        self.bridge.dispatch(session, &mut self.ide, action)
    }

    pub fn tick(&mut self, session: &mut Session, lifecycle: bool) -> Result<()> {
        if lifecycle { self.bridge.tick_lifecycle(session, &mut self.ide) } else { self.bridge.tick(session, &mut self.ide) }
    }
}

/// Schedules the workbook project synchronously for callers without a GUI event loop.
#[derive(Default)]
pub struct HeadlessVba {
    project: Option<WorkbookProject>,
    consent: bool,
}

impl HeadlessVba {
    pub fn commands(&self, session: &Session) -> Vec<CommandInfo> {
        let open = self.project.as_ref().is_some_and(|project| project.bridge.current(session));
        [
            ("vba.open", "Open VBA Project", "{source?: string, project?: bool, entry?: string}", session.active().is_some()),
            ("vba.compile", "Compile VBA", "{entry?: string}", open),
            ("vba.entries", "VBA Procedures", "{}", open),
            ("vba.trust", "VBA Consent", "{allow: bool}", open),
            ("vba.run", "Run VBA", "{entry?: string}", open && self.consent),
            ("vba.invoke", "Run Public VBA Sub", "{entry: string}", open && self.consent),
            ("vba.status", "VBA Status", "{}", open),
            ("vba.close", "Close VBA Project", "{discard?: bool}", open),
        ]
        .into_iter()
        .map(|(id, label, params, enabled)| CommandInfo {
            id,
            label,
            params,
            enabled,
            menu: vec![],
            shortcut: None,
            shortcut_mac: None,
            disabled_reason: None,
        })
        .collect()
    }

    pub fn execute(&mut self, session: &mut Session, id: &str, params: &Json) -> Result<Json> {
        // The host can act on the in-memory workbook. VBA-initiated path I/O is
        // refused even when the enclosing CLI invocation has opened a file.
        let _sandbox = ScriptSandbox::enter();
        if self.project.as_ref().is_some_and(|project| session.document(project.bridge.document()).is_none()) {
            self.project = None;
            self.consent = false;
        }
        if id == "vba.open" {
            match params.get("separateWindow") {
                None | Some(Json::Bool(false)) => {}
                Some(Json::Bool(true)) => return Err(diagnostic("A separate VBA window requires a desktop host.")),
                Some(_) => return Err(diagnostic("separateWindow must be true or false")),
            }
            if let Some(project) = &mut self.project {
                if !project.bridge.current(session) || params.get("source").is_some() || params.get("project").and_then(Json::as_bool) == Some(true) {
                    return Err(diagnostic("Close the existing VBA project before opening another."));
                }
                if let Some(entry) = params.get("entry").and_then(Json::as_str) {
                    project.navigate(entry)?;
                }
                return Ok(project.status());
            }
            self.project = Some(WorkbookProject::open(session, params)?);
            return Ok(json!({"opened":true,"executed":false}));
        }
        let project = self.project.as_mut().ok_or_else(|| diagnostic("VBA project is not open"))?;
        if !project.bridge.current(session) {
            return Err(diagnostic("VBA project belongs to another workbook."));
        }
        match id {
            "vba.entries" => project.entries(),
            "vba.status" => Ok(project.status()),
            "vba.compile" => {
                project.dispatch(session, Action::Compile, params)?;
                Ok(project.status())
            }
            "vba.trust" => {
                self.consent = params.get("allow").and_then(Json::as_bool).ok_or_else(|| diagnostic("allow must be true or false"))?;
                project.bridge.consent(self.consent);
                Ok(Json::Null)
            }
            "vba.run" | "vba.invoke" => {
                if !self.consent {
                    return Err(diagnostic("VBA requires explicit consent for this workbook"));
                }
                let run_params = if id == "vba.invoke" {
                    project.select_sub(params)?;
                    &Json::Null
                } else {
                    params
                };
                project.dispatch(session, Action::Run, run_params)?;
                run_to_completion(project, session)
            }
            "vba.close" => {
                let discard = params.get("discard").and_then(Json::as_bool).unwrap_or(false);
                project.bridge.close(session, &mut project.ide, discard)?;
                self.project = None;
                self.consent = false;
                Ok(Json::Null)
            }
            _ => Err(diagnostic(format!("unknown headless VBA command {id}"))),
        }
    }
}

fn run_to_completion(project: &mut WorkbookProject, session: &mut Session) -> Result<Json> {
    loop {
        if let Err(error) = project.tick(session, false) {
            if project.ide.enabled(Action::Reset) {
                project.bridge.dispatch(session, &mut project.ide, Action::Reset)?;
            } else {
                project.bridge.finish(session)?;
            }
            return Err(error);
        }
        match project.ide.mode() {
            Mode::Running => {}
            Mode::Completed if !project.bridge.pending_events.is_empty() => {}
            Mode::Completed => return Ok(project.status()),
            Mode::Failed => return Err(project.ide.diagnostics.first().cloned().unwrap_or_else(|| diagnostic("VBA execution failed"))),
            mode => {
                project.bridge.dispatch(session, &mut project.ide, Action::Reset)?;
                return Err(diagnostic(format!("VBA cannot finish headlessly in {} mode", mode.label())));
            }
        }
    }
}
