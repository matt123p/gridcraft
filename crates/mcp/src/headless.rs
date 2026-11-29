//! An in-process engine session that answers the engine-level control-channel methods itself.

use gridcraft_engine::{Session, Target};
use serde_json::{Value, json};

use crate::backend::Backend;

/// Error for methods that need a window.
pub(crate) const NO_UI: &str = "no UI in headless mode: start the app with `gridcraft --control 7979` and run the MCP server \
with `gridcraft-cli mcp --connect 7979`";

/// Headless backend: a [`Session`] with one blank workbook to start with.
pub struct Headless {
    pub session: Session,
    #[cfg(feature = "vba")]
    vba: gridcraft_vba::HeadlessVba,
}

impl Default for Headless {
    fn default() -> Self {
        Self::new()
    }
}

impl Headless {
    /// A session with a blank workbook (`Book1`) open.
    pub fn new() -> Self {
        let mut session = Session::new();
        session.new_workbook();
        Self::with_session(session)
    }

    /// A session wrapping an existing one (e.g. with a file already open).
    pub fn with_session(session: Session) -> Self {
        Self {
            session,
            #[cfg(feature = "vba")]
            vba: gridcraft_vba::HeadlessVba::default(),
        }
    }

    /// Execute a command in this session, including any configured workbook extensions.
    pub fn execute(&mut self, target: Target, id: &str, params: Value) -> Result<Value, String> {
        #[cfg(feature = "vba")]
        if id.starts_with("vba.") {
            let result = self.session.with_target(target, |session| self.vba.execute(session, id, &params));
            self.session.take_ui_requests();
            return result.map_err(|error| error.to_string())?.map_err(|error| error.to_string());
        }
        // Programmatic calls never open dialogs; anything a command queued for a UI is dropped.
        self.session.execute_headless_in(target, id, params).map_err(|e| e.to_string())
    }

    pub fn command_info(&self) -> Vec<gridcraft_engine::cmd::CommandInfo> {
        let commands = self.session.commands();
        #[cfg(feature = "vba")]
        let commands = commands.into_iter().chain(self.vba.commands(&self.session)).collect();
        commands
    }

    fn commands(&self, params: &Value) -> Value {
        let q = params.get("search").and_then(Value::as_str).map(str::to_ascii_lowercase);
        let list: Vec<Value> = self
            .command_info()
            .into_iter()
            .filter(|c| {
                q.as_ref().is_none_or(|q| {
                    c.id.to_ascii_lowercase().contains(q.as_str())
                        || c.label.to_ascii_lowercase().contains(q.as_str())
                        || c.menu.iter().any(|m| m.to_ascii_lowercase().contains(q.as_str()))
                })
            })
            .map(|c| serde_json::to_value(c).unwrap_or_default())
            .collect();
        Value::Array(list)
    }
}

impl Backend for Headless {
    fn call(&mut self, method: &str, params: Value) -> Result<Value, String> {
        let params = if params.is_null() { json!({}) } else { params };
        match method {
            "ping" => Ok(json!("pong")),
            "engine.execute" => {
                let id = params.get("command").and_then(Value::as_str).ok_or("engine.execute: missing `command`")?.to_string();
                let p = params.get("params").cloned().unwrap_or_else(|| json!({}));
                if !(p.is_object() || p.is_null()) {
                    return Err(format!("engine.execute: `params` of `{id}` must be an object"));
                }
                let target = Target::from_json(&params).map_err(|e| e.to_string())?;
                self.execute(target, &id, p)
            }
            "engine.commands" => Ok(self.commands(&params)),
            "engine.journal" => Ok(Value::Array(self.session.journal.iter().map(|(id, p)| json!({"command": id, "params": p})).collect())),
            m if m.starts_with("ui.") || m.starts_with("app.screenshot") => Err(format!("{m}: {NO_UI}")),
            // Read-only engine methods (`document.inspect`, `sheet.read`, `cell.get`, …) are
            // commands with the same id.
            // Their params may name a `window` or `doc` to act in, except for the window commands,
            // whose own params those are.
            m if gridcraft_engine::find_command(m).is_some() => {
                if gridcraft_engine::windows::is_window_command(m) {
                    return self.execute(Target::Active, m, params);
                }
                let target = Target::from_json(&params).map_err(|e| e.to_string())?;
                let mut params = params;
                if let Some(o) = params.as_object_mut() {
                    o.remove("window");
                    o.remove("doc");
                }
                self.execute(target, m, params)
            }
            other => Err(format!("unknown method `{other}`")),
        }
    }

    fn has_ui(&self) -> bool {
        false
    }

    fn describe(&self) -> String {
        "headless (in-process engine, no window)".to_string()
    }
}
