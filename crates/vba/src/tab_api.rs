//! Sheet tabs backed by the native sheet tab color.
use super::features::{Feature, reads};
use super::format_api::{ole, theme_index, theme_number};
use super::objects::{arguments, required};
use super::{Bridge, HostCall, HostResult, InvokeKind, Object, Session, Value, failure};
use gridcraft_engine::model::Color;
use serde_json::json;

impl Bridge {
    pub(crate) fn tab_api(&mut self, s: &mut Session, o: &Object, c: &HostCall) -> Option<HostResult<Value>> {
        if let Object::Sheet(sheet) = o
            && c.member.eq_ignore_ascii_case("Tab")
            && reads(c)
        {
            return Some(if c.arguments.is_empty() {
                self.feature(Feature::new("Tab", Some(*sheet)))
            } else {
                self.tab_dispatch(s, *sheet, c)
            });
        }
        let Object::Feature(f) = o else {
            return None;
        };
        if f.kind != "Tab" {
            return None;
        }
        let sheet = f.sheet?;
        Some(self.tab_dispatch(s, sheet, c))
    }
    fn tab_dispatch(&mut self, s: &mut Session, sheet: usize, c: &HostCall) -> HostResult<Value> {
        let m = c.member.to_ascii_lowercase();
        if reads(c) {
            arguments(c, &[])?;
            let sh = s
                .doc()
                .map_err(|e| failure(91, e.to_string()))?
                .wb
                .sheet(sheet)
                .ok_or_else(|| failure(91, "worksheet gone"))?;
            return match m.as_str() {
                "parent" => self.intern(Object::Sheet(sheet)),
                "application" => self.intern(Object::Application),
                "color" => match sh.tab_color {
                    Some(color) => ole(color, s),
                    None => Ok(Value::Long(-4142)),
                },
                "themecolor" => match sh.tab_color {
                    Some(Color::Theme(i, _)) => Ok(Value::Long(theme_number(i))),
                    _ => Err(failure(1004, "color has no theme identity")),
                },
                "tintandshade" => Ok(Value::Double(match sh.tab_color {
                    Some(Color::Theme(_, t)) => f64::from(t) / 1000.0,
                    _ => 0.0,
                })),
                _ => Err(failure(438, "Tab member has no native state")),
            };
        }
        if c.kind != InvokeKind::Let {
            return Err(failure(13, "tab property requires Let"));
        }
        let args = arguments(c, &["Value"])?;
        let value = required(&args, 0)?;
        let current = s
            .doc()
            .map_err(|e| failure(91, e.to_string()))?
            .wb
            .sheet(sheet)
            .ok_or_else(|| failure(91, "worksheet gone"))?
            .tab_color;
        let color = match m.as_str() {
            "color" => {
                if matches!(value, Value::Long(-4142)) {
                    Ok(json!("none"))
                } else {
                    let n = u32::try_from(super::objects::numeric_index(value)?)
                        .ok()
                        .filter(|n| *n <= 0xffffff)
                        .ok_or_else(|| failure(1004, "invalid RGB color"))?;
                    Ok(json!(format!("#{:02X}{:02X}{:02X}", n & 255, (n >> 8) & 255, (n >> 16) & 255)))
                }
            }
            "themecolor" => {
                let idx = theme_index(super::objects::numeric_index(value)?)?;
                let tint = match current {
                    Some(Color::Theme(_, t)) => f64::from(t) / 1000.0,
                    _ => 0.0,
                };
                Ok(json!({"theme": idx, "tint": tint}))
            }
            "tintandshade" => {
                let tint = super::format_api::number(value)?;
                if !(-1.0..=1.0).contains(&tint) {
                    return Err(failure(1004, "invalid tint"));
                }
                let Some(Color::Theme(i, _)) = current else {
                    return Err(failure(1004, "color has no theme identity"));
                };
                Ok(json!({"theme": i, "tint": tint}))
            }
            _ => return Err(failure(438, "Tab member has no native write")),
        }?;
        s.execute("sheet.tabColor", json!({"sheet": sheet, "color": color}))
            .map_err(|e| failure(1004, e.to_string()))?;
        Ok(Value::Empty)
    }
}

pub(crate) fn descriptors() -> Vec<super::MemberDescriptor> {
    [
        ("Worksheet", "Tab", "Property Get Tab() As Tab"),
        ("Tab", "Parent", "Property Get Parent() As Worksheet"),
        ("Tab", "Application", "Property Get Application() As Application"),
        ("Tab", "Color", "Property Color As Variant"),
        ("Tab", "ThemeColor", "Property ThemeColor As Variant"),
        ("Tab", "TintAndShade", "Property TintAndShade As Variant"),
    ]
    .into_iter()
    .map(|(owner, name, signature)| super::MemberDescriptor {
        owner,
        name,
        signature,
        availability: super::MemberAvailability::Implemented,
        implementation_symbol: "crates/vba/src/tab_api.rs::Bridge::tab_api",
    })
    .collect()
}
