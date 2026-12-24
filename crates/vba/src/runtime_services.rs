//! Host-owned clock and date-conversion services injected into tiny-vba sessions.
//!
//! The VM never reads ambient time or OS locale state; the embedding supplies
//! both through the runtime service seams. `HostClock` derives an OLE
//! Automation Date serial from the wall clock; `HostDateConversion` parses the
//! invariant English/Gregorian forms Excel accepts for text-to-date coercion.

use std::time::{SystemTime, UNIX_EPOCH};
use vba_runtime::{ClockService, DateConversionService, Result as RuntimeResult};
use vba_values::VbaString;

pub(crate) const HOST_CLOCK_ID: &str = "gridcraft-host-clock";
pub(crate) const HOST_DATE_CONVERSION_ID: &str = "gridcraft-invariant-gregorian";

const UNIX_TO_OA_SERIAL: f64 = 25569.0;
const SECONDS_PER_DAY: f64 = 86400.0;

pub(crate) struct HostClock;

impl ClockService for HostClock {
    fn service_id(&self) -> &str {
        HOST_CLOCK_ID
    }

    fn now_serial(&self) -> RuntimeResult<f64> {
        // Host-side seam: the VBA runtime is native, never wasm, so the wall clock is there.
        #[allow(clippy::disallowed_methods)]
        let elapsed = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map_err(|_| vba_runtime::Error::Unsupported(format!("{HOST_CLOCK_ID}:clock-before-epoch")))?;
        let seconds = elapsed.as_secs() as f64 + f64::from(elapsed.subsec_nanos()) / 1e9;
        Ok(seconds / SECONDS_PER_DAY + UNIX_TO_OA_SERIAL)
    }
}

pub(crate) struct HostDateConversion;

impl HostDateConversion {
    fn text(value: &VbaString) -> String {
        String::from_utf16_lossy(value.units())
    }

    fn parse_serial(text: &str) -> Option<f64> {
        let normalized = text.trim();
        if let Some(serial) = parse_ymd(normalized).and_then(|(year, month, day)| serial_from_ymd(year, month, day)) {
            return Some(serial);
        }
        let position = normalized.find('T').or_else(|| normalized.find(' '))?;
        let date_part = &normalized[..position];
        let time_part = &normalized[position + 1..];
        let (year, month, day) = parse_ymd(date_part)?;
        let fraction = parse_time_of_day(time_part)?;
        serial_from_ymd(year, month, day).map(|serial| serial + fraction)
    }
}

impl DateConversionService for HostDateConversion {
    fn service_id(&self) -> &str {
        HOST_DATE_CONVERSION_ID
    }

    fn parse_date(&self, text: &VbaString, locale: &str, calendar: &str) -> RuntimeResult<Option<f64>> {
        if locale != "invariant" || calendar != "Gregorian" {
            return Ok(None);
        }
        Ok(Self::parse_serial(&Self::text(text)))
    }

    fn parse_time(&self, text: &VbaString, locale: &str) -> RuntimeResult<Option<f64>> {
        if locale != "invariant" {
            return Ok(None);
        }
        let normalized = Self::text(text).trim().to_owned();
        let candidates = [normalized.as_str(), normalized.rsplit_once(' ').map(|(_, tail)| tail).unwrap_or_default()];
        let fraction = candidates.iter().find_map(|candidate| parse_time_of_day(candidate));
        Ok(fraction)
    }

    fn is_numeric_text(&self, text: &VbaString, locale: &str) -> RuntimeResult<bool> {
        if locale != "invariant" {
            return Ok(false);
        }
        Ok(is_numeric_text(&Self::text(text)))
    }

    fn month_name(&self, month: u8, abbreviate: bool, locale: &str, calendar: &str) -> RuntimeResult<Option<VbaString>> {
        if locale != "invariant" || calendar != "Gregorian" {
            return Ok(None);
        }
        let name = match month {
            1 => "January",
            2 => "February",
            3 => "March",
            4 => "April",
            5 => "May",
            6 => "June",
            7 => "July",
            8 => "August",
            9 => "September",
            10 => "October",
            11 => "November",
            12 => "December",
            _ => return Ok(None),
        };
        let chosen = if abbreviate { &name[..3] } else { name };
        to_vba_string(chosen)
    }

    fn weekday_name(&self, weekday: u8, abbreviate: bool, first_day: u8, locale: &str, calendar: &str) -> RuntimeResult<Option<VbaString>> {
        if locale != "invariant" || calendar != "Gregorian" || !(1..=7).contains(&weekday) || !(1..=7).contains(&first_day) {
            return Ok(None);
        }
        let names = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
        let index = (usize::from(weekday) - 1 + usize::from(first_day) - 1) % names.len();
        let name = names[index];
        let chosen = if abbreviate { &name[..3] } else { name };
        to_vba_string(chosen)
    }
}

fn to_vba_string(text: &str) -> RuntimeResult<Option<VbaString>> {
    VbaString::from_utf8(text)
        .map(Some)
        .map_err(|diagnostic| vba_runtime::Error::Unsupported(format!("{HOST_DATE_CONVERSION_ID}:{}", diagnostic.message)))
}

fn parse_ymd(text: &str) -> Option<(i64, u32, u32)> {
    let text = text.trim();
    if let Some(parts) = parse_iso_ymd(text) {
        return Some(parts);
    }
    if let Some(parts) = parse_month_name_ymd(text) {
        return Some(parts);
    }
    parse_slash_ymd(text)
}

fn parse_iso_ymd(text: &str) -> Option<(i64, u32, u32)> {
    let mut fields = text.split('-');
    let year = fields.next()?.parse::<i64>().ok()?;
    let month = fields.next()?.parse::<u32>().ok()?;
    let day = fields.next()?.parse::<u32>().ok()?;
    if fields.next().is_some() {
        return None;
    }
    Some((year, month, day))
}

fn parse_slash_ymd(text: &str) -> Option<(i64, u32, u32)> {
    let mut fields = text.split('/');
    let first = fields.next()?.parse::<u32>().ok()?;
    let second = fields.next()?.parse::<u32>().ok()?;
    let year = fields.next()?.parse::<i64>().ok()?;
    if fields.next().is_some() {
        return None;
    }
    let (month, day) = if (1..=12).contains(&first) {
        (first, second)
    } else if (1..=12).contains(&second) {
        (second, first)
    } else {
        return None;
    };
    Some((year, month, day))
}

const MONTH_NAMES: [&str; 12] = [
    "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December",
];

fn month_from_name(text: &str) -> Option<u32> {
    let lowered = text.to_ascii_lowercase();
    if lowered.len() < 3 {
        return None;
    }
    MONTH_NAMES
        .iter()
        .position(|name| {
            let lowered_name = name.to_ascii_lowercase();
            lowered_name == lowered || (lowered.len() == 3 && lowered_name[..3] == lowered)
        })
        .map(|index| index as u32 + 1)
}

fn parse_month_name_ymd(text: &str) -> Option<(i64, u32, u32)> {
    let fields: Vec<&str> = text.split([' ', ',', '-']).filter(|field| !field.is_empty()).collect();
    match fields.as_slice() {
        [first, second, year] => {
            let year = year.parse::<i64>().ok()?;
            if let Some(month) = month_from_name(first) {
                let day = second.parse::<u32>().ok()?;
                Some((year, month, day))
            } else if let Some(month) = month_from_name(second) {
                let day = first.parse::<u32>().ok()?;
                Some((year, month, day))
            } else {
                None
            }
        }
        _ => None,
    }
}

fn parse_time_of_day(text: &str) -> Option<f64> {
    let text = text.trim();
    let (body, twelve_hour) = if let Some(rest) = text.strip_suffix("PM").or_else(|| text.strip_suffix("pm")) {
        (rest.trim(), Some(true))
    } else if let Some(rest) = text.strip_suffix("AM").or_else(|| text.strip_suffix("am")) {
        (rest.trim(), Some(false))
    } else {
        (text, None)
    };
    let mut fields = body.split(':');
    let hour = fields.next()?.parse::<u32>().ok()?;
    let minute = fields.next()?.parse::<u32>().ok()?;
    let seconds = match fields.next() {
        Some(field) => field.parse::<f64>().ok()?,
        None => 0.0,
    };
    if fields.next().is_some() {
        return None;
    }
    let hour = match twelve_hour {
        Some(true) if (1..=12).contains(&hour) => hour % 12 + 12,
        Some(false) if (1..=12).contains(&hour) => hour % 12,
        None if hour <= 23 => hour,
        _ => return None,
    };
    if minute > 59 || !(0.0..60.0).contains(&seconds) {
        return None;
    }
    Some((f64::from(hour * 3600 + minute * 60) + seconds) / SECONDS_PER_DAY)
}

fn is_numeric_text(text: &str) -> bool {
    let trimmed = text.trim();
    let body = trimmed.strip_prefix(['+', '-']).unwrap_or(trimmed);
    if body.is_empty() {
        return false;
    }
    let (mantissa, exponent) = match body.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => (mantissa, Some(exponent)),
        None => (body, None),
    };
    let mantissa_digits = mantissa.replace('.', "");
    if mantissa_digits.is_empty() || !mantissa_digits.chars().all(|c| c.is_ascii_digit()) {
        return false;
    }
    if mantissa.matches('.').count() > 1 {
        return false;
    }
    match exponent {
        Some(exponent) => {
            let digits = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
            !digits.is_empty() && digits.chars().all(|c| c.is_ascii_digit())
        }
        None => true,
    }
}

fn days_in_month(year: i64, month: u32) -> Option<u32> {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => Some(31),
        4 | 6 | 9 | 11 => Some(30),
        2 => {
            let leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
            Some(if leap { 29 } else { 28 })
        }
        _ => None,
    }
}

fn days_from_civil(year: i64, month: u32, day: u32) -> Option<i64> {
    if !(100..=9999).contains(&year) {
        return None;
    }
    let last = days_in_month(year, month)?;
    if day < 1 || day > last {
        return None;
    }
    let shifted = if month <= 2 { year - 1 } else { year };
    let era = if shifted >= 0 { shifted } else { shifted - 399 } / 400;
    let year_of_era = shifted - era * 400;
    let month_index = if month > 2 { month - 3 } else { month + 9 };
    let day_of_year = (153 * i64::from(month_index) + 2) / 5 + i64::from(day) - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    Some(era * 146097 + day_of_era - 719468)
}

fn serial_from_ymd(year: i64, month: u32, day: u32) -> Option<f64> {
    days_from_civil(year, month, day).map(|days| days as f64 + UNIX_TO_OA_SERIAL)
}

#[cfg(test)]
mod tests {
    use super::*;

    type R = Result<(), Box<dyn std::error::Error>>;

    fn text(value: &str) -> Result<VbaString, Box<dyn std::error::Error>> {
        Ok(VbaString::from_utf8(value)?)
    }

    fn parse(value: &str) -> Result<Option<f64>, Box<dyn std::error::Error>> {
        let text = VbaString::from_utf8(value)?;
        Ok(HostDateConversion
            .parse_date(&text, "invariant", "Gregorian")
            .ok()
            .flatten())
    }

    #[test]
    fn iso_and_month_name_forms_map_to_the_same_serial() -> R {
        let iso = parse("2026-12-23")?;
        let slash = parse("12/23/2026")?;
        let named = parse("23 December 2026")?;
        let named_comma = parse("December 23, 2026")?;
        let dash_named = parse("23-Dec-2026")?;
        assert_eq!(iso, slash);
        assert_eq!(iso, named);
        assert_eq!(iso, named_comma);
        assert_eq!(iso, dash_named);
        assert!(iso.is_some_and(|serial| serial == serial.trunc()));
        Ok(())
    }

    #[test]
    fn day_month_year_order_is_accepted_when_the_day_exceeds_twelve() -> R {
        assert_eq!(parse("23/12/2026")?, parse("12/23/2026")?);
        assert_eq!(parse("31/1/2026")?, parse("1/31/2026")?);
        Ok(())
    }

    #[test]
    fn invalid_and_out_of_range_dates_are_rejected_without_error() -> R {
        assert_eq!(parse("2026-02-30")?, None);
        assert_eq!(parse("2026-13-01")?, None);
        assert_eq!(parse("not a date")?, None);
        assert_eq!(parse("")?, None);
        Ok(())
    }

    #[test]
    fn two_digit_years_do_not_fold_ambiguously() -> R {
        assert_eq!(parse("12/23/26")?, None);
        Ok(())
    }

    #[test]
    fn date_with_time_of_day_combines_both_parts() -> R {
        let date_only = parse("2026-12-23")?;
        let with_time = parse("2026-12-23T14:30")?;
        let with_space = parse("2026-12-23 14:30")?;
        assert_eq!(with_time, with_space);
        let combined = with_time.zip(date_only);
        assert!(combined.is_some_and(|(combined, date)| combined - date > 0.6 && combined - date < 0.61));
        Ok(())
    }

    #[test]
    fn time_of_day_covers_24h_and_12h_forms() -> R {
        let evening = HostDateConversion.parse_time(&text("23:59")?, "invariant").ok().flatten();
        let evening_pm = HostDateConversion.parse_time(&text("11:59 PM")?, "invariant").ok().flatten();
        let midnight = HostDateConversion.parse_time(&text("00:00")?, "invariant").ok().flatten();
        let noon = HostDateConversion.parse_time(&text("12:00 PM")?, "invariant").ok().flatten();
        let embedded = HostDateConversion.parse_time(&text("2026-12-23 14:30:00")?, "invariant").ok().flatten();
        assert_eq!(evening, evening_pm);
        assert!(midnight.is_some_and(|fraction| fraction < 1e-9));
        assert!(noon.is_some_and(|fraction| (0.5 - fraction).abs() < 1e-9));
        assert!(embedded.is_some_and(|fraction| (14.5 / 24.0 - fraction).abs() < 1e-9));
        assert_eq!(HostDateConversion.parse_time(&text("24:00")?, "invariant").ok().flatten(), None);
        Ok(())
    }

    #[test]
    fn numeric_text_recognition_matches_excel_acceptance() -> R {
        for accepted in ["42", " -3.5 ", "1e5", ".5", "+7"] {
            let verdict = HostDateConversion.is_numeric_text(&text(accepted)?, "invariant").ok();
            assert_eq!(verdict, Some(true), "{accepted}");
        }
        for rejected in ["", "abc", "1.2.3", "e5", "+"] {
            let verdict = HostDateConversion.is_numeric_text(&text(rejected)?, "invariant").ok();
            assert_eq!(verdict, Some(false), "{rejected}");
        }
        Ok(())
    }

    #[test]
    fn month_and_weekday_names_follow_invariant_english() -> R {
        let december = HostDateConversion.month_name(12, false, "invariant", "Gregorian").ok().flatten();
        let dec = HostDateConversion.month_name(12, true, "invariant", "Gregorian").ok().flatten();
        assert_eq!(december, text("December").ok());
        assert_eq!(dec, text("Dec").ok());
        let monday = HostDateConversion.weekday_name(2, false, 1, "invariant", "Gregorian").ok().flatten();
        assert_eq!(monday, text("Monday").ok());
        let monday_from_monday_start =
            HostDateConversion.weekday_name(1, false, 2, "invariant", "Gregorian").ok().flatten();
        assert_eq!(monday_from_monday_start, text("Monday").ok());
        let sunday_from_monday_start =
            HostDateConversion.weekday_name(7, false, 2, "invariant", "Gregorian").ok().flatten();
        assert_eq!(sunday_from_monday_start, text("Sunday").ok());
        Ok(())
    }

    #[test]
    fn clock_serial_is_current_wall_time_after_1970() -> R {
        let serial = HostClock.now_serial().ok();
        // A native test: the clock is there.
        #[allow(clippy::disallowed_methods)]
        let days_since_epoch = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .ok()
            .map(|elapsed| elapsed.as_secs_f64() / SECONDS_PER_DAY);
        assert!(serial.is_some_and(|serial| serial >= UNIX_TO_OA_SERIAL));
        assert!(serial.zip(days_since_epoch).is_some_and(|(serial, days)| serial - UNIX_TO_OA_SERIAL >= days - 1.0));
        Ok(())
    }
}
