//! Rust .msg (CFB), .ics (iCalendar), .vcf (vCard) & parallel mail search helpers for HMS-OUTLOK.

use serde::{Deserialize, Serialize};
use std::fs::File;
use std::io::Read;
use std::path::Path;

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct ParsedMsg {
    pub subject: String,
    pub sender_name: String,
    pub sender_email: String,
    pub to_recipients: String,
    #[serde(default)]
    pub cc_recipients: String,
    pub body_text: String,
    /// Optional HTML body from MAPI PR_HTML (10130102 / 1013001F / 1013001E)
    #[serde(default)]
    pub body_html: String,
    /// Optional ISO-8601 UTC timestamp from PR_CLIENT_SUBMIT_TIME (00390040) or PR_MESSAGE_DELIVERY_TIME (0E060040)
    #[serde(default)]
    pub sent_at: String,
    /// MAPI PR_IMPORTANCE (0=low, 1=normal, 2=high)
    #[serde(default = "default_importance")]
    pub importance: i32,
    /// MAPI PR_INTERNET_MESSAGE_ID (1035)
    #[serde(default)]
    pub message_id: String,
    /// MAPI PR_IN_REPLY_TO_ID (1042)
    #[serde(default)]
    pub in_reply_to: String,
    pub attachment_names: Vec<String>,
}

fn default_importance() -> i32 {
    1
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct CalendarEvent {
    pub uid: String,
    pub summary: String,
    pub dtstart: String,
    pub dtend: String,
    pub location: String,
    pub description: String,
    /// Optional iCalendar recurrence rule (e.g. "FREQ=WEEKLY;COUNT=10")
    #[serde(default)]
    pub rrule: String,
    /// Optional reminder offset in minutes before start (VALARM TRIGGER:-PT{m}M; 0 = none)
    #[serde(default)]
    pub reminder_min: i32,
    /// Event status: "", "CONFIRMED", "TENTATIVE", "CANCELLED"
    #[serde(default)]
    pub status: String,
    /// RFC 5545 organizer email (ORGANIZER:mailto:...)
    #[serde(default)]
    pub organizer: String,
    /// RFC 5545 attendee emails (ATTENDEE:mailto:...)
    #[serde(default)]
    pub attendees: Vec<String>,
    /// RFC 5545 comma-separated categories
    #[serde(default)]
    pub categories: String,
    /// RFC 5545 priority (0 = undefined, 1 = high, 5 = normal, 9 = low)
    #[serde(default)]
    pub priority: u8,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct ContactCard {
    pub full_name: String,
    pub email: String,
    pub phone: String,
    pub org: String,
    pub title: String,
    /// Street/office address (VCF ADR)
    #[serde(default)]
    pub address: String,
    /// Freeform contact notes (VCF NOTE)
    #[serde(default)]
    pub notes: String,
    /// Birthday ISO string YYYY-MM-DD (VCF BDAY)
    #[serde(default)]
    pub birthday: String,
    /// Website URL (VCF URL)
    #[serde(default)]
    pub url: String,
    /// Nickname (VCF NICKNAME)
    #[serde(default)]
    pub nickname: String,
    /// Comma-separated categories/tags (VCF CATEGORIES)
    #[serde(default)]
    pub categories: String,
}

fn decode_utf16_le_bytes(raw: &[u8]) -> String {
    let u16s: Vec<u16> = raw
        .as_chunks::<2>()
        .0
        .iter()
        .map(|&c| u16::from_le_bytes(c))
        .collect();
    String::from_utf16_lossy(&u16s)
        .trim_end_matches('\0')
        .to_string()
}

fn read_cfb_string(comp: &mut cfb::CompoundFile<File>, base: &str) -> String {
    let utf16_name = format!("{base}001F");
    if let Ok(mut st) = comp.open_stream(&utf16_name) {
        let mut raw = Vec::new();
        if st.read_to_end(&mut raw).is_ok() {
            return decode_utf16_le_bytes(&raw);
        }
    }
    let ansi_name = format!("{base}001E");
    if let Ok(mut st) = comp.open_stream(&ansi_name) {
        let mut raw = Vec::new();
        if st.read_to_end(&mut raw).is_ok() {
            return String::from_utf8_lossy(&raw)
                .trim_end_matches('\0')
                .to_string();
        }
    }
    String::new()
}

fn read_cfb_binary_utf8(comp: &mut cfb::CompoundFile<File>, stream_name: &str) -> String {
    if let Ok(mut st) = comp.open_stream(stream_name) {
        let mut raw = Vec::new();
        if st.read_to_end(&mut raw).is_ok() && !raw.is_empty() {
            return String::from_utf8_lossy(&raw)
                .trim_end_matches('\0')
                .to_string();
        }
    }
    String::new()
}

fn filetime_to_iso8601(ft: u64) -> String {
    const EPOCH_DIFF_SECS: u64 = 11_644_473_600;
    let total_secs = ft / 10_000_000;
    if total_secs < EPOCH_DIFF_SECS {
        return String::new();
    }
    let unix = total_secs - EPOCH_DIFF_SECS;
    let days = (unix / 86_400) as i64;
    let rem = unix % 86_400;
    let hh = rem / 3600;
    let mm = (rem % 3600) / 60;
    let ss = rem % 60;
    // Civil date from Unix days (Howard Hinnant algorithm)
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let yr = if m <= 2 { y + 1 } else { y };
    format!("{yr:04}-{m:02}-{d:02}T{hh:02}:{mm:02}:{ss:02}Z")
}

fn parse_msg_properties_stream(raw: &[u8]) -> (String, i32) {
    // Top-level MS-OXMSG __properties_version1.0 header is 32 bytes; each fixed property entry is 16 bytes
    let mut sent_at = String::new();
    let mut importance = 1i32;
    if raw.len() < 48 {
        return (sent_at, importance);
    }
    for chunk in raw[32..].as_chunks::<16>().0 {
        let prop_type = u16::from_le_bytes([chunk[0], chunk[1]]);
        let prop_id = u16::from_le_bytes([chunk[2], chunk[3]]);
        if prop_type == 0x0040 && (prop_id == 0x0039 || prop_id == 0x0E06) {
            let ft = u64::from_le_bytes([
                chunk[8], chunk[9], chunk[10], chunk[11], chunk[12], chunk[13], chunk[14],
                chunk[15],
            ]);
            let iso = filetime_to_iso8601(ft);
            if !iso.is_empty() && (sent_at.is_empty() || prop_id == 0x0039) {
                sent_at = iso;
            }
        } else if prop_type == 0x0003 && prop_id == 0x0017 {
            let imp = i32::from_le_bytes([chunk[8], chunk[9], chunk[10], chunk[11]]);
            if (0..=2).contains(&imp) {
                importance = imp;
            }
        }
    }
    (sent_at, importance)
}

fn attachment_dirs(comp: &cfb::CompoundFile<File>) -> Vec<String> {
    let entries: Vec<String> = comp
        .walk()
        .map(|e| e.path().to_string_lossy().to_string())
        .collect();
    let mut attach_dirs: Vec<String> = Vec::new();
    for p in &entries {
        if let Some(pos) = p.find("__attach_version1.0_") {
            let norm = p.replace('\\', "/");
            if let Some(slash) = norm[pos..].find('/') {
                let dir = norm[..pos + slash].to_string();
                if !attach_dirs.contains(&dir) {
                    attach_dirs.push(dir);
                }
            }
        }
    }
    attach_dirs
}

fn attachment_name(comp: &mut cfb::CompoundFile<File>, dir: &str) -> String {
    let name = read_cfb_string(comp, &format!("{dir}/__substg1.0_3707"));
    if name.is_empty() {
        read_cfb_string(comp, &format!("{dir}/__substg1.0_3704"))
    } else {
        name
    }
}

/// Name and content of every file attached to a `.msg`; attached Outlook items have no file and are left out.
pub fn read_msg_attachments(path: &Path) -> Result<Vec<(String, Vec<u8>)>, String> {
    let f = File::open(path).map_err(|e| format!("Cannot open .msg: {e}"))?;
    let mut comp = cfb::CompoundFile::open(f).map_err(|e| format!("Invalid CFB .msg: {e}"))?;
    let mut out = Vec::new();
    for dir in attachment_dirs(&comp) {
        let mut raw = Vec::new();
        let Ok(mut st) = comp.open_stream(format!("{dir}/__substg1.0_37010102")) else {
            continue;
        };
        st.read_to_end(&mut raw)
            .map_err(|e| format!("Cannot read attachment: {e}"))?;
        drop(st);
        let name = attachment_name(&mut comp, &dir);
        if !name.is_empty() {
            out.push((name, raw));
        }
    }
    Ok(out)
}

pub fn read_msg_file(path: &Path) -> Result<ParsedMsg, String> {
    let f = File::open(path).map_err(|e| format!("Cannot open .msg: {e}"))?;
    let mut comp = cfb::CompoundFile::open(f).map_err(|e| format!("Invalid CFB .msg: {e}"))?;
    let mut body_html = read_cfb_binary_utf8(&mut comp, "/__substg1.0_10130102");
    if body_html.is_empty() {
        body_html = read_cfb_string(&mut comp, "/__substg1.0_1013");
    }
    let (sent_at, importance) = if let Ok(mut pst) = comp.open_stream("/__properties_version1.0") {
        let mut raw = Vec::new();
        if pst.read_to_end(&mut raw).is_ok() {
            parse_msg_properties_stream(&raw)
        } else {
            (String::new(), 1)
        }
    } else {
        (String::new(), 1)
    };
    let mut msg = ParsedMsg {
        subject: read_cfb_string(&mut comp, "/__substg1.0_0037"),
        sender_name: read_cfb_string(&mut comp, "/__substg1.0_0C1A"),
        sender_email: read_cfb_string(&mut comp, "/__substg1.0_0C1F"),
        to_recipients: read_cfb_string(&mut comp, "/__substg1.0_0E04"),
        cc_recipients: read_cfb_string(&mut comp, "/__substg1.0_0E03"),
        body_text: read_cfb_string(&mut comp, "/__substg1.0_1000"),
        body_html,
        sent_at,
        importance,
        message_id: read_cfb_string(&mut comp, "/__substg1.0_1035"),
        in_reply_to: read_cfb_string(&mut comp, "/__substg1.0_1042"),
        attachment_names: Vec::new(),
    };
    for dir in attachment_dirs(&comp) {
        let name = attachment_name(&mut comp, &dir);
        if !name.is_empty() && !msg.attachment_names.contains(&name) {
            msg.attachment_names.push(name);
        }
    }
    Ok(msg)
}

fn parse_valarm_minutes(trigger: &str) -> i32 {
    let t = trigger.trim().to_ascii_uppercase();
    let body = t
        .strip_prefix("-PT")
        .or_else(|| t.strip_prefix("PT"))
        .unwrap_or("");
    if let Some(m) = body.strip_suffix('M') {
        return m.parse::<i32>().unwrap_or(0).max(0);
    }
    if let Some(h) = body.strip_suffix('H') {
        return h.parse::<i32>().unwrap_or(0).max(0) * 60;
    }
    if let Some(d) = t.strip_prefix("-P").and_then(|s| s.strip_suffix('D')) {
        return d.parse::<i32>().unwrap_or(0).max(0) * 1440;
    }
    0
}

/// Escape an iCalendar/vCard text value.
fn escape_text(value: &str) -> String {
    value
        .replace("\r\n", "\n")
        .replace('\\', "\\\\")
        .replace(';', "\\;")
        .replace(',', "\\,")
        .replace('\n', "\\n")
}

/// Reverse [`escape_text`].
fn unescape_text(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    let mut chars = value.chars();
    while let Some(ch) = chars.next() {
        if ch != '\\' {
            out.push(ch);
            continue;
        }
        match chars.next() {
            Some('n' | 'N') => out.push('\n'),
            Some(next) => out.push(next),
            None => out.push('\\'),
        }
    }
    out
}

/// Split a structured value on semicolons that are not escaped.
fn split_components(value: &str) -> Vec<String> {
    let mut parts = vec![String::new()];
    let mut escaped = false;
    for ch in value.chars() {
        if ch == ';' && !escaped {
            parts.push(String::new());
            continue;
        }
        escaped = ch == '\\' && !escaped;
        if let Some(last) = parts.last_mut() {
            last.push(ch);
        }
    }
    parts.iter().map(|p| unescape_text(p)).collect()
}

/// Join folded lines and normalize line endings.
fn unfold_lines(text: &str) -> String {
    text.replace("\r\n", "\n")
        .replace("\n ", "")
        .replace("\n\t", "")
}

pub fn parse_ics(text: &str) -> Vec<CalendarEvent> {
    let unfolded = unfold_lines(text);
    let mut events = Vec::new();
    let mut cur: Option<CalendarEvent> = None;
    let mut in_alarm = false;
    for line in unfolded.lines() {
        let l = line.trim();
        if l.eq_ignore_ascii_case("BEGIN:VEVENT") {
            cur = Some(CalendarEvent::default());
            in_alarm = false;
        } else if l.eq_ignore_ascii_case("END:VEVENT") {
            in_alarm = false;
            if let Some(ev) = cur.take() {
                events.push(ev);
            }
        } else if l.eq_ignore_ascii_case("BEGIN:VALARM") {
            in_alarm = true;
        } else if l.eq_ignore_ascii_case("END:VALARM") {
            in_alarm = false;
        } else if let Some(ref mut ev) = cur {
            if let Some((k, v)) = l.split_once(':') {
                let key_base = k.split(';').next().unwrap_or(k).to_ascii_uppercase();
                if in_alarm {
                    if key_base == "TRIGGER" {
                        let mins = parse_valarm_minutes(v);
                        if mins > 0 {
                            ev.reminder_min = mins;
                        }
                    }
                } else {
                    match key_base.as_str() {
                        "UID" => ev.uid = v.to_string(),
                        "SUMMARY" => ev.summary = unescape_text(v),
                        "DTSTART" => ev.dtstart = v.to_string(),
                        "DTEND" => ev.dtend = v.to_string(),
                        "LOCATION" => ev.location = unescape_text(v),
                        "DESCRIPTION" => ev.description = unescape_text(v),
                        "RRULE" => ev.rrule = v.to_string(),
                        "STATUS" => ev.status = v.to_ascii_uppercase(),
                        "ORGANIZER" => {
                            let clean = v.trim();
                            let stripped = clean
                                .strip_prefix("mailto:")
                                .or_else(|| clean.strip_prefix("MAILTO:"))
                                .unwrap_or(clean);
                            ev.organizer = stripped.to_string();
                        }
                        "ATTENDEE" => {
                            let clean = v.trim();
                            let stripped = clean
                                .strip_prefix("mailto:")
                                .or_else(|| clean.strip_prefix("MAILTO:"))
                                .unwrap_or(clean);
                            if !stripped.is_empty()
                                && !ev
                                    .attendees
                                    .iter()
                                    .any(|a| a.eq_ignore_ascii_case(stripped))
                            {
                                ev.attendees.push(stripped.to_string());
                            }
                        }
                        "CATEGORIES" => ev.categories = v.trim().to_string(),
                        "PRIORITY" => {
                            if let Ok(p) = v.trim().parse::<u8>() {
                                ev.priority = p.min(9);
                            }
                        }
                        _ => {}
                    }
                }
            }
        }
    }
    events
}

pub fn build_ics(events: &[CalendarEvent]) -> String {
    let mut out =
        String::from("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//HMS-ESUITE//HMS-EMAIL//EN\r\n");
    for ev in events {
        out.push_str("BEGIN:VEVENT\r\n");
        out.push_str(&format!("UID:{}\r\n", ev.uid));
        out.push_str(&format!("SUMMARY:{}\r\n", escape_text(&ev.summary)));
        out.push_str(&format!("DTSTART:{}\r\n", ev.dtstart));
        if !ev.dtend.is_empty() {
            out.push_str(&format!("DTEND:{}\r\n", ev.dtend));
        }
        if !ev.location.is_empty() {
            out.push_str(&format!("LOCATION:{}\r\n", escape_text(&ev.location)));
        }
        if !ev.description.is_empty() {
            out.push_str(&format!("DESCRIPTION:{}\r\n", escape_text(&ev.description)));
        }
        if !ev.rrule.trim().is_empty() {
            out.push_str(&format!("RRULE:{}\r\n", ev.rrule.trim()));
        }
        if !ev.status.trim().is_empty() {
            out.push_str(&format!(
                "STATUS:{}\r\n",
                ev.status.trim().to_ascii_uppercase()
            ));
        }
        if !ev.organizer.trim().is_empty() {
            let org = ev.organizer.trim();
            let prefixed = if org.to_ascii_lowercase().starts_with("mailto:") {
                org.to_string()
            } else {
                format!("mailto:{org}")
            };
            out.push_str(&format!("ORGANIZER:{prefixed}\r\n"));
        }
        for att in &ev.attendees {
            let a = att.trim();
            if !a.is_empty() {
                let prefixed = if a.to_ascii_lowercase().starts_with("mailto:") {
                    a.to_string()
                } else {
                    format!("mailto:{a}")
                };
                out.push_str(&format!("ATTENDEE:{prefixed}\r\n"));
            }
        }
        if !ev.categories.trim().is_empty() {
            out.push_str(&format!("CATEGORIES:{}\r\n", ev.categories.trim()));
        }
        if ev.priority > 0 {
            out.push_str(&format!("PRIORITY:{}\r\n", ev.priority.min(9)));
        }
        if ev.reminder_min > 0 {
            out.push_str(&format!(
                "BEGIN:VALARM\r\nACTION:DISPLAY\r\nDESCRIPTION:Reminder\r\nTRIGGER:-PT{}M\r\nEND:VALARM\r\n",
                ev.reminder_min
            ));
        }
        out.push_str("END:VEVENT\r\n");
    }
    out.push_str("END:VCALENDAR\r\n");
    out
}

pub fn parse_vcf(text: &str) -> Vec<ContactCard> {
    let unfolded = unfold_lines(text);
    let mut cards = Vec::new();
    let mut cur: Option<ContactCard> = None;
    for line in unfolded.lines() {
        let l = line.trim();
        if l.eq_ignore_ascii_case("BEGIN:VCARD") {
            cur = Some(ContactCard::default());
        } else if l.eq_ignore_ascii_case("END:VCARD") {
            if let Some(c) = cur.take() {
                cards.push(c);
            }
        } else if let Some(ref mut c) = cur {
            if let Some((k, v)) = l.split_once(':') {
                let key_base = k.split(';').next().unwrap_or(k).to_ascii_uppercase();
                match key_base.as_str() {
                    "FN" => c.full_name = unescape_text(v),
                    "EMAIL" if c.email.is_empty() => c.email = v.to_string(),
                    "TEL" if c.phone.is_empty() => c.phone = v.to_string(),
                    "ORG" => c.org = split_components(v.trim_end_matches(';')).join(";"),
                    "TITLE" => c.title = unescape_text(v),
                    "ADR" if c.address.is_empty() => {
                        let parts: Vec<String> = split_components(v)
                            .iter()
                            .map(|s| s.trim().to_string())
                            .filter(|s| !s.is_empty())
                            .collect();
                        c.address = parts.join(", ");
                    }
                    "NOTE" => c.notes = unescape_text(v),
                    "BDAY" => c.birthday = v.trim().to_string(),
                    "URL" => c.url = v.trim().to_string(),
                    "NICKNAME" => c.nickname = v.trim().to_string(),
                    "CATEGORIES" => c.categories = v.trim().to_string(),
                    _ => {}
                }
            }
        }
    }
    cards
}

pub fn build_vcf(cards: &[ContactCard]) -> String {
    let mut out = String::new();
    for c in cards {
        out.push_str("BEGIN:VCARD\r\nVERSION:3.0\r\n");
        out.push_str(&format!(
            "FN:{0}\r\nN:{0};;;;\r\n",
            escape_text(&c.full_name)
        ));
        if !c.email.is_empty() {
            out.push_str(&format!("EMAIL;TYPE=INTERNET:{}\r\n", c.email));
        }
        if !c.phone.is_empty() {
            out.push_str(&format!("TEL;TYPE=CELL:{}\r\n", c.phone));
        }
        if !c.org.is_empty() {
            out.push_str(&format!("ORG:{}\r\n", escape_text(&c.org)));
        }
        if !c.title.is_empty() {
            out.push_str(&format!("TITLE:{}\r\n", escape_text(&c.title)));
        }
        if !c.address.trim().is_empty() {
            out.push_str(&format!(
                "ADR;TYPE=WORK:;;{};;;;\r\n",
                escape_text(&c.address.trim().replace('\n', ", "))
            ));
        }
        if !c.birthday.trim().is_empty() {
            out.push_str(&format!("BDAY:{}\r\n", c.birthday.trim()));
        }
        if !c.notes.trim().is_empty() {
            out.push_str(&format!("NOTE:{}\r\n", escape_text(&c.notes)));
        }
        if !c.url.trim().is_empty() {
            out.push_str(&format!("URL:{}\r\n", c.url.trim()));
        }
        if !c.nickname.trim().is_empty() {
            out.push_str(&format!("NICKNAME:{}\r\n", c.nickname.trim()));
        }
        if !c.categories.trim().is_empty() {
            out.push_str(&format!("CATEGORIES:{}\r\n", c.categories.trim()));
        }
        out.push_str("END:VCARD\r\n");
    }
    out
}

/// Normalize an email subject for Outlook 16 Conversation Thread grouping by stripping repeated
/// reply/forward/external prefixes (`Re:`, `Fwd:`, `Fw:`, `Trl:`, `TL:`, `Aw:`, `Sv:`, `[EXT]`).
pub fn normalize_thread_subject(subject: &str) -> String {
    let mut cur = subject.trim();
    loop {
        let low = cur.to_ascii_lowercase();
        let mut stripped: Option<&str> = None;
        for pfx in [
            "re:",
            "fwd:",
            "fw:",
            "trl:",
            "tl:",
            "aw:",
            "sv:",
            "[ext]",
            "[external]",
        ] {
            if low.starts_with(pfx) {
                stripped = Some(cur[pfx.len()..].trim_start());
                break;
            }
        }
        if let Some(next) = stripped {
            cur = next;
        } else {
            break;
        }
    }
    cur.split_whitespace().collect::<Vec<_>>().join(" ")
}

/// Decode RFC 2047 MIME encoded-words (`=?charset?B|Q?payload?=`) in email headers.
pub fn decode_mime_header(raw: &str) -> String {
    use base64::engine::general_purpose::STANDARD as B64;
    use base64::Engine;

    fn decode_charset(charset: &str, bytes: &[u8]) -> String {
        let cs = charset.trim().to_ascii_lowercase();
        if cs == "utf-8" || cs == "utf8" {
            return String::from_utf8_lossy(bytes).into_owned();
        }
        if let Some(enc) = encoding_rs::Encoding::for_label(cs.as_bytes()) {
            let (cow, _, _) = enc.decode(bytes);
            return cow.into_owned();
        }
        String::from_utf8_lossy(bytes).into_owned()
    }

    fn decode_q_bytes(payload: &str) -> Vec<u8> {
        let b = payload.as_bytes();
        let mut out = Vec::with_capacity(b.len());
        let mut i = 0;
        while i < b.len() {
            if b[i] == b'_' {
                out.push(b' ');
                i += 1;
            } else if b[i] == b'=' && i + 2 < b.len() {
                if let Ok(hex) = std::str::from_utf8(&b[i + 1..i + 3]) {
                    if let Ok(v) = u8::from_str_radix(hex, 16) {
                        out.push(v);
                        i += 3;
                        continue;
                    }
                }
                out.push(b[i]);
                i += 1;
            } else {
                out.push(b[i]);
                i += 1;
            }
        }
        out
    }

    let mut result = String::with_capacity(raw.len());
    let mut rest = raw;
    let mut prev_was_ew = false;
    while let Some(start) = rest.find("=?") {
        let prefix = &rest[..start];
        if !(prev_was_ew && prefix.chars().all(char::is_whitespace)) {
            result.push_str(prefix);
        }
        let after = &rest[start + 2..];
        let mut decoded_here = None;
        if let Some(q1) = after.find('?') {
            let charset = &after[..q1];
            let rem1 = &after[q1 + 1..];
            if let Some(q2) = rem1.find('?') {
                let enc_kind = &rem1[..q2];
                let rem2 = &rem1[q2 + 1..];
                if let Some(end) = rem2.find("?=") {
                    let payload = &rem2[..end];
                    let bytes_opt = if enc_kind.eq_ignore_ascii_case("B") {
                        B64.decode(payload.trim()).ok()
                    } else if enc_kind.eq_ignore_ascii_case("Q") {
                        Some(decode_q_bytes(payload))
                    } else {
                        None
                    };
                    if let Some(raw_bytes) = bytes_opt {
                        decoded_here =
                            Some((decode_charset(charset, &raw_bytes), &rem2[end + 2..]));
                    }
                }
            }
        }
        if let Some((text, tail)) = decoded_here {
            result.push_str(&text);
            rest = tail;
            prev_was_ew = true;
        } else {
            result.push_str("=?");
            rest = after;
            prev_was_ew = false;
        }
    }
    result.push_str(rest);
    result
}

/// Parse an RFC 4155 `.mbox` mailbox archive into structured `ParsedMsg` records.
pub fn parse_mbox(text: &str) -> Vec<ParsedMsg> {
    let mut raw_chunks: Vec<String> = Vec::new();
    let mut cur = String::new();
    let mut started = false;
    for raw_line in text.lines() {
        let line = raw_line.trim_end_matches('\r');
        if line.starts_with("From ") && (!started || cur.ends_with("\n\n") || !cur.is_empty()) {
            if started && !cur.trim().is_empty() {
                raw_chunks.push(std::mem::take(&mut cur));
            }
            started = true;
            // Skip the "From <addr> <timestamp>" envelope line itself
            continue;
        }
        if !started && !line.trim().is_empty() {
            started = true;
        }
        if started {
            cur.push_str(line);
            cur.push('\n');
        }
    }
    if started && !cur.trim().is_empty() {
        raw_chunks.push(cur);
    }

    let mut out = Vec::with_capacity(raw_chunks.len());
    for chunk in raw_chunks {
        let mut msg = ParsedMsg {
            importance: 1,
            ..Default::default()
        };
        let mut lines_iter = chunk.lines();
        let mut header_lines: Vec<String> = Vec::new();
        for line in &mut lines_iter {
            if line.is_empty() {
                break;
            }
            if (line.starts_with(' ') || line.starts_with('\t')) && !header_lines.is_empty() {
                if let Some(last) = header_lines.last_mut() {
                    last.push(' ');
                    last.push_str(line.trim());
                }
            } else {
                header_lines.push(line.to_string());
            }
        }
        for hl in header_lines {
            if let Some((k, v)) = hl.split_once(':') {
                let key = k.trim().to_ascii_lowercase();
                let val = v.trim();
                match key.as_str() {
                    "subject" => msg.subject = decode_mime_header(val),
                    "from" => {
                        let dec = decode_mime_header(val);
                        if let (Some(lt), Some(gt)) = (dec.find('<'), dec.rfind('>')) {
                            if lt < gt {
                                msg.sender_name = dec[..lt].trim().trim_matches('"').to_string();
                                msg.sender_email = dec[lt + 1..gt].trim().to_string();
                            } else {
                                msg.sender_email = dec;
                            }
                        } else {
                            msg.sender_email = dec;
                        }
                    }
                    "to" => msg.to_recipients = val.to_string(),
                    "cc" => msg.cc_recipients = val.to_string(),
                    "date" => msg.sent_at = val.to_string(),
                    "message-id" => msg.message_id = val.to_string(),
                    "in-reply-to" => msg.in_reply_to = val.to_string(),
                    "importance" => {
                        msg.importance = match val.to_ascii_lowercase().as_str() {
                            "high" => 2,
                            "low" => 0,
                            _ => 1,
                        };
                    }
                    "x-priority" => {
                        if val.starts_with('1') || val.starts_with('2') {
                            msg.importance = 2;
                        } else if val.starts_with('4') || val.starts_with('5') {
                            msg.importance = 0;
                        }
                    }
                    _ => {}
                }
            }
        }
        let mut body_lines: Vec<String> = Vec::new();
        for bl in lines_iter {
            // Unescape RFC 4155 ">From " quoting
            if let Some(stripped) = bl.strip_prefix(">From ") {
                body_lines.push(format!("From {stripped}"));
            } else {
                body_lines.push(bl.to_string());
            }
        }
        msg.body_text = body_lines.join("\n").trim_end_matches('\n').to_string();
        if !msg.subject.is_empty() || !msg.body_text.is_empty() || !msg.sender_email.is_empty() {
            out.push(msg);
        }
    }
    out
}

/// Build an RFC 4155 `.mbox` archive from `ParsedMsg` records.
pub fn build_mbox(msgs: &[ParsedMsg]) -> String {
    let mut out = String::new();
    for msg in msgs {
        let sender = if msg.sender_email.trim().is_empty() {
            "unknown@hms.local"
        } else {
            msg.sender_email.trim()
        };
        let env_dt = if msg.sent_at.trim().is_empty() {
            "Sat Dec  5 00:00:00 2026"
        } else {
            msg.sent_at.trim()
        };
        out.push_str(&format!("From {sender} {env_dt}\n"));
        let from_hdr = if !msg.sender_name.trim().is_empty() {
            format!("\"{}\" <{sender}>", msg.sender_name.trim())
        } else {
            sender.to_string()
        };
        out.push_str(&format!("From: {from_hdr}\n"));
        if !msg.to_recipients.trim().is_empty() {
            out.push_str(&format!("To: {}\n", msg.to_recipients.trim()));
        }
        if !msg.cc_recipients.trim().is_empty() {
            out.push_str(&format!("Cc: {}\n", msg.cc_recipients.trim()));
        }
        out.push_str(&format!("Subject: {}\n", msg.subject.trim()));
        if !msg.sent_at.trim().is_empty() {
            out.push_str(&format!("Date: {}\n", msg.sent_at.trim()));
        }
        if !msg.message_id.trim().is_empty() {
            out.push_str(&format!("Message-ID: {}\n", msg.message_id.trim()));
        }
        if !msg.in_reply_to.trim().is_empty() {
            out.push_str(&format!("In-Reply-To: {}\n", msg.in_reply_to.trim()));
        }
        if msg.importance == 2 {
            out.push_str("Importance: high\n");
        } else if msg.importance == 0 {
            out.push_str("Importance: low\n");
        }
        out.push('\n');
        for line in msg.body_text.lines() {
            if line.starts_with("From ") {
                out.push('>');
            }
            out.push_str(line);
            out.push('\n');
        }
        out.push('\n');
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ics_and_vcf_roundtrip() {
        let evs = vec![CalendarEvent {
            uid: "ev-1".into(),
            summary: "Họp HMS-ESUITE".into(),
            dtstart: "20261203T090000".into(),
            dtend: "20261203T100000".into(),
            location: "Phòng A".into(),
            description: "Bàn giao".into(),
            rrule: "FREQ=WEEKLY;COUNT=8".into(),
            reminder_min: 15,
            status: "CONFIRMED".into(),
            organizer: "lead@hms.local".into(),
            attendees: vec!["dev1@hms.local".into(), "qa@hms.local".into()],
            categories: "Engineering,Release".into(),
            priority: 1,
        }];
        let ics = build_ics(&evs);
        assert!(ics.contains("RRULE:FREQ=WEEKLY;COUNT=8"));
        assert!(ics.contains("TRIGGER:-PT15M"));
        assert!(ics.contains("STATUS:CONFIRMED"));
        assert!(ics.contains("ORGANIZER:mailto:lead@hms.local"));
        assert!(ics.contains("ATTENDEE:mailto:qa@hms.local"));
        assert!(ics.contains("PRIORITY:1"));
        let back = parse_ics(&ics);
        assert_eq!(back.len(), 1);
        assert_eq!(back[0].summary, "Họp HMS-ESUITE");
        assert_eq!(back[0].rrule, "FREQ=WEEKLY;COUNT=8");
        assert_eq!(back[0].reminder_min, 15);
        assert_eq!(back[0].status, "CONFIRMED");
        assert_eq!(back[0].organizer, "lead@hms.local");
        assert_eq!(back[0].attendees.len(), 2);
        assert_eq!(back[0].categories, "Engineering,Release");
        assert_eq!(back[0].priority, 1);

        let cards = vec![ContactCard {
            full_name: "Nguyễn Sáng".into(),
            email: "sang@hms.local".into(),
            phone: "0909123456".into(),
            org: "HMS".into(),
            title: "Kỹ sư".into(),
            address: "123 Lê Lợi, Q1, TP.HCM".into(),
            notes: "Đối tác chiến lược\nƯu tiên".into(),
            birthday: "1992-05-18".into(),
            url: "https://hms.pro.vn".into(),
            nickname: "SangHMS".into(),
            categories: "VIP,Partner".into(),
        }];
        let vcf = build_vcf(&cards);
        let back_c = parse_vcf(&vcf);
        assert_eq!(back_c.len(), 1);
        assert_eq!(back_c[0].email, "sang@hms.local");
        assert_eq!(back_c[0].address, "123 Lê Lợi, Q1, TP.HCM");
        assert_eq!(back_c[0].birthday, "1992-05-18");
        assert_eq!(back_c[0].notes, "Đối tác chiến lược\nƯu tiên");
        assert_eq!(back_c[0].url, "https://hms.pro.vn");
        assert_eq!(back_c[0].nickname, "SangHMS");
        assert_eq!(back_c[0].categories, "VIP,Partner");
    }

    #[test]
    fn ics_and_vcf_escape_special_characters() {
        let text = "A, B; C:\\new\nD";
        let ics = build_ics(&[CalendarEvent {
            summary: text.into(),
            location: text.into(),
            description: text.into(),
            ..Default::default()
        }]);
        assert!(ics.contains("SUMMARY:A\\, B\\; C:\\\\new\\nD\r\n"));
        let ev = &parse_ics(&ics)[0];
        assert_eq!(
            [&ev.summary, &ev.location, &ev.description],
            [text, text, text]
        );

        let vcf = build_vcf(&[ContactCard {
            full_name: "Lê; An".into(),
            org: "HMS, Ltd".into(),
            title: "R; D".into(),
            address: "Số 1; Q1, HCM".into(),
            notes: text.into(),
            ..Default::default()
        }]);
        let card = &parse_vcf(&vcf)[0];
        assert_eq!(card.full_name, "Lê; An");
        assert_eq!(card.org, "HMS, Ltd");
        assert_eq!(card.title, "R; D");
        assert_eq!(card.address, "Số 1; Q1, HCM");
        assert_eq!(card.notes, text);
        let folded = parse_vcf("BEGIN:VCARD\nFN:Nguyen\n\t Van A\nORG:ACME;Sales;\nEND:VCARD\n");
        assert_eq!(folded[0].full_name, "Nguyen Van A");
        assert_eq!(folded[0].org, "ACME;Sales");
    }

    #[test]
    fn msg_reader_parses_pr_html_filetime_and_importance() {
        use std::io::Write;
        let tmp = std::env::temp_dir().join("hms_r16_test_msg.msg");
        {
            let f = File::create(&tmp).unwrap();
            let mut comp = cfb::CompoundFile::create(f).unwrap();
            {
                let mut st = comp.create_stream("/__substg1.0_0037001F").unwrap();
                for u in "Báo cáo R16".encode_utf16() {
                    st.write_all(&u.to_le_bytes()).unwrap();
                }
            }
            {
                let mut st = comp.create_stream("/__substg1.0_10130102").unwrap();
                st.write_all(b"<html><body><b>Chao bro!</b></body></html>")
                    .unwrap();
            }
            {
                // 32-byte header + PR_CLIENT_SUBMIT_TIME (2026-12-04T12:00:00Z) + PR_IMPORTANCE (2 = high)
                let mut props = vec![0u8; 32];
                // 2026-12-04T12:00:00Z -> unix 1796385600 -> FILETIME (1796385600 + 11644473600) * 10_000_000
                let ft: u64 = (1_796_385_600u64 + 11_644_473_600u64) * 10_000_000u64;
                props.extend_from_slice(&0x0040u16.to_le_bytes());
                props.extend_from_slice(&0x0039u16.to_le_bytes());
                props.extend_from_slice(&0x00000006u32.to_le_bytes());
                props.extend_from_slice(&ft.to_le_bytes());
                props.extend_from_slice(&0x0003u16.to_le_bytes());
                props.extend_from_slice(&0x0017u16.to_le_bytes());
                props.extend_from_slice(&0x00000006u32.to_le_bytes());
                props.extend_from_slice(&2u32.to_le_bytes());
                props.extend_from_slice(&0u32.to_le_bytes());
                let mut st = comp.create_stream("/__properties_version1.0").unwrap();
                st.write_all(&props).unwrap();
            }
            comp.flush().unwrap();
        }
        let parsed = read_msg_file(&tmp).unwrap();
        let _ = std::fs::remove_file(&tmp);
        assert_eq!(parsed.subject, "Báo cáo R16");
        assert!(parsed.body_html.contains("<b>Chao bro!</b>"));
        assert_eq!(parsed.sent_at, "2026-12-04T12:00:00Z");
        assert_eq!(parsed.importance, 2);
    }

    #[test]
    fn normalize_thread_subject_strips_prefixes() {
        assert_eq!(
            normalize_thread_subject("Re: Fwd: [EXT] Trl:   Báo cáo  Quý 4 "),
            "Báo cáo Quý 4"
        );
        assert_eq!(
            normalize_thread_subject("FW: RE: Hẹn lịch họp"),
            "Hẹn lịch họp"
        );
        assert_eq!(normalize_thread_subject("   "), "");
    }

    #[test]
    fn r19_mbox_roundtrip_and_from_escaping() {
        let msgs = vec![
            ParsedMsg {
                subject: "Báo cáo tuần 49".into(),
                sender_name: "Nguyễn Sáng".into(),
                sender_email: "sang@hms.local".into(),
                to_recipients: "team@hms.local".into(),
                cc_recipients: "qa@hms.local".into(),
                body_text: "Xin chào,\nFrom team HMS cập nhật tiến độ.\nTrân trọng!".into(),
                sent_at: "2026-12-05T08:00:00Z".into(),
                importance: 2,
                message_id: "<m1@hms.local>".into(),
                ..Default::default()
            },
            ParsedMsg {
                subject: "Re: Báo cáo tuần 49".into(),
                sender_email: "lead@hms.local".into(),
                to_recipients: "sang@hms.local".into(),
                body_text: "Đã xác nhận triển khai!".into(),
                sent_at: "2026-12-05T09:15:00Z".into(),
                importance: 1,
                in_reply_to: "<m1@hms.local>".into(),
                ..Default::default()
            },
        ];
        let mbox = build_mbox(&msgs);
        assert!(mbox.contains(">From team HMS"));
        let back = parse_mbox(&mbox);
        assert_eq!(back.len(), 2);
        assert_eq!(back[0].subject, "Báo cáo tuần 49");
        assert_eq!(back[0].sender_name, "Nguyễn Sáng");
        assert_eq!(back[0].sender_email, "sang@hms.local");
        assert_eq!(back[0].importance, 2);
        assert!(back[0]
            .body_text
            .contains("From team HMS cập nhật tiến độ."));
        assert_eq!(back[1].in_reply_to, "<m1@hms.local>");
    }

    #[test]
    fn r20_rfc2047_mime_header_decoding_and_mbox() {
        use base64::engine::general_purpose::STANDARD as B64;
        use base64::Engine;
        let b64_subj = B64.encode("Báo cáo Dự án Vòng 20".as_bytes());
        let raw_hdr = format!("=?UTF-8?B?{b64_subj}?=");
        assert_eq!(decode_mime_header(&raw_hdr), "Báo cáo Dự án Vòng 20");
        assert_eq!(
            decode_mime_header("=?UTF-8?Q?Xin_ch=C3=A0o?= =?UTF-8?Q?_HMS?="),
            "Xin chào HMS"
        );
        let mbox = format!(
            "From test@hms.local Sat Dec  5 02:00:00 2026\nFrom: =?UTF-8?B?{}?= <sang@hms.local>\nSubject: {raw_hdr}\n\nNội dung thư.\n",
            B64.encode("Nguyễn Sáng".as_bytes())
        );
        let parsed = parse_mbox(&mbox);
        assert_eq!(parsed.len(), 1);
        assert_eq!(parsed[0].subject, "Báo cáo Dự án Vòng 20");
        assert_eq!(parsed[0].sender_name, "Nguyễn Sáng");
    }
}
