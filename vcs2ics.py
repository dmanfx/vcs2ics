#!/usr/bin/env python3
"""
vcs2ics.py - Convert vCalendar 1.0 (.vcs) files to iCalendar 2.0 (.ics)

Goals:
- Outlook-friendly output: CRLF line endings, 75-octet folding using CRLF + HTAB.
- Best-effort conversion of:
  * BEGIN:EVENT -> BEGIN:VEVENT
  * BEGIN:TODO  -> BEGIN:VTODO
  * VERSION:1.0 -> VERSION:2.0
  * DCREATED -> CREATED
  * TZ / DAYLIGHT offsets -> UTC "Z" times (when possible)
  * DALARM/AALARM/MALARM/PALARM -> VALARM (best-effort)

No third-party dependencies; uses only Python stdlib.
"""

from __future__ import annotations

import argparse
import re
import uuid
import quopri
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone, date
from typing import List, Dict, Optional, Tuple


# ---------------------------
# Data model for VCALENDAR tree
# ---------------------------

@dataclass
class Component:
    name: str
    props: List[str] = field(default_factory=list)        # content lines excluding BEGIN/END
    sub: List["Component"] = field(default_factory=list)  # nested components


@dataclass
class TZInfo:
    """
    vCalendar 1.0 timezone info (best-effort):
      - std_offset_min: minutes east of UTC (local - UTC). e.g. TZ:-05 => -300
      - optional DST window: dst_start_local, dst_end_local, dst_offset_min = std + 60
    """
    std_offset_min: Optional[int] = None
    dst_offset_min: Optional[int] = None
    dst_start_local: Optional[datetime] = None
    dst_end_local: Optional[datetime] = None
    std_name: Optional[str] = None
    dst_name: Optional[str] = None

    def offset_for_local(self, dt_local: datetime) -> Optional[int]:
        if self.std_offset_min is None:
            return None

        if (
            self.dst_offset_min is not None
            and self.dst_start_local is not None
            and self.dst_end_local is not None
        ):
            # Assume dst_start/dst_end are "templates" that apply per-year.
            start = self.dst_start_local.replace(year=dt_local.year)
            end = self.dst_end_local.replace(year=dt_local.year)

            # Northern hemisphere: start <= end. Southern: wraps year-end.
            if start <= end:
                in_dst = start <= dt_local < end
            else:
                in_dst = not (end <= dt_local < start)

            return self.dst_offset_min if in_dst else self.std_offset_min

        return self.std_offset_min


# ---------------------------
# Parsing helpers
# ---------------------------

BEGIN_RE = re.compile(r"^\s*BEGIN\s*:\s*(.+?)\s*$", re.IGNORECASE)
END_RE   = re.compile(r"^\s*END\s*:\s*(.+?)\s*$", re.IGNORECASE)

OFFSET_RE = re.compile(r"^([+-])(\d{1,2})(?::?(\d{2}))?$")
DT_RE = re.compile(r"^(\d{8})(?:T(\d{2})(\d{2})(\d{2})?)?(Z)?$")


def normalize_newlines(data: bytes) -> str:
    """
    Decode as latin-1 to preserve a 1:1 mapping of bytes->chars.
    That helps with quoted-printable and odd legacy encodings.
    """
    text = data.decode("latin-1")
    return text.replace("\r\n", "\n").replace("\r", "\n")


def unfold_lines(text: str) -> List[str]:
    """
    Unfold content lines:
      A line starting with space or tab continues the previous line.
    """
    raw = text.split("\n")
    out: List[str] = []
    for line in raw:
        if line == "":
            continue
        if (line.startswith(" ") or line.startswith("\t")) and out:
            out[-1] += line[1:]
        else:
            out.append(line)
    return out


def parse_components(lines: List[str]) -> Component:
    """
    Build a component tree based on BEGIN:/END: blocks.
    """
    root: Optional[Component] = None
    stack: List[Component] = []

    for line in lines:
        m = BEGIN_RE.match(line)
        if m:
            name = m.group(1).strip()
            comp = Component(name=name)
            if stack:
                stack[-1].sub.append(comp)
            else:
                root = comp
            stack.append(comp)
            continue

        m = END_RE.match(line)
        if m:
            if stack:
                stack.pop()
            continue

        if stack:
            stack[-1].props.append(line.strip("\n"))

    if root is None:
        raise ValueError("No BEGIN:VCALENDAR found (or file is not vCalendar/iCalendar-like).")

    return root


def split_content_line(line: str) -> Tuple[str, List[Tuple[str, Optional[str]]], str]:
    """
    Split "NAME;P=V;P2=V2:VALUE" into:
      (name, [(param_k,param_v), ...], value)

    Keeps param order.
    """
    if ":" not in line:
        return line.strip(), [], ""

    left, value = line.split(":", 1)
    parts = left.split(";")
    name = parts[0].strip()

    params: List[Tuple[str, Optional[str]]] = []
    for p in parts[1:]:
        p = p.strip()
        if not p:
            continue
        if "=" in p:
            k, v = p.split("=", 1)
            params.append((k.strip(), v.strip()))
        else:
            params.append((p.strip(), None))

    return name, params, value


def rebuild_content_line(name: str, params: List[Tuple[str, Optional[str]]], value: str) -> str:
    out = name
    for k, v in params:
        if v is None:
            out += f";{k}"
        else:
            out += f";{k}={v}"
    return out + ":" + value


def params_to_dict(params: List[Tuple[str, Optional[str]]]) -> Dict[str, List[str]]:
    d: Dict[str, List[str]] = {}
    for k, v in params:
        ku = k.upper()
        d.setdefault(ku, []).append("" if v is None else v)
    return d


# ---------------------------
# vCalendar -> iCalendar conversions
# ---------------------------

TEXT_PROPS = {"SUMMARY", "DESCRIPTION", "LOCATION", "COMMENT", "CATEGORIES", "RESOURCES"}

DATE_TIME_PROPS = {
    "DTSTART", "DTEND", "DUE", "COMPLETED", "DCREATED", "LAST-MODIFIED", "DTSTAMP", "RECURRENCE-ID",
    "CREATED",
}
LIST_DATE_TIME_PROPS = {"EXDATE", "RDATE"}


def parse_tz_offset_to_minutes(offset_str: str) -> Optional[int]:
    """
    vCalendar TZ format examples: -05, +05:30
    Returns minutes east of UTC (local - UTC).
    """
    s = offset_str.strip()
    m = OFFSET_RE.match(s)
    if not m:
        return None

    sign = 1 if m.group(1) == "+" else -1
    hours = int(m.group(2))
    mins = int(m.group(3) or "0")
    return sign * (hours * 60 + mins)


def parse_vcal_dt(value: str) -> Tuple[str, Optional[datetime], Optional[date], bool]:
    """
    Returns (kind, dt, d, is_utc):
      kind: DATE-TIME | DATE | OTHER
    """
    v = value.strip()
    m = DT_RE.match(v)
    if not m:
        return "OTHER", None, None, False

    ymd = m.group(1)
    has_time = m.group(2) is not None
    is_utc = bool(m.group(5))

    year = int(ymd[0:4])
    month = int(ymd[4:6])
    day = int(ymd[6:8])

    if not has_time:
        return "DATE", None, date(year, month, day), False

    hh = int(m.group(2))
    mm = int(m.group(3))
    ss = int(m.group(4) or "0")
    dt = datetime(year, month, day, hh, mm, ss)
    return "DATE-TIME", dt, None, is_utc


def format_dt(dt: datetime, as_utc: bool) -> str:
    return dt.strftime("%Y%m%dT%H%M%SZ" if as_utc else "%Y%m%dT%H%M%S")


def convert_dt_value(value: str, tzinfo: TZInfo) -> str:
    """
    Convert a single vCalendar datetime/date to iCalendar:
      - Keep DATE as YYYYMMDD.
      - If datetime already ends in Z => keep as UTC.
      - If datetime is "floating" and tzinfo is available => convert to UTC and append Z.
      - Otherwise keep floating format.
    """
    kind, dt, d, is_utc = parse_vcal_dt(value)

    if kind == "DATE":
        return d.strftime("%Y%m%d") if d else value

    if kind != "DATE-TIME" or dt is None:
        return value

    if is_utc:
        return format_dt(dt, True)

    offset = tzinfo.offset_for_local(dt)
    if offset is None:
        return format_dt(dt, False)  # floating

    # offset is (local - UTC). Therefore UTC = local - offset.
    dt_utc = dt - timedelta(minutes=offset)
    return format_dt(dt_utc, True)


def convert_list_dt_value(value: str, tzinfo: TZInfo) -> str:
    """
    vCalendar often uses semicolons for lists; iCalendar uses commas.
    EXDATE:1996...Z;1996...Z -> EXDATE:...Z,...Z
    """
    items = [v for v in value.strip().split(";") if v != ""]
    if len(items) <= 1:
        return convert_dt_value(value.strip(), tzinfo)

    return ",".join(convert_dt_value(it.strip(), tzinfo) for it in items)


def ical_escape_text(s: str) -> str:
    """
    Minimal iCalendar TEXT escaping (RFC5545-ish):
      backslash, semicolon, comma, newline
    """
    s = s.replace("\\", "\\\\")
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = s.replace("\n", "\\n")
    s = s.replace(";", r"\;").replace(",", r"\,")
    return s


def decode_quoted_printable_if_needed(
    name: str,
    params: List[Tuple[str, Optional[str]]],
    value: str
) -> Tuple[List[Tuple[str, Optional[str]]], str]:
    """
    vCalendar can carry ENCODING=QUOTED-PRINTABLE;CHARSET=...
    We decode it and remove those params.

    NOTE: Some vCalendar generators combine quoted-printable soft breaks with vCalendar folding.
    After unfolding, soft breaks can become "naked '='". We remove '=' that are not followed by 2 hex digits.
    """
    d = params_to_dict(params)
    enc = (d.get("ENCODING", [""])[0] or "").upper()
    if enc != "QUOTED-PRINTABLE":
        return params, value

    raw_bytes = value.encode("latin-1", errors="replace")
    raw_bytes = re.sub(rb"=(?![0-9A-Fa-f]{2})", b"", raw_bytes)  # strip invalid '='

    decoded_bytes = quopri.decodestring(raw_bytes)

    charset = d.get("CHARSET", [None])[0]
    decoded_text: Optional[str] = None

    for cs in [charset, "utf-8", "cp1252", "latin-1"]:
        if not cs:
            continue
        try:
            decoded_text = decoded_bytes.decode(cs, errors="strict")
            break
        except Exception:
            continue

    if decoded_text is None:
        decoded_text = decoded_bytes.decode("latin-1", errors="replace")

    new_params = [(k, v) for (k, v) in params if k.upper() not in ("ENCODING", "CHARSET")]

    if name.upper() in TEXT_PROPS:
        decoded_text = ical_escape_text(decoded_text)
    else:
        decoded_text = decoded_text.replace("\r\n", "\n").replace("\r", "\n")

    return new_params, decoded_text


def map_component_name(name: str) -> str:
    u = name.upper()
    if u == "EVENT":
        return "VEVENT"
    if u == "TODO":
        return "VTODO"
    return u


def convert_categories_value(value: str) -> str:
    # vCalendar uses semicolons; iCalendar uses commas for TEXT lists.
    parts = [p.strip() for p in value.strip().split(";") if p.strip()]
    return value.strip() if len(parts) <= 1 else ",".join(parts)


def normalize_status(comp_name: str, status_value: str) -> Tuple[Optional[str], Optional[str]]:
    """
    For VEVENT: keep only standard STATUS values; move others to X-VCS-STATUS
    For VTODO: map a few common ones.
    """
    v = status_value.strip()
    vu = v.upper()
    cname = comp_name.upper()

    if cname == "VEVENT":
        allowed = {"TENTATIVE", "CONFIRMED", "CANCELLED"}
        if vu in allowed:
            return vu, None
        return None, v

    if cname == "VTODO":
        mapping = {
            "NEEDS ACTION": "NEEDS-ACTION",
            "NEEDS-ACTION": "NEEDS-ACTION",
            "COMPLETED": "COMPLETED",
            "CANCELLED": "CANCELLED",
            "IN PROCESS": "IN-PROCESS",
            "IN-PROCESS": "IN-PROCESS",
        }
        if vu in mapping:
            return mapping[vu], None
        return None, v

    return v, None


def ensure_uid(props: List[str]) -> List[str]:
    if any(split_content_line(p)[0].upper() == "UID" for p in props):
        return props
    return props + [f"UID:{uuid.uuid4()}@vcs2ics"]


def ensure_dtstamp(props: List[str], now_utc: datetime) -> List[str]:
    if any(split_content_line(p)[0].upper() == "DTSTAMP" for p in props):
        return props
    return props + [f"DTSTAMP:{now_utc.strftime('%Y%m%dT%H%M%SZ')}"]


def convert_attendee_line(line: str) -> str:
    """
    Best-effort:
      - If value looks like an email, prefix with mailto:
      - Convert vCalendar ATTENDEE;STATUS=... to iCalendar PARTSTAT=...
      - Extract "Name <email>" into CN param (when possible)
    """
    name, params, value = split_content_line(line)
    nu = name.upper()
    if nu not in {"ATTENDEE", "ORGANIZER"}:
        return line

    v = value.strip()
    if v.lower().startswith("mailto:"):
        return line

    cn: Optional[str] = None
    email: Optional[str] = None

    m = re.match(r'^(?:"?([^"]+)"?\s*)?<([^>]+)>$', v)
    if m:
        cn = (m.group(1) or "").strip() or None
        email = m.group(2).strip()
    else:
        m2 = re.match(r"^(.*?)<([^>]+)>$", v)
        if m2:
            cn = m2.group(1).strip() or None
            email = m2.group(2).strip()
        elif "@" in v and " " not in v and ":" not in v:
            email = v

    if not email:
        return line

    new_params: List[Tuple[str, Optional[str]]] = []
    for k, pv in params:
        if k.upper() == "STATUS" and pv is not None:
            new_params.append(("PARTSTAT", pv))
        else:
            new_params.append((k, pv))

    if cn and not any(k.upper() == "CN" for k, _ in new_params):
        cn_val = cn.replace('"', r"\"")
        if any(ch in cn_val for ch in [";", ":", ","]):
            cn_val = f'"{cn_val}"'
        new_params.append(("CN", cn_val))

    return rebuild_content_line(name, new_params, "mailto:" + email)


def convert_alarm_to_valarm(prop_name: str, prop_value: str, tzinfo: TZInfo) -> Optional[Component]:
    """
    vCalendar reminder properties (best-effort) -> VALARM.

    DALARM: runTime;snooze;repeat;displayString
    AALARM: runTime;snooze;repeat;audioContent
    MALARM: runTime;snooze;repeat;email;note
    PALARM: runTime;snooze;repeat;procedureName

    We translate into:
      VALARM { ACTION, TRIGGER;VALUE=DATE-TIME, (DURATION/REPEAT), DESCRIPTION/... }

    If no runTime => cannot form a meaningful TRIGGER => return None.
    """
    pname = prop_name.upper()
    parts = prop_value.split(";")

    while len(parts) < 4:
        parts.append("")

    run_time = parts[0].strip()
    snooze = parts[1].strip()
    repeat = parts[2].strip()
    tail = ";".join(parts[3:]).strip()

    if not run_time:
        return None

    trigger = convert_dt_value(run_time, tzinfo)

    valarm = Component(name="VALARM")
    # ACTION first is conventional (not required)
    if pname == "DALARM":
        valarm.props.append("ACTION:DISPLAY")
    elif pname == "AALARM":
        valarm.props.append("ACTION:AUDIO")
    elif pname == "MALARM":
        valarm.props.append("ACTION:EMAIL")
    elif pname == "PALARM":
        # PROCEDURE is not standard in RFC 5545; we degrade to DISPLAY for safety.
        valarm.props.append("ACTION:DISPLAY")
    else:
        return None

    valarm.props.append(f"TRIGGER;VALUE=DATE-TIME:{trigger}")

    if snooze:
        valarm.props.append(f"DURATION:{snooze}")
    if repeat:
        try:
            int(repeat)
            valarm.props.append(f"REPEAT:{repeat}")
        except ValueError:
            pass

    if pname == "DALARM":
        valarm.props.append(f"DESCRIPTION:{ical_escape_text(tail or 'Reminder')}")
    elif pname == "AALARM":
        # ATTACH can be a URI (best-effort).
        if tail:
            valarm.props.append(f"ATTACH:{tail}")
    elif pname == "MALARM":
        addr = parts[3].strip() if len(parts) >= 4 else ""
        note = ";".join(parts[4:]).strip() if len(parts) >= 5 else ""
        if addr and not addr.lower().startswith("mailto:") and "@" in addr:
            addr = "mailto:" + addr
        if addr:
            valarm.props.append(f"ATTENDEE:{addr}")
        valarm.props.append("SUMMARY:Reminder")
        valarm.props.append(f"DESCRIPTION:{ical_escape_text(note or 'Reminder')}")
    elif pname == "PALARM":
        valarm.props.append(f"DESCRIPTION:{ical_escape_text(tail or 'Procedure reminder')}")
    return valarm


def extract_tzinfo_from_calendar_props(props: List[str]) -> TZInfo:
    """
    Pull TZ and DAYLIGHT calendar props from vCalendar (best-effort).
    """
    tz = TZInfo()
    tz_prop: Optional[str] = None
    daylight_prop: Optional[str] = None

    for line in props:
        name, _, value = split_content_line(line)
        if name.upper() == "TZ":
            tz_prop = value.strip()
        elif name.upper() == "DAYLIGHT":
            daylight_prop = value.strip()

    if daylight_prop:
        parts = daylight_prop.split(";")
        flag = (parts[0].strip().upper() if parts else "FALSE")
        if flag == "TRUE":
            if len(parts) >= 2:
                tz.std_offset_min = parse_tz_offset_to_minutes(parts[1]) or tz.std_offset_min

            if len(parts) >= 4:
                k1, dt_start, _, _ = parse_vcal_dt(parts[2].strip())
                k2, dt_end, _, _ = parse_vcal_dt(parts[3].strip())
                if k1 == "DATE-TIME" and dt_start:
                    tz.dst_start_local = dt_start
                if k2 == "DATE-TIME" and dt_end:
                    tz.dst_end_local = dt_end

            if len(parts) >= 6:
                tz.std_name = parts[4].strip() or None
                tz.dst_name = parts[5].strip() or None

            if tz.std_offset_min is not None:
                tz.dst_offset_min = tz.std_offset_min + 60

    if tz_prop:
        tz.std_offset_min = parse_tz_offset_to_minutes(tz_prop) or tz.std_offset_min
        if (
            tz.dst_offset_min is None
            and tz.std_offset_min is not None
            and tz.dst_start_local is not None
            and tz.dst_end_local is not None
        ):
            tz.dst_offset_min = tz.std_offset_min + 60

    return tz


def convert_component(comp: Component, tzinfo: TZInfo, now_utc: datetime) -> Component:
    """
    Recursively convert a vCalendar component tree to iCalendar-ish.
    """
    new_name = map_component_name(comp.name)
    out = Component(name=new_name)

    valarms: List[Component] = []

    for line in comp.props:
        name, params, value = split_content_line(line)
        nu = name.upper()

        # DCREATED -> CREATED
        if nu == "DCREATED":
            name = "CREATED"
            nu = "CREATED"

        # Decode quoted-printable if present
        params, value = decode_quoted_printable_if_needed(name, params, value)

        # Remove vCalendar TZ/DAYLIGHT at calendar level (we normalize to UTC when we can)
        if new_name == "VCALENDAR" and nu in {"TZ", "DAYLIGHT"}:
            continue

        # Alarms -> VALARM
        if new_name in {"VEVENT", "VTODO"} and nu in {"AALARM", "DALARM", "MALARM", "PALARM"}:
            va = convert_alarm_to_valarm(nu, value, tzinfo)
            if va:
                valarms.append(va)
            else:
                out.props.append(rebuild_content_line("X-VCS-" + nu, params, value))
            continue

        # ATTENDEE/ORGANIZER normalization
        if nu in {"ATTENDEE", "ORGANIZER"}:
            out.props.append(convert_attendee_line(rebuild_content_line(name, params, value)))
            continue

        # Categories list separator
        if nu == "CATEGORIES":
            out.props.append(rebuild_content_line(name, params, convert_categories_value(value)))
            continue

        # Datetime conversions
        if nu in DATE_TIME_PROPS:
            out.props.append(rebuild_content_line(name, params, convert_dt_value(value, tzinfo)))
            continue

        if nu in LIST_DATE_TIME_PROPS:
            out.props.append(rebuild_content_line(name, params, convert_list_dt_value(value, tzinfo)))
            continue

        # STATUS normalization
        if nu == "STATUS" and new_name in {"VEVENT", "VTODO"}:
            new_status, x_status = normalize_status(new_name, value)
            if new_status is not None:
                out.props.append(rebuild_content_line("STATUS", params, new_status))
            if x_status is not None:
                out.props.append(f"X-VCS-STATUS:{ical_escape_text(x_status)}")
            continue

        out.props.append(rebuild_content_line(name, params, value))

    # Recurse for nested components (rare in vCalendar 1.0, but possible)
    for child in comp.sub:
        out.sub.append(convert_component(child, tzinfo, now_utc))

    # Attach VALARM components (converted from vCalendar alarm props)
    out.sub.extend(valarms)

    # Calendar-level mandatory props for iCalendar
    if new_name == "VCALENDAR":
        # VERSION must be 2.0
        has_version = any(split_content_line(p)[0].upper() == "VERSION" for p in out.props)
        if not has_version:
            out.props.insert(0, "VERSION:2.0")
        else:
            out.props = [
                ("VERSION:2.0" if split_content_line(p)[0].upper() == "VERSION" else p)
                for p in out.props
            ]

        # PRODID is required in iCalendar
        if not any(split_content_line(p)[0].upper() == "PRODID" for p in out.props):
            out.props.insert(0, "PRODID:-//vcs2ics//EN")

        # CALSCALE recommended
        if not any(split_content_line(p)[0].upper() == "CALSCALE" for p in out.props):
            out.props.append("CALSCALE:GREGORIAN")

    # Ensure UID and DTSTAMP for events/todos
    if new_name in {"VEVENT", "VTODO"}:
        out.props = ensure_uid(out.props)
        out.props = ensure_dtstamp(out.props, now_utc)

    return out


def component_to_lines(comp: Component) -> List[str]:
    lines = [f"BEGIN:{comp.name}"]
    lines.extend(comp.props)
    for child in comp.sub:
        lines.extend(component_to_lines(child))
    lines.append(f"END:{comp.name}")
    return lines


# ---------------------------
# Folding / output (Outlook-friendly)
# ---------------------------

def fold_ical_line(
    line: str,
    first_limit: int = 75,
    cont_limit: int = 74,
    fold_ws: str = "\t",
) -> List[str]:
    """
    Fold to 75 octets (excluding CRLF). Continuation lines start with HTAB by default.
    Uses UTF-8 octet counting and avoids splitting mid-character.
    """
    b = line.encode("utf-8")
    if len(b) <= first_limit:
        return [line]

    def take_chunk(buf: bytes, limit: int) -> Tuple[bytes, bytes]:
        if len(buf) <= limit:
            return buf, b""
        cut = buf[:limit]
        while True:
            try:
                cut.decode("utf-8")
                break
            except UnicodeDecodeError:
                cut = cut[:-1]
                if not cut:
                    cut = buf[:limit]
                    break
        rest = buf[len(cut):]
        return cut, rest

    out: List[str] = []

    first, rest = take_chunk(b, first_limit)
    out.append(first.decode("utf-8", errors="replace"))

    while rest:
        chunk, rest = take_chunk(rest, cont_limit)
        out.append(fold_ws + chunk.decode("utf-8", errors="replace"))

    return out


def lines_to_ics_bytes(lines: List[str]) -> bytes:
    folded: List[str] = []
    for ln in lines:
        folded.extend(fold_ical_line(ln, fold_ws="\t"))
    text = "\r\n".join(folded) + "\r\n"
    return text.encode("utf-8")


def vcs_bytes_to_ics_bytes(data: bytes) -> bytes:
    now_utc = datetime.now(timezone.utc).replace(tzinfo=None)  # naive UTC for formatting
    text = normalize_newlines(data)
    lines = unfold_lines(text)
    root = parse_components(lines)

    tzinfo = extract_tzinfo_from_calendar_props(root.props)
    converted_root = convert_component(root, tzinfo, now_utc)

    out_lines = component_to_lines(converted_root)
    return lines_to_ics_bytes(out_lines)


# ---------------------------
# CLI
# ---------------------------

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert vCalendar 1.0 .vcs files to iCalendar 2.0 .ics (Outlook-friendly)."
    )
    parser.add_argument("input_vcs", help="Path to input .vcs file")
    parser.add_argument(
        "output_ics",
        nargs="?",
        help="Path to output .ics file (default: same name with .ics extension)",
    )
    args = parser.parse_args()

    in_path = args.input_vcs
    out_path = args.output_ics
    if not out_path:
        if in_path.lower().endswith(".vcs"):
            out_path = in_path[:-4] + ".ics"
        else:
            out_path = in_path + ".ics"

    with open(in_path, "rb") as f:
        data = f.read()

    ics_bytes = vcs_bytes_to_ics_bytes(data)

    with open(out_path, "wb") as f:
        f.write(ics_bytes)

    print(f"Wrote: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
