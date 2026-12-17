"""Mail date parsing utilities shared by segmented app bootstrap and helpers."""

from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from typing import Optional


RFC_INTERNALDATE_RE = re.compile(
    r'^(\d{1,2})-([A-Za-z]{3})-(\d{4}) (\d{2}):(\d{2}):(\d{2}) ([+-])(\d{2})(\d{2})$'
)
ISO_DATETIME_RE = re.compile(r'^\d{4}-\d{2}-\d{2}[T ]')
TRAILING_ZONE_NAME_RE = re.compile(r'\s+\([A-Za-z0-9_./+-]+\)$')
UNKNOWN_UTC_OFFSET_RE = re.compile(r'(?:^|\s)-0000$')
ENGLISH_MONTHS = {
    'jan': 1,
    'feb': 2,
    'mar': 3,
    'apr': 4,
    'may': 5,
    'jun': 6,
    'jul': 7,
    'aug': 8,
    'sep': 9,
    'oct': 10,
    'nov': 11,
    'dec': 12,
}


def parse_mail_datetime(value: str) -> Optional[datetime]:
    """解析常见邮件日期格式，返回本地无时区 datetime。"""
    if not value:
        return None
    try:
        value_str = str(value).strip()
        value_str = TRAILING_ZONE_NAME_RE.sub('', value_str)
        internal_match = RFC_INTERNALDATE_RE.match(value_str)
        if ISO_DATETIME_RE.match(value_str):
            normalized_iso = value_str.replace('Z', '+00:00').replace('z', '+00:00')
            parsed = datetime.fromisoformat(normalized_iso)
        elif internal_match:
            day_s, mon_s, year_s, hour_s, min_s, sec_s, sign_s, off_h_s, off_m_s = internal_match.groups()
            month_num = ENGLISH_MONTHS.get(mon_s.lower())
            if month_num is None:
                return None
            offset_minutes = int(off_h_s) * 60 + int(off_m_s)
            if sign_s == '-':
                offset_minutes = -offset_minutes
            tz = timezone(timedelta(minutes=offset_minutes))
            parsed = datetime(
                int(year_s),
                month_num,
                int(day_s),
                int(hour_s),
                int(min_s),
                int(sec_s),
                tzinfo=tz,
            )
        else:
            parsed = parsedate_to_datetime(value_str)
            if parsed.tzinfo is None and UNKNOWN_UTC_OFFSET_RE.search(value_str):
                parsed = parsed.replace(tzinfo=timezone.utc)
        if parsed.tzinfo is not None:
            return parsed.astimezone().replace(tzinfo=None)
        return parsed
    except Exception:
        return None


def parse_mail_datetime_utc(value: str) -> Optional[datetime]:
    """解析常见邮件日期格式，返回 UTC aware datetime（不受宿主机后续时区漂移影响）。"""
    if not value:
        return None
    try:
        value_str = str(value).strip()
        value_str = TRAILING_ZONE_NAME_RE.sub('', value_str)
        internal_match = RFC_INTERNALDATE_RE.match(value_str)
        if ISO_DATETIME_RE.match(value_str):
            normalized_iso = value_str.replace('Z', '+00:00').replace('z', '+00:00')
            parsed = datetime.fromisoformat(normalized_iso)
        elif internal_match:
            day_s, mon_s, year_s, hour_s, min_s, sec_s, sign_s, off_h_s, off_m_s = internal_match.groups()
            month_num = ENGLISH_MONTHS.get(mon_s.lower())
            if month_num is None:
                return None
            offset_minutes = int(off_h_s) * 60 + int(off_m_s)
            if sign_s == '-':
                offset_minutes = -offset_minutes
            tz = timezone(timedelta(minutes=offset_minutes))
            parsed = datetime(
                int(year_s),
                month_num,
                int(day_s),
                int(hour_s),
                int(min_s),
                int(sec_s),
                tzinfo=tz,
            )
        else:
            parsed = parsedate_to_datetime(value_str)
            if parsed.tzinfo is None and UNKNOWN_UTC_OFFSET_RE.search(value_str):
                parsed = parsed.replace(tzinfo=timezone.utc)
        if parsed.tzinfo is not None:
            return parsed.astimezone(timezone.utc)
        return parsed.astimezone().astimezone(timezone.utc)
    except Exception:
        return None
