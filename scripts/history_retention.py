"""Keep event history from January 1 of current Beijing year minus three."""
from datetime import date, datetime
from zoneinfo import ZoneInfo


def history_cutoff(now=None):
    now = now if now is not None else datetime.now(ZoneInfo('Asia/Shanghai'))
    if isinstance(now, datetime) and now.tzinfo is not None:
        now = now.astimezone(ZoneInfo('Asia/Shanghai'))
    return date(now.year - 3, 1, 1).isoformat()


def keep_history(rows, now=None):
    cutoff = history_cutoff(now)
    def retained(row):
        value = str(row.get('data_date') or row.get('date') or '')[:10]
        try:
            return date.fromisoformat(value).isoformat() >= cutoff
        except ValueError:
            return False
    return [row for row in rows if retained(row)]


def trim_payload(payload, now=None):
    if isinstance(payload.get('history'), list):
        payload = dict(payload)
        payload['history'] = keep_history(payload['history'], now)
        payload['history_retention'] = {'calendar_years_back':3, 'start_date':history_cutoff(now)}
    return payload
