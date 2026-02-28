from datetime import timedelta
from django.db.models import Q
from django.utils import timezone
from django.utils.html import format_html

# --------------------------------------------------
# Helpers
# --------------------------------------------------

def _today():
    return timezone.localdate()


def expiry_bucket(d):
    """
    Returns bucket for UI badge:
    expired | today | d1 | d7 | d15 | d30 | d60 | d180 | ok
    """
    if not d:
        return None

    today = _today()
    delta = (d - today).days

    if delta < 0:
        return "expired"
    if delta == 0:
        return "today"
    if delta <= 1:
        return "d1"
    if delta <= 7:
        return "d7"
    if delta <= 15:
        return "d15"
    if delta <= 30:
        return "d30"
    if delta <= 60:
        return "d60"
    if delta <= 180:
        return "d180"
    return "ok"


# --------------------------------------------------
# Badge renderer (USED BY LIST UI)
# --------------------------------------------------

from django.utils import timezone

def badge_html(d):
    """
    Shows date with exact remaining days based on today.
    - If d is empty -> ""
    - If expired -> red 'Expired (X days ago)'
    - If future -> green/yellow + '(X days)'
    """
    if not d:
        return ""

    today = timezone.localdate()
    days = (d - today).days

    # expired
    if days < 0:
        return f'<span class="badge bg-danger">{d:%d-%m-%Y} (Expired {-days} days ago)</span>'

    # due today
    if days == 0:
        return f'<span class="badge bg-danger">{d:%d-%m-%Y} (Today)</span>'

    # color rules (you can tweak)
    if days <= 7:
        css = "bg-danger"
    elif days <= 30:
        css = "bg-warning text-dark"
    else:
        css = "bg-success"

    return f'<span class="badge {css}">{d:%d-%m-%Y} ({days} days)</span>'


# --------------------------------------------------
# Expiry filter (BACKWARD COMPATIBLE)
# --------------------------------------------------

def apply_expiry_filter(qs, date_fields=None, mode=None, **kwargs):
    """
    Backward-compatible expiry filter.

    Supports:
      apply_expiry_filter(qs, ["passport_expiry"], "d7")
      apply_expiry_filter(qs, fields=[...], mode="d7")
      apply_expiry_filter(qs, field="passport_expiry", mode="d7")
      apply_expiry_filter(qs, expiry_field="passport_expiry", mode="d7")
    """

    # support old keyword callers
    if mode is None:
        mode = kwargs.get("mode")

    single = kwargs.get("field") or kwargs.get("expiry_field")

    if date_fields is None:
        date_fields = kwargs.get("date_fields") or kwargs.get("fields") or []

    if isinstance(date_fields, str):
        date_fields = [date_fields]

    if single:
        date_fields = [single]

    if not date_fields or not mode:
        return qs

    today = _today()

    # exact-today support
    if mode == "today":
        q = Q()
        for f in date_fields:
            q |= Q(**{f"{f}__exact": today})
        return qs.filter(q)

    if mode == "expired":
        q = Q()
        for f in date_fields:
            q |= Q(**{f"{f}__lt": today})
        return qs.filter(q)

    days_map = {
        "d1": 1,
        "d7": 7,
        "d15": 15,
        "d30": 30,
        "d60": 60,
        "d180": 180,
    }

    if mode in days_map:
        end = today + timedelta(days=days_map[mode])
        q = Q()
        for f in date_fields:
            q |= Q(**{f"{f}__gte": today, f"{f}__lte": end})
        return qs.filter(q)

    return qs
