import json
import calendar
import copy
import datetime
import re
from decimal import Decimal
from io import BytesIO
from datetime import timedelta, date, datetime as dt_datetime

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.core.serializers.json import DjangoJSONEncoder
from django.db.models import Q, Max
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone

from openpyxl import Workbook
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

# ✅ expiry helpers (make sure these exist in core/expiry.py)
from .expiry import badge_html

# ✅ importer (your importers.py signature is: import_xlsx(module, file_obj, dry_run=False)
from .importers import import_xlsx, get_import_config

from .models import (
    Employee, Vehicle, MVPI, DriverCard, OperationCard,
    DriverAuthorization, TrafficViolation, Mobilization, GPSDataCard,
    ExpiryUpdateLog, StandbyEntry
)

from .forms import (
    EmployeeForm, VehicleForm, MVPIForm, DriverCardForm, OperationCardForm,
    DriverAuthorizationForm, TrafficViolationForm, MobilizationForm, GPSDeviceForm,
    StandbyEntryForm
)

# ============================================================
# Helpers
# ============================================================

def _json_safe(obj):
    """
    Recursively convert non-JSON-safe types to safe values.
    Keeps Decimal as string to avoid precision loss.
    Used ONLY for displaying import results in UI.
    """
    if obj is None:
        return None

    if isinstance(obj, (bool, int, float, str)):
        return obj

    if isinstance(obj, Decimal):
        return str(obj)

    if isinstance(obj, (date, dt_datetime)):
        try:
            if isinstance(obj, dt_datetime) and timezone.is_aware(obj):
                obj = timezone.localtime(obj)
        except Exception:
            pass
        return obj.isoformat()

    if isinstance(obj, dict):
        return {str(k): _json_safe(v) for k, v in obj.items()}

    if isinstance(obj, (list, tuple, set)):
        return [_json_safe(x) for x in obj]

    if isinstance(obj, (bytes, bytearray)):
        try:
            return obj.decode("utf-8", errors="replace")
        except Exception:
            return str(obj)

    return str(obj)


def _pretty_json(obj) -> str:
    """
    Prefer DjangoJSONEncoder, fallback to recursive conversion.
    """
    try:
        return json.dumps(obj, indent=2, ensure_ascii=False, cls=DjangoJSONEncoder)
    except TypeError:
        return json.dumps(_json_safe(obj), indent=2, ensure_ascii=False)


def _month_range(month_str: str):
    """
    month_str = 'YYYY-MM' e.g. '2026-03'
    returns (start_date, end_date) inclusive
    """
    y, m = [int(x) for x in month_str.split("-")]
    last_day = calendar.monthrange(y, m)[1]
    return date(y, m, 1), date(y, m, last_day)


def _fmt_date(d):
    """DD-MM-YYYY everywhere (non-badge)"""
    if not d:
        return ""
    try:
        return d.strftime("%d-%m-%Y")
    except Exception:
        return str(d)


def _active_qs(model):
    """Soft delete compatible"""
    return model.objects.filter(deleted_at__isnull=True).order_by("-created_at")


def _confirm_delete(request, obj, back_url, label="record"):
    if request.method == "POST":
        obj.deleted_at = obj.deleted_at or timezone.now()
        obj.save()
        messages.success(request, "Deleted.")
        return redirect(back_url)

    return render(request, "core/confirm_delete.html", {
        "message": f"Are you sure you want to delete this {label}?",
        "back_url": back_url,
    })


def _log_expiry_changes(request, obj_before, obj_after, rules: list[dict]):
    """
    rules = [
      {
        "category": "passport",
        "field": "passport_expiry",
        "ref1": lambda o: o.passport_number,
        "display": lambda o: f"{o.employee_id} - {o.name}",
      },
      ...
    ]
    """
    user = getattr(request, "user", None)
    for r in rules:
        field = r["field"]
        old = getattr(obj_before, field, None)
        new = getattr(obj_after, field, None)

        # only log if value actually changed
        if old != new:
            ExpiryUpdateLog.objects.create(
                updated_by=user if (user and getattr(user, "is_authenticated", False)) else None,
                model_name=obj_after.__class__.__name__,
                object_id=str(obj_after.pk),
                category=r["category"],
                field_name=field,
                old_value=old,
                new_value=new,
                ref1=(r.get("ref1")(obj_after) if r.get("ref1") else ""),
                ref2=(r.get("ref2")(obj_after) if r.get("ref2") else ""),
                display_name=(r.get("display")(obj_after) if r.get("display") else ""),
            )


def _render_form(request, title, form_class, instance, back_url):
    """
    Safe replacement:
    - Works exactly like your original for create/update.
    - When editing (instance != None), it logs expiry changes to ExpiryUpdateLog.
    - Does NOT break non-expiry forms.
    """
    if request.method == "POST":
        form = form_class(request.POST, instance=instance)
        if form.is_valid():

            # snapshot BEFORE save (edit only)
            before = copy.copy(instance) if instance is not None else None

            saved = form.save()

            # log changes (edit only)
            if before is not None:
                model_name = saved.__class__.__name__

                if model_name == "Employee":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "passport", "field": "passport_expiry",
                         "ref1": lambda o: o.passport_number or "",
                         "display": lambda o: f"{o.employee_id} - {o.name}"},
                        {"category": "iqama", "field": "iqama_expiry",
                         "ref1": lambda o: o.iqama_number or "",
                         "display": lambda o: f"{o.employee_id} - {o.name}"},
                        {"category": "dl", "field": "dl_expiry",
                         "ref1": lambda o: o.iqama_number or "",
                         "display": lambda o: f"{o.employee_id} - {o.name}"},
                        {"category": "med_insurance", "field": "med_insurance_expiry",
                         "ref1": lambda o: o.iqama_number or "",
                         "display": lambda o: f"{o.employee_id} - {o.name}"},
                    ])

                elif model_name == "Vehicle":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "istimara", "field": "istimara_expiry",
                         "ref1": lambda o: o.istimara_no or "",
                         "display": lambda o: f"{o.door_no} - {(o.plate_no or '')}"},
                    ])

                elif model_name == "MVPI":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "mvpi", "field": "mvpi_expiry",
                         "ref1": lambda o: o.cr or "",
                         "display": lambda o: f"{o.door_no or ''} - {o.plate_no or ''}"},
                    ])

                elif model_name == "OperationCard":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "operation", "field": "expiry_date",
                         "ref1": lambda o: o.card_number or "",
                         "display": lambda o: f"{o.vehicle_door_no or ''} - {o.plate_no or ''}"},
                    ])

                elif model_name == "DriverCard":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "drivercard", "field": "expiry_date",
                         "ref1": lambda o: o.card_number or "",
                         "display": lambda o: f"{o.driver_name or ''} - {o.driver_id or ''}"},
                    ])

                elif model_name == "DriverAuthorization":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "driverauth", "field": "end_date",
                         "ref1": lambda o: o.driver_name or "",
                         "display": lambda o: f"{o.driver_name or ''} - {o.door_no or ''} - {o.plate_no or ''}"},
                    ])

                elif model_name == "GPSDataCard":
                    _log_expiry_changes(request, before, saved, [
                        {"category": "gps", "field": "expiry_date",
                         "ref1": lambda o: o.device_id or "",
                         "display": lambda o: f"{o.vehicle_door_no or ''}"},
                    ])

            messages.success(request, "Saved successfully.")
            return redirect(back_url)

        messages.error(request, "Please fix the errors and try again.")
    else:
        form = form_class(instance=instance)

    return render(request, "core/form.html", {
        "title": title,
        "form": form,
        "back_url": back_url
    })


def _apply_expiry_filter_local(qs, date_fields, mode, expiry_field=None):
    """
    Supports:
      expired, today, d1, d7, d15, d30, d60, d180, d90, d360
    If expiry_field provided, it must be one of date_fields.
    """
    today = timezone.localdate()

    if not date_fields:
        return qs

    fields = list(date_fields)

    if expiry_field and expiry_field in fields:
        fields = [expiry_field]

    if mode == "expired":
        q = Q()
        for f in fields:
            q |= Q(**{f"{f}__lt": today})
        return qs.filter(q)

    if mode == "today":
        q = Q()
        for f in fields:
            q |= Q(**{f"{f}": today})
        return qs.filter(q)

    # d7, d15, d30, ...
    if mode.startswith("d"):
        try:
            days = int(mode[1:])
        except ValueError:
            return qs

        end = today + timedelta(days=days)
        q = Q()
        for f in fields:
            q |= Q(**{f"{f}__gte": today, f"{f}__lte": end})
        return qs.filter(q)

    return qs


def _render_list(request, title, qs, headers, row_builder, create_url, import_url, template_url):
    """
    row_builder = {
      "search": fn(qs, q)->qs,
      "row": fn(obj)-> {"cells":[], "edit_url":"", "delete_url":""},
      optional:
        "expiry": {
            "fields": ["field1","field2"],
            "labels": {"field1":"Label 1"}
        }
    }

    URL params:
      ?q=...
      ?expiry=expired|today|d1|d7|d15|d30|d60|d90|d180|d360
      ?expiry_field=passport_expiry (employees only)
      ?tab=passport (home page tab preserve)
    """

    # --- Search ---
    q = request.GET.get("q", "").strip()
    if q and row_builder and "search" in row_builder:
        qs = row_builder["search"](qs, q)

    # --- Expiry filter ---
    expiry_cfg = row_builder.get("expiry") if row_builder else None
    expiry_mode = (request.GET.get("expiry") or "").strip()
    expiry_field = (request.GET.get("expiry_field") or "").strip()

    if expiry_cfg and expiry_mode:
        allowed_fields = expiry_cfg.get("fields", []) or []
        qs = _apply_expiry_filter_local(
            qs,
            date_fields=allowed_fields,
            mode=expiry_mode,
            expiry_field=expiry_field or None
        )

    # --- Pagination ---
    paginator = Paginator(qs, 50)
    page_number = request.GET.get("page")
    page_obj = paginator.get_page(page_number)

    # --- Rows ---
    rows = [row_builder["row"](obj) for obj in page_obj.object_list]

    # --- Keep tab/q/expiry values in template ---
    tab = (request.GET.get("tab") or "").strip()

    return render(request, "core/list.html", {
        "title": title,
        "headers": headers,
        "rows": rows,
        "q": q,

        "create_url": create_url,
        "import_url": import_url,
        "template_url": template_url,
        "page_obj": page_obj,

        "expiry_mode": expiry_mode,
        "expiry_field": expiry_field,
        "expiry_filters": expiry_cfg,
        "expiry_labels": (expiry_cfg.get("labels") if expiry_cfg else {}),

        "tab": tab,
    })


# ============================================================
# HOME (Landing)
# ============================================================

@login_required
def home(request):
    today = timezone.localdate()

    def count_window(model, field, mode: str):
        """
        mode:
          - today
          - d7/d15/d30/d60/d90/d180/d360
          - expired
        NULLs are NOT counted.
        """
        qs = _active_qs(model)

        if mode == "expired":
            return qs.filter(**{f"{field}__lt": today}).count()

        if mode == "today":
            return qs.filter(**{field: today}).count()

        if mode.startswith("d"):
            days = int(mode[1:])
            end = today + timedelta(days=days)
            return qs.filter(**{f"{field}__gte": today, f"{field}__lte": end}).count()

        return 0

    tabs = [
        # =========================
        # EMPLOYEES
        # =========================
        {
            "key": "passport",
            "title": "Passport",
            "cards": [
                {"label": "Today", "count": count_window(Employee, "passport_expiry", "today"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=today&tab=passport"},
                {"label": "Next 7 days", "count": count_window(Employee, "passport_expiry", "d7"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d7&tab=passport"},
                {"label": "Next 15 days", "count": count_window(Employee, "passport_expiry", "d15"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d15&tab=passport"},
                {"label": "Next 30 days", "count": count_window(Employee, "passport_expiry", "d30"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d30&tab=passport"},
                {"label": "Next 60 days", "count": count_window(Employee, "passport_expiry", "d60"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d60&tab=passport"},
                {"label": "Next 90 days", "count": count_window(Employee, "passport_expiry", "d90"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d90&tab=passport"},
                {"label": "Next 180 days", "count": count_window(Employee, "passport_expiry", "d180"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d180&tab=passport"},
                {"label": "Next 360 days", "count": count_window(Employee, "passport_expiry", "d360"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=d360&tab=passport"},
                {"label": "Expired", "count": count_window(Employee, "passport_expiry", "expired"),
                 "href": "/employees/?expiry_field=passport_expiry&expiry=expired&tab=passport"},
            ],
        },
        {
            "key": "iqama",
            "title": "Iqama",
            "cards": [
                {"label": "Today", "count": count_window(Employee, "iqama_expiry", "today"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=today&tab=iqama"},
                {"label": "Next 7 days", "count": count_window(Employee, "iqama_expiry", "d7"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d7&tab=iqama"},
                {"label": "Next 15 days", "count": count_window(Employee, "iqama_expiry", "d15"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d15&tab=iqama"},
                {"label": "Next 30 days", "count": count_window(Employee, "iqama_expiry", "d30"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d30&tab=iqama"},
                {"label": "Next 60 days", "count": count_window(Employee, "iqama_expiry", "d60"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d60&tab=iqama"},
                {"label": "Next 90 days", "count": count_window(Employee, "iqama_expiry", "d90"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d90&tab=iqama"},
                {"label": "Next 180 days", "count": count_window(Employee, "iqama_expiry", "d180"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=d180&tab=iqama"},
                {"label": "Expired", "count": count_window(Employee, "iqama_expiry", "expired"),
                 "href": "/employees/?expiry_field=iqama_expiry&expiry=expired&tab=iqama"},
            ],
        },
        {
            "key": "dl",
            "title": "DL",
            "cards": [
                {"label": "Today", "count": count_window(Employee, "dl_expiry", "today"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=today&tab=dl"},
                {"label": "Next 7 days", "count": count_window(Employee, "dl_expiry", "d7"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d7&tab=dl"},
                {"label": "Next 15 days", "count": count_window(Employee, "dl_expiry", "d15"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d15&tab=dl"},
                {"label": "Next 30 days", "count": count_window(Employee, "dl_expiry", "d30"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d30&tab=dl"},
                {"label": "Next 60 days", "count": count_window(Employee, "dl_expiry", "d60"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d60&tab=dl"},
                {"label": "Next 90 days", "count": count_window(Employee, "dl_expiry", "d90"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d90&tab=dl"},
                {"label": "Next 180 days", "count": count_window(Employee, "dl_expiry", "d180"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=d180&tab=dl"},
                {"label": "Expired", "count": count_window(Employee, "dl_expiry", "expired"),
                 "href": "/employees/?expiry_field=dl_expiry&expiry=expired&tab=dl"},
            ],
        },

        # =========================
        # VEHICLES + MVPI
        # =========================
        {
            "key": "vehicle",
            "title": "Vehicle",
            "cards": [
                {"label": "Today", "count": count_window(Vehicle, "istimara_expiry", "today"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=today&tab=vehicle"},
                {"label": "Next 7 days", "count": count_window(Vehicle, "istimara_expiry", "d7"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d7&tab=vehicle"},
                {"label": "Next 15 days", "count": count_window(Vehicle, "istimara_expiry", "d15"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d15&tab=vehicle"},
                {"label": "Next 30 days", "count": count_window(Vehicle, "istimara_expiry", "d30"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d30&tab=vehicle"},
                {"label": "Next 60 days", "count": count_window(Vehicle, "istimara_expiry", "d60"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d60&tab=vehicle"},
                {"label": "Next 90 days", "count": count_window(Vehicle, "istimara_expiry", "d90"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d90&tab=vehicle"},
                {"label": "Next 180 days", "count": count_window(Vehicle, "istimara_expiry", "d180"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d180&tab=vehicle"},
                {"label": "Next 360 days", "count": count_window(Vehicle, "istimara_expiry", "d360"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=d360&tab=vehicle"},
                {"label": "Expired", "count": count_window(Vehicle, "istimara_expiry", "expired"),
                 "href": "/vehicles/?expiry_field=istimara_expiry&expiry=expired&tab=vehicle"},
            ],
        },
        {
            "key": "mvpi",
            "title": "MVPI",
            "cards": [
                {"label": "Next 7 days", "count": count_window(MVPI, "mvpi_expiry", "d7"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d7&tab=mvpi"},
                {"label": "Next 15 days", "count": count_window(MVPI, "mvpi_expiry", "d15"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d15&tab=mvpi"},
                {"label": "Next 30 days", "count": count_window(MVPI, "mvpi_expiry", "d30"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d30&tab=mvpi"},
                {"label": "Next 60 days", "count": count_window(MVPI, "mvpi_expiry", "d60"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d60&tab=mvpi"},
                {"label": "Next 90 days", "count": count_window(MVPI, "mvpi_expiry", "d90"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d90&tab=mvpi"},
                {"label": "Next 180 days", "count": count_window(MVPI, "mvpi_expiry", "d180"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d180&tab=mvpi"},
                {"label": "Next 360 days", "count": count_window(MVPI, "mvpi_expiry", "d360"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=d360&tab=mvpi"},
                {"label": "Expired", "count": count_window(MVPI, "mvpi_expiry", "expired"),
                 "href": "/mvpi/?expiry_field=mvpi_expiry&expiry=expired&tab=mvpi"},
            ],
        },

        # =========================
        # ✅ NEW: DRIVER CARDS
        # =========================
        {
            "key": "driver_cards",
            "title": "Driver Cards",
            "cards": [
                {"label": "Today", "count": count_window(DriverCard, "expiry_date", "today"),
                 "href": "/driver-cards/?expiry=today&tab=driver_cards"},
                {"label": "Next 7 days", "count": count_window(DriverCard, "expiry_date", "d7"),
                 "href": "/driver-cards/?expiry=d7&tab=driver_cards"},
                {"label": "Next 15 days", "count": count_window(DriverCard, "expiry_date", "d15"),
                 "href": "/driver-cards/?expiry=d15&tab=driver_cards"},
                {"label": "Next 30 days", "count": count_window(DriverCard, "expiry_date", "d30"),
                 "href": "/driver-cards/?expiry=d30&tab=driver_cards"},
                {"label": "Next 60 days", "count": count_window(DriverCard, "expiry_date", "d60"),
                 "href": "/driver-cards/?expiry_field=expiry_date&expiry=d60&tab=driver_cards"},
                {"label": "Next 90 days", "count": count_window(DriverCard, "expiry_date", "d90"),
                 "href": "/driver-cards/?expiry_field=expiry_date&expiry=d90&tab=driver_cards"},
                {"label": "Next 180 days", "count": count_window(DriverCard, "expiry_date", "d180"),
                 "href": "/driver-cards/?expiry_field=expiry_date&expiry=d180&tab=driver_cards"},
                {"label": "Next 360 days", "count": count_window(DriverCard, "expiry_date", "d360"),
                 "href": "/driver-cards/?expiry_field=expiry_date&expiry=d360&tab=driver_cards"},
                {"label": "Expired", "count": count_window(DriverCard, "expiry_date", "expired"),
                 "href": "/driver-cards/?expiry_field=expiry_date&expiry=expired&tab=driver_cards"},
            ],
        },

        # =========================
        # ✅ NEW: OPERATION CARDS
        # =========================
        {
            "key": "operation_cards",
            "title": "Operation Cards",
            "cards": [
                {"label": "Today", "count": count_window(OperationCard, "expiry_date", "today"),
                 "href": "/operation-cards/?expiry=today&tab=operation_cards"},
                {"label": "Next 7 days", "count": count_window(OperationCard, "expiry_date", "d7"),
                 "href": "/operation-cards/?expiry=d7&tab=operation_cards"},
                {"label": "Next 15 days", "count": count_window(OperationCard, "expiry_date", "d15"),
                 "href": "/operation-cards/?expiry=d15&tab=operation_cards"},
                {"label": "Next 30 days", "count": count_window(OperationCard, "expiry_date", "d30"),
                 "href": "/operation-cards/?expiry=d30&tab=operation_cards"},
                {"label": "Next 60 days", "count": count_window(OperationCard, "expiry_date", "d60"),
                 "href": "/operation-cards/?expiry_field=expiry_date&expiry=d60&tab=operation_cards"},
                {"label": "Next 90 days", "count": count_window(OperationCard, "expiry_date", "d90"),
                 "href": "/operation-cards/?expiry_field=expiry_date&expiry=d90&tab=operation_cards"},
                {"label": "Next 180 days", "count": count_window(OperationCard, "expiry_date", "d180"),
                 "href": "/operation-cards/?expiry_field=expiry_date&expiry=d180&tab=operation_cards"},
                {"label": "Next 360 days", "count": count_window(OperationCard, "expiry_date", "d360"),
                 "href": "/operation-cards/?expiry_field=expiry_date&expiry=d360&tab=operation_cards"},
                {"label": "Expired", "count": count_window(OperationCard, "expiry_date", "expired"),
                 "href": "/operation-cards/?expiry_field=expiry_date&expiry=expired&tab=operation_cards"},
            ],
        },
    ]

    active_tab = request.GET.get("tab") or "passport"

    return render(request, "core/home.html", {
        "tabs": tabs,
        "active_tab": active_tab,
    })


# ============================================================
# Dashboard (optional legacy)
# ============================================================

@login_required
def dashboard(request):
    cards = [
        {"title": "Employees", "count": _active_qs(Employee).count(), "url": "/employees/", "import_url": "/import/employees/"},
        {"title": "Vehicles", "count": _active_qs(Vehicle).count(), "url": "/vehicles/", "import_url": "/import/vehicles/"},
        {"title": "MVPI", "count": _active_qs(MVPI).count(), "url": "/mvpi/", "import_url": "/import/mvpi/"},
        {"title": "Driver Cards", "count": _active_qs(DriverCard).count(), "url": "/driver-cards/", "import_url": "/import/driver-cards/"},
        {"title": "Operation Cards", "count": _active_qs(OperationCard).count(), "url": "/operation-cards/", "import_url": "/import/operation-cards/"},
        {"title": "Driver Auth", "count": _active_qs(DriverAuthorization).count(), "url": "/driver-auth/", "import_url": "/import/driver-auth/"},
        {"title": "Traffic", "count": _active_qs(TrafficViolation).count(), "url": "/traffic/", "import_url": "/import/traffic/"},
        {"title": "Mobilization", "count": _active_qs(Mobilization).count(), "url": "/mobilization/", "import_url": "/import/mobilization/"},
        {"title": "GPS", "count": _active_qs(GPSDataCard).count(), "url": "/gps/", "import_url": "/import/gps/"},
    ]
    return render(request, "core/dashboard.html", {"cards": cards})


# ============================================================
# Employees
# ============================================================

@login_required
def employee_list(request):
    qs = _active_qs(Employee)

    # ✅ headers must match row() cell order exactly
    headers = [
        "Employee ID",
        "Name",
        "Trade",
        "Nationality",
        "Iqama No.",
        "Iqama Expiry",
        "Passport Expiry",
    ]

    def search(qs, q):
        return qs.filter(
            Q(employee_id__icontains=q) |
            Q(name__icontains=q) |
            Q(iqama_number__icontains=q) |
            Q(passport_number__icontains=q)
        )

    def row(obj):
        return {
            "cells": [
                obj.employee_id,
                obj.name,
                obj.trade or "",
                obj.nationality or "",
                obj.iqama_number or "",          # ✅ show number (no badge)
                badge_html(obj.iqama_expiry),     # ✅ badge date
                badge_html(obj.passport_expiry),  # ✅ badge date
            ],
            "edit_url": f"/employees/{obj.id}/edit/",
            "delete_url": f"/employees/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Employees",
        qs,
        headers,
        {
            "search": search,
            "row": row,
            "expiry": {
                # ✅ keep DL filter buttons if you want (even if not shown)
                "fields": ["iqama_expiry", "passport_expiry", "dl_expiry"],
                "labels": {
                    "iqama_expiry": "Iqama",
                    "passport_expiry": "Passport",
                    "dl_expiry": "DL",
                },
            },
        },
        "/employees/new/",
        "/import/employees/",
        "/templates/employees.xlsx",
    )


@login_required
def employee_create(request):
    return _render_form(request, "Add Employee", EmployeeForm, None, "/employees/")


@login_required
def employee_edit(request, pk):
    obj = get_object_or_404(Employee, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Employee", EmployeeForm, obj, "/employees/")


@login_required
def employee_delete(request, pk):
    obj = get_object_or_404(Employee, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/employees/", "employee")


# ============================================================
# Vehicles
# ============================================================

@login_required
def vehicle_list(request):
    qs = _active_qs(Vehicle)
    headers = ["Door No", "Vehicle Name", "Plate No", "Istimara Expiry", "Status"]

    def search(qs, q):
        return qs.filter(Q(door_no__icontains=q) | Q(vehicle_name__icontains=q) | Q(plate_no__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.door_no,
                obj.vehicle_name or "",
                obj.plate_no or "",
                badge_html(obj.istimara_expiry),
                obj.status or "",
            ],
            "edit_url": f"/vehicles/{obj.id}/edit/",
            "delete_url": f"/vehicles/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Vehicles",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["istimara_expiry"]}},
        "/vehicles/new/",
        "/import/vehicles/",
        "/templates/vehicles.xlsx",
    )


@login_required
def vehicle_create(request):
    return _render_form(request, "Add Vehicle", VehicleForm, None, "/vehicles/")


@login_required
def vehicle_edit(request, pk):
    obj = get_object_or_404(Vehicle, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Vehicle", VehicleForm, obj, "/vehicles/")


@login_required
def vehicle_delete(request, pk):
    obj = get_object_or_404(Vehicle, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/vehicles/", "vehicle")


# ============================================================
# MVPI
# ============================================================

def _extract_year(text):
    """
    Extract a 4-digit year like 2023 from any string (e.g. 'TATA 2024', '2023', etc.)
    """
    if not text:
        return None
    m = re.search(r"(19|20)\d{2}", str(text))
    if not m:
        return None
    try:
        return int(m.group(0))
    except Exception:
        return None


def format_mvpi_expiry(obj):
    """
    MVPI Expiry display rules:
    - If mvpi_expiry exists -> show badge_html(date) (same as before)
    - If mvpi_expiry is empty AND model year >= 2023 -> show "New vehicle" badge
    - Else -> blank
    """
    if getattr(obj, "mvpi_expiry", None):
        return badge_html(obj.mvpi_expiry)

    y = _extract_year(getattr(obj, "model", None))
    if y and y >= 2023:
        return '<span class="badge bg-secondary">New vehicle</span>'

    return ""


@login_required
def mvpi_list(request):
    qs = _active_qs(MVPI)
    headers = ["CR", "Door No", "Plate No", "MVPI Expiry", "Assigned Driver"]

    def search(qs, q):
        return qs.filter(
            Q(cr__icontains=q) |
            Q(door_no__icontains=q) |
            Q(plate_no__icontains=q)
        )

    def row(obj):
        return {
            "cells": [
                obj.cr or "",
                obj.door_no or "",
                obj.plate_no or "",
                format_mvpi_expiry(obj),   # ✅ changed only this line safely
                obj.assigned_driver or "",
            ],
            "edit_url": f"/mvpi/{obj.id}/edit/",
            "delete_url": f"/mvpi/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "MVPI",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["mvpi_expiry"]}},
        "/mvpi/new/",
        "/import/mvpi/",
        "/templates/mvpi.xlsx",
    )


@login_required
def mvpi_create(request):
    return _render_form(request, "Add MVPI", MVPIForm, None, "/mvpi/")


@login_required
def mvpi_edit(request, pk):
    obj = get_object_or_404(MVPI, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit MVPI", MVPIForm, obj, "/mvpi/")


@login_required
def mvpi_delete(request, pk):
    obj = get_object_or_404(MVPI, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/mvpi/", "mvpi record")


# ============================================================
# Driver Cards
# ============================================================

@login_required
def drivercard_list(request):
    qs = _active_qs(DriverCard)
    headers = ["Card Number", "Category", "Driver Name", "Driver ID", "Expiry"]

    def search(qs, q):
        return qs.filter(Q(card_number__icontains=q) | Q(driver_name__icontains=q) | Q(driver_id__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.card_number,
                obj.category or "",
                obj.driver_name or "",
                obj.driver_id or "",
                badge_html(obj.expiry_date),
            ],
            "edit_url": f"/driver-cards/{obj.id}/edit/",
            "delete_url": f"/driver-cards/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Driver Cards",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["expiry_date"]}},
        "/driver-cards/new/",
        "/import/driver-cards/",
        "/templates/driver-cards.xlsx",
    )


@login_required
def drivercard_create(request):
    return _render_form(request, "Add Driver Card", DriverCardForm, None, "/driver-cards/")


@login_required
def drivercard_edit(request, pk):
    obj = get_object_or_404(DriverCard, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Driver Card", DriverCardForm, obj, "/driver-cards/")


@login_required
def drivercard_delete(request, pk):
    obj = get_object_or_404(DriverCard, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/driver-cards/", "driver card")


# ============================================================
# Operation Cards
# ============================================================

@login_required
def operationcard_list(request):
    qs = _active_qs(OperationCard)
    headers = ["Card Number", "Vehicle Door No", "Plate No", "Expiry", "Renewed"]

    def search(qs, q):
        return qs.filter(Q(card_number__icontains=q) | Q(vehicle_door_no__icontains=q) | Q(plate_no__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.card_number,
                obj.vehicle_door_no or "",
                obj.plate_no or "",
                badge_html(obj.expiry_date),
                _fmt_date(obj.renewed_date),
            ],
            "edit_url": f"/operation-cards/{obj.id}/edit/",
            "delete_url": f"/operation-cards/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Operation Cards",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["expiry_date"]}},
        "/operation-cards/new/",
        "/import/operation-cards/",
        "/templates/operation-cards.xlsx",
    )


@login_required
def operationcard_create(request):
    return _render_form(request, "Add Operation Card", OperationCardForm, None, "/operation-cards/")


@login_required
def operationcard_edit(request, pk):
    obj = get_object_or_404(OperationCard, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Operation Card", OperationCardForm, obj, "/operation-cards/")


@login_required
def operationcard_delete(request, pk):
    obj = get_object_or_404(OperationCard, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/operation-cards/", "operation card")


# ============================================================
# Driver Authorization
# ============================================================

@login_required
def driverauth_list(request):
    qs = _active_qs(DriverAuthorization)
    headers = ["Driver Name", "Door No", "Plate No", "Start", "End", "Year"]

    def search(qs, q):
        return qs.filter(Q(driver_name__icontains=q) | Q(door_no__icontains=q) | Q(plate_no__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.driver_name,
                obj.door_no or "",
                obj.plate_no or "",
                _fmt_date(obj.start_date),
                badge_html(obj.end_date),   # badge shows end date
                obj.year or "",
            ],
            "edit_url": f"/driver-auth/{obj.id}/edit/",
            "delete_url": f"/driver-auth/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Driver Authorization",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["end_date"]}},
        "/driver-auth/new/",
        "/import/driver-auth/",
        "/templates/driver-auth.xlsx",
    )


@login_required
def driverauth_create(request):
    return _render_form(request, "Add Driver Authorization", DriverAuthorizationForm, None, "/driver-auth/")


@login_required
def driverauth_edit(request, pk):
    obj = get_object_or_404(DriverAuthorization, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Driver Authorization", DriverAuthorizationForm, obj, "/driver-auth/")


@login_required
def driverauth_delete(request, pk):
    obj = get_object_or_404(DriverAuthorization, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/driver-auth/", "driver authorization")


# ============================================================
# Traffic
# ============================================================

@login_required
def traffic_list(request):
    qs = _active_qs(TrafficViolation)
    headers = ["Violation No", "Plate No", "Violation Date", "Amount", "Payment Status"]

    def search(qs, q):
        return qs.filter(Q(violation_no__icontains=q) | Q(plate_no__icontains=q) | Q(iqama_number__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.violation_no or "",
                obj.plate_no or "",
                _fmt_date(obj.violation_date),
                str(obj.amount or ""),
                obj.payment_status or "",
            ],
            "edit_url": f"/traffic/{obj.id}/edit/",
            "delete_url": f"/traffic/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Traffic Violations",
        qs,
        headers,
        {"search": search, "row": row},
        "/traffic/new/",
        "/import/traffic/",
        "/templates/traffic.xlsx",
    )


@login_required
def traffic_create(request):
    return _render_form(request, "Add Traffic Violation", TrafficViolationForm, None, "/traffic/")


@login_required
def traffic_edit(request, pk):
    obj = get_object_or_404(TrafficViolation, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Traffic Violation", TrafficViolationForm, obj, "/traffic/")


@login_required
def traffic_delete(request, pk):
    obj = get_object_or_404(TrafficViolation, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/traffic/", "traffic record")


# ============================================================
# Mobilization
# ============================================================
@login_required
def mobilization_list(request):
    qs = _active_qs(Mobilization)
    headers = ["Date", "Vehicle Type", "Door No", "Plate No", "Client", "Site", "Driver", "End Date"]

    def search(qs, q):
        return qs.filter(
            Q(door_no__icontains=q) |
            Q(plate_no__icontains=q) |
            Q(vehicle_type__icontains=q) |
            Q(client__icontains=q) |
            Q(site__icontains=q) |
            Q(driver__icontains=q)
        )

    def row(obj):
        return {
            "cells": [
                _fmt_date(obj.date),
                obj.vehicle_type or "",
                obj.door_no or "",
                obj.plate_no or "",
                obj.client or "",
                obj.site or "",
                obj.driver or "",
                badge_html(obj.end_date),
            ],
            "edit_url": f"/mobilization/{obj.id}/edit/",
            "delete_url": f"/mobilization/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "Mobilization",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["end_date"]}},
        "/mobilization/new/",
        "/import/mobilization/",
        "/templates/mobilization.xlsx",
    )


@login_required
def mobilization_create(request):
    return _render_form(request, "Add Mobilization", MobilizationForm, None, "/mobilization/")


@login_required
def mobilization_edit(request, pk):
    obj = get_object_or_404(Mobilization, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit Mobilization", MobilizationForm, obj, "/mobilization/")


@login_required
def mobilization_delete(request, pk):
    obj = get_object_or_404(Mobilization, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/mobilization/", "mobilization record")

# ============================================================
# GPS
# ============================================================

@login_required
def gps_list(request):
    qs = _active_qs(GPSDataCard)
    headers = ["Device ID", "Vehicle Door No", "SIM No", "Provider", "Expiry"]

    def search(qs, q):
        return qs.filter(Q(device_id__icontains=q) | Q(vehicle_door_no__icontains=q) | Q(sim_no__icontains=q))

    def row(obj):
        return {
            "cells": [
                obj.device_id or "",
                obj.vehicle_door_no or "",
                obj.sim_no or "",
                obj.provider or "",
                badge_html(obj.expiry_date),
            ],
            "edit_url": f"/gps/{obj.id}/edit/",
            "delete_url": f"/gps/{obj.id}/delete/",
        }

    return _render_list(
        request,
        "GPS",
        qs,
        headers,
        {"search": search, "row": row, "expiry": {"fields": ["expiry_date"]}},
        "/gps/new/",
        "/import/gps/",
        "/templates/gps.xlsx",
    )


@login_required
def gps_create(request):
    return _render_form(request, "Add GPS Device", GPSDeviceForm, None, "/gps/")


@login_required
def gps_edit(request, pk):
    obj = get_object_or_404(GPSDataCard, pk=pk, deleted_at__isnull=True)
    return _render_form(request, "Edit GPS Device", GPSDeviceForm, obj, "/gps/")


@login_required
def gps_delete(request, pk):
    obj = get_object_or_404(GPSDataCard, pk=pk, deleted_at__isnull=True)
    return _confirm_delete(request, obj, "/gps/", "gps device")


# ============================================================
# Template Download (from importers config)
# ============================================================

@login_required
def download_template(request, module):
    config = get_import_config().get(module)
    if not config:
        return HttpResponse("Unknown module", status=404)

    field_map = config.get("field_map") or {}
    headers = list(field_map.keys())

    wb = Workbook()
    ws = wb.active
    ws.title = module
    ws.append(headers)

    for col_idx, h in enumerate(headers, start=1):
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = max(12, min(len(str(h)) + 2, 40))

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = f'attachment; filename="{module}_template.xlsx"'
    return resp


# ============================================================
# Import Page (uses your importers.py)   ✅ SAFER FIX
# ============================================================

@login_required
def import_page(request, module):
    config = get_import_config().get(module)
    if not config:
        messages.error(request, f"Unknown module: {module}")
        return redirect("/")

    field_map = config.get("field_map") or {}
    sample_headers = ", ".join(field_map.keys())
    result = None

    if request.method == "POST":
        f = request.FILES.get("file")
        if not f:
            messages.error(request, "Please choose an Excel (.xlsx) file.")
        else:
            dry_run = str(request.POST.get("dry_run", "")).lower() in ("1", "true", "yes", "on")

            try:
                res = import_xlsx(module, f, dry_run=dry_run)  # ✅ Correct signature
            except Exception as e:
                # Never crash the import page
                res = {
                    "module": module,
                    "dry_run": dry_run,
                    "created": 0,
                    "updated": 0,
                    "errors": [{"row": None, "error": str(e)}],
                }
                messages.error(request, f"Import failed: {e}")

            # ✅ Safe JSON output (handles Decimal/date/datetime)
            result = _pretty_json(res)

            if not res.get("errors"):
                messages.success(request, f"Import successful. Created: {res.get('created')}, Updated: {res.get('updated')}")
            else:
                messages.warning(request, f"Import finished with errors. Created: {res.get('created')}, Updated: {res.get('updated')}")

    return render(request, "core/import.html", {
        "module": module,
        "sample_headers": sample_headers,
        "result": result,
        "back_url": "/",
    })


# ============================================================
# Expiry / Updated PDF Report (DD-MM-YYYY)
# ============================================================

@login_required
def expiry_report_pdf(request):
    """
    PDF Report query params:

    Common:
      ?report=expiry|updated           (default: expiry)
      ?period=days|month              (default: days)
      ?days=30                        (used when period=days)
      ?from_days=2&to_days=5          (UPDATED only; window inside past days)
      ?month=YYYY-MM                  (used when period=month)
      ?type=passport                  (single type)
      ?types=passport,iqama,istimara  (multiple types)

    Expiry-only:
      ?mode=expired                   (expired list)

    Supported types:
      passport, iqama, dl,
      istimara, mvpi,
      operation, drivercard, driverauth,
      gps
    """
    import calendar
    import datetime
    from datetime import date, timedelta
    from django.utils import timezone
    from django.http import HttpResponse
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from io import BytesIO

    # ---------- helpers ----------
    def _fmt_date(d):
        if not d:
            return ""
        return d.strftime("%d-%m-%Y")

    def _month_range(month_str: str):
        """
        month_str = 'YYYY-MM' e.g. '2026-03'
        returns (start_date, end_date) inclusive
        """
        y, m = [int(x) for x in month_str.split("-")]
        last_day = calendar.monthrange(y, m)[1]
        return date(y, m, 1), date(y, m, last_day)

    # ---------- request params ----------
    report = (request.GET.get("report") or "expiry").strip().lower()       # expiry | updated
    period = (request.GET.get("period") or "days").strip().lower()         # days | month
    month = (request.GET.get("month") or "").strip()                       # YYYY-MM (period=month)
    mode = (request.GET.get("mode") or "").strip().lower()                 # expired (expiry-only)

    # days for period=days (default 30)
    try:
        days = int(request.GET.get("days", "30"))
    except Exception:
        days = 30
    days = max(1, min(365, days))  # clamp safe

    # UPDATED-only optional window inside past
    from_days = request.GET.get("from_days")
    to_days = request.GET.get("to_days")

    single_type = (request.GET.get("type") or "").strip().lower()
    multi_types = (request.GET.get("types") or "").strip().lower()

    VALID_TYPES = {
        "passport", "iqama", "dl",
        "istimara", "mvpi",
        "operation", "drivercard", "driverauth",
        "gps"
    }

    wanted = set()
    if multi_types:
        wanted = {t.strip() for t in multi_types.split(",") if t.strip()}
    elif single_type:
        wanted = {single_type}
    wanted = {t for t in wanted if t in VALID_TYPES}

    def want(section_key: str) -> bool:
        return (not wanted) or (section_key in wanted)

    # ---------- time window ----------
    today = timezone.localdate()
    is_updated = (report == "updated")

    # Default window:
    # - expiry: forward window today..today+days
    # - updated: backward window last N days
    if period == "month":
        if not month:
            month = today.strftime("%Y-%m")  # current month
        start_date, end_date = _month_range(month)
    else:
        if is_updated:
            # UPDATED: backwards window (last N days including today)
            # allow optional from_days/to_days (window inside the past)
            if from_days and to_days:
                try:
                    a = max(1, min(365, int(from_days)))
                    b = max(1, min(365, int(to_days)))
                    if a > b:
                        a, b = b, a
                    # window: [today-(b-1) .. today-(a-1)]
                    start_date = today - timedelta(days=(b - 1))
                    end_date = today - timedelta(days=(a - 1))
                except Exception:
                    start_date = today - timedelta(days=(days - 1))
                    end_date = today
            else:
                start_date = today - timedelta(days=(days - 1))
                end_date = today
        else:
            # EXPIRY: forward window
            start_date = today
            end_date = today + timedelta(days=days)

    # ---------- “expiry in range” logic ----------
    def expiry_in_window(d):
        return d is not None and start_date <= d <= end_date

    def expiry_is_expired(d):
        return d is not None and d < today

    # ---------- “updated in window” logic ----------
    def updated_in_window(dt):
        if not dt:
            return False
        d = dt.date()
        return start_date <= d <= end_date

    # ---------- preload vehicles (for cross references) ----------
    vehicles = list(_active_qs(Vehicle))
    vehicle_by_door = {v.door_no: v for v in vehicles if v.door_no}
    vehicle_by_plate = {v.plate_no: v for v in vehicles if v.plate_no}

    # ---------- build sections ----------
    sections = []

    # ----------------------------
    # EXPIRY REPORT
    # ----------------------------
    if not is_updated:
        # expired mode ignores window
        def match_date(d):
            if mode == "expired":
                return expiry_is_expired(d)
            return expiry_in_window(d)

        # Passport
        if want("passport"):
            rows = []
            for e in _active_qs(Employee):
                d = e.passport_expiry
                if match_date(d):
                    rows.append([e.employee_id or "", e.name or "", e.passport_number or "", _fmt_date(d)])
            sections.append(("Passport", ["Emp ID", "Name", "Passport No", "Expiry"], rows))

        # Iqama
        if want("iqama"):
            rows = []
            for e in _active_qs(Employee):
                d = e.iqama_expiry
                if match_date(d):
                    rows.append([e.employee_id or "", e.name or "", e.iqama_number or "", _fmt_date(d)])
            sections.append(("Iqama", ["Emp ID", "Name", "Iqama No", "Expiry"], rows))

        # DL
        if want("dl"):
            rows = []
            for e in _active_qs(Employee):
                d = e.dl_expiry
                if match_date(d):
                    rows.append([e.employee_id or "", e.name or "", e.iqama_number or "", _fmt_date(d)])
            sections.append(("Driving License", ["Emp ID", "Name", "Iqama No", "DL Expiry"], rows))

        # Istimara
        if want("istimara"):
            rows = []
            for v in _active_qs(Vehicle):
                d = v.istimara_expiry
                if match_date(d):
                    rows.append([v.door_no or "", v.vehicle_name or "", v.istimara_no or "", _fmt_date(d)])
            sections.append(("Istimara", ["Door No", "Vehicle", "Istimara No", "Expiry"], rows))

        # MVPI (with istimara no via vehicle match)
        if want("mvpi"):
            rows = []
            for m in _active_qs(MVPI):
                d = m.mvpi_expiry
                if match_date(d):
                    linked = None
                    if m.door_no and m.door_no in vehicle_by_door:
                        linked = vehicle_by_door[m.door_no]
                    elif m.plate_no and m.plate_no in vehicle_by_plate:
                        linked = vehicle_by_plate[m.plate_no]
                    istimara_no = linked.istimara_no if linked else ""
                    rows.append([m.door_no or "", m.plate_no or "", istimara_no, _fmt_date(d)])
            sections.append(("MVPI", ["Door No", "Plate No", "Istimara No", "MVPI Expiry"], rows))

        # Operation cards
        if want("operation"):
            rows = []
            for oc in _active_qs(OperationCard):
                d = oc.expiry_date
                if match_date(d):
                    rows.append([oc.card_number or "", oc.vehicle_door_no or "", oc.plate_no or "", _fmt_date(d)])
            sections.append(("Operation Cards", ["Card No", "Door No", "Plate No", "Expiry"], rows))

        # Driver cards
        if want("drivercard"):
            rows = []
            for dc in _active_qs(DriverCard):
                d = dc.expiry_date
                if match_date(d):
                    rows.append([dc.card_number or "", dc.driver_name or "", dc.driver_id or "", _fmt_date(d)])
            sections.append(("Driver Cards", ["Card No", "Driver", "Driver ID", "Expiry"], rows))

        # Driver auth (end_date)
        if want("driverauth"):
            rows = []
            for da in _active_qs(DriverAuthorization):
                d = da.end_date
                if match_date(d):
                    rows.append([da.driver_name or "", da.door_no or "", da.plate_no or "", _fmt_date(d)])
            sections.append(("Driver Authorization", ["Driver", "Door No", "Plate No", "End Date"], rows))

        # GPS (show plate via door)
        if want("gps"):
            rows = []
            for g in _active_qs(GPSDataCard):
                d = g.expiry_date
                if match_date(d):
                    v = vehicle_by_door.get(g.vehicle_door_no) if g.vehicle_door_no else None
                    plate = v.plate_no if v else ""
                    rows.append([g.device_id or "", g.vehicle_door_no or "", plate, _fmt_date(d)])
            sections.append(("GPS", ["Device ID", "Door No", "Plate No", "Expiry"], rows))

    # ----------------------------
    # UPDATED REPORT (NO DUPLICATES)
    # ----------------------------
    else:
        # NOTE: mode=expired is ignored for updated report.

        # Employees updated (covers passport/iqama/dl)
        if (not wanted) or (wanted & {"passport", "iqama", "dl"}):
            rows = []
            for e in _active_qs(Employee):
                if updated_in_window(e.updated_at):
                    rows.append([
                        e.employee_id or "",
                        e.name or "",
                        (e.passport_number or e.iqama_number or ""),
                        _fmt_date(e.updated_at.date()),
                    ])
            sections.append(("UPDATED - Employees", ["Emp ID", "Name", "Passport/Iqama No", "Updated On"], rows))

        # Vehicles updated (istimara)
        if (not wanted) or ("istimara" in wanted):
            rows = []
            for v in _active_qs(Vehicle):
                if updated_in_window(v.updated_at):
                    rows.append([
                        v.door_no or "",
                        v.vehicle_name or "",
                        (v.plate_no or ""),
                        _fmt_date(v.updated_at.date()),
                    ])
            sections.append(("UPDATED - Vehicles", ["Door No", "Vehicle", "Plate No", "Updated On"], rows))

        # MVPI updated
        if (not wanted) or ("mvpi" in wanted):
            rows = []
            for m in _active_qs(MVPI):
                if updated_in_window(m.updated_at):
                    rows.append([
                        m.door_no or "",
                        m.plate_no or "",
                        (m.cr or ""),
                        _fmt_date(m.updated_at.date()),
                    ])
            sections.append(("UPDATED - MVPI", ["Door No", "Plate No", "CR", "Updated On"], rows))

        # Operation Cards updated
        if (not wanted) or ("operation" in wanted):
            rows = []
            for oc in _active_qs(OperationCard):
                if updated_in_window(oc.updated_at):
                    rows.append([
                        oc.card_number or "",
                        oc.vehicle_door_no or "",
                        oc.plate_no or "",
                        _fmt_date(oc.updated_at.date()),
                    ])
            sections.append(("UPDATED - Operation Cards", ["Card No", "Door No", "Plate No", "Updated On"], rows))

        # Driver Cards updated
        if (not wanted) or ("drivercard" in wanted):
            rows = []
            for dc in _active_qs(DriverCard):
                if updated_in_window(dc.updated_at):
                    rows.append([
                        dc.card_number or "",
                        dc.driver_name or "",
                        (dc.driver_id or ""),
                        _fmt_date(dc.updated_at.date()),
                    ])
            sections.append(("UPDATED - Driver Cards", ["Card No", "Driver", "Driver ID", "Updated On"], rows))

        # Driver Authorization updated
        if (not wanted) or ("driverauth" in wanted):
            rows = []
            for da in _active_qs(DriverAuthorization):
                if updated_in_window(da.updated_at):
                    rows.append([
                        da.driver_name or "",
                        da.door_no or "",
                        da.plate_no or "",
                        _fmt_date(da.updated_at.date()),
                    ])
            sections.append(("UPDATED - Driver Authorization", ["Driver", "Door No", "Plate No", "Updated On"], rows))

        # GPS updated
        if (not wanted) or ("gps" in wanted):
            rows = []
            for g in _active_qs(GPSDataCard):
                if updated_in_window(g.updated_at):
                    v = vehicle_by_door.get(g.vehicle_door_no) if g.vehicle_door_no else None
                    plate = v.plate_no if v else ""
                    rows.append([
                        g.device_id or "",
                        g.vehicle_door_no or "",
                        plate,
                        _fmt_date(g.updated_at.date()),
                    ])
            sections.append(("UPDATED - GPS", ["Device ID", "Door No", "Plate No", "Updated On"], rows))

    # remove empty sections
    sections = [(t, c, r) for (t, c, r) in sections if r]

    # ---------- PDF build ----------
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    w, h = A4

    def pdf_header():
        c.setFont("Helvetica-Bold", 14)
        title = "RIYADH AL DANA OFFICE - UPDATED REPORT" if is_updated else "RIYADH AL DANA OFFICE - EXPIRY REPORT"
        c.drawString(40, h - 50, title)

        c.setFont("Helvetica", 10)
        if (not is_updated) and mode == "expired":
            c.drawString(40, h - 70, "Mode: EXPIRED (all dates before today)")
        else:
            if period == "month":
                c.drawString(
                    40, h - 70,
                    f"Month: {start_date.strftime('%B %Y')} ({_fmt_date(start_date)} to {_fmt_date(end_date)})"
                )
            else:
                c.drawString(40, h - 70, f"Range: {_fmt_date(start_date)} to {_fmt_date(end_date)}")

        c.drawString(40, h - 85, f"Generated: {timezone.now().strftime('%d-%m-%Y %H:%M')}")
        c.line(40, h - 92, w - 40, h - 92)

    def draw_table(title, cols, rows, y_start):
        y = y_start
        c.setFont("Helvetica-Bold", 12)
        c.drawString(40, y, title)
        y -= 16

        x = [40, 170, 330, 470]

        c.setFont("Helvetica-Bold", 9)
        for i, col in enumerate(cols[:4]):
            c.drawString(x[i], y, str(col)[:22])
        y -= 10
        c.line(40, y, w - 40, y)
        y -= 12

        c.setFont("Helvetica", 9)
        for r in rows:
            if y < 70:
                c.showPage()
                pdf_header()
                y = h - 110

                c.setFont("Helvetica-Bold", 9)
                for i, col in enumerate(cols[:4]):
                    c.drawString(x[i], y, str(col)[:22])
                y -= 10
                c.line(40, y, w - 40, y)
                y -= 12
                c.setFont("Helvetica", 9)

            c.drawString(x[0], y, str(r[0])[:18])
            c.drawString(x[1], y, str(r[1])[:22])
            c.drawString(x[2], y, str(r[2])[:22])
            c.drawString(x[3], y, str(r[3])[:16])
            y -= 12

        y -= 12
        return y

    pdf_header()
    y = h - 110

    if not sections:
        c.setFont("Helvetica", 12)
        c.drawString(40, y, "No records found for the selected filter.")
    else:
        for title, cols, rows in sections:
            y = draw_table(title, cols, rows, y)

    c.save()
    buf.seek(0)

    # filename
    name_suffix = "all" if not wanted else "_".join(sorted(wanted))
    if is_updated:
        if period == "month":
            filename = f"updated_report_{name_suffix}_{month}.pdf"
        else:
            # show either explicit window or last N days
            if from_days and to_days:
                filename = f"updated_report_{name_suffix}_{from_days}_to_{to_days}_days_ago.pdf"
            else:
                filename = f"updated_report_{name_suffix}_last_{days}_days.pdf"
    else:
        if mode == "expired":
            filename = f"expiry_report_{name_suffix}_expired.pdf"
        else:
            filename = f"expiry_report_{name_suffix}_{month}.pdf" if period == "month" else f"expiry_report_{name_suffix}_{days}_days.pdf"

    resp = HttpResponse(buf.getvalue(), content_type="application/pdf")
    resp["Content-Disposition"] = f'attachment; filename="{filename}"'
    return resp


@login_required
def updated_expiry_report_pdf(request):
    """
    Updated Expiry PDF (changes log)

    IMPORTANT:
    This requires an ExpiryUpdateLog model + signals to log changes.
    If the model does not exist, this view will return a safe PDF saying "not configured".

    Params:
      ?period=days&days=30
      ?period=month&month=2026-03
      ?type=passport
      ?types=passport,iqama,dl
    """
    import datetime
    from django.utils import timezone
    from django.http import HttpResponse
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from io import BytesIO

    # Safe imports (won't crash if not created yet)
    try:
        from .models import ExpiryUpdateLog as _ExpiryUpdateLog
    except Exception:
        _ExpiryUpdateLog = None

    def _fmt_date(d):
        if not d:
            return ""
        return d.strftime("%d-%m-%Y")

    # month range helper (if you already have global one, you can remove this)
    import calendar
    from datetime import date

    def _month_range(month_str: str):
        y, m = [int(x) for x in month_str.split("-")]
        last_day = calendar.monthrange(y, m)[1]
        return date(y, m, 1), date(y, m, last_day)

    period = (request.GET.get("period") or "days").strip().lower()
    month = (request.GET.get("month") or "").strip()

    try:
        days = int(request.GET.get("days", "30"))
    except Exception:
        days = 30
    days = max(1, min(365, days))

    type_ = (request.GET.get("type") or "").strip().lower()
    types_ = (request.GET.get("types") or "").strip().lower()

    today = timezone.localdate()

    if period == "month":
        if not month:
            month = today.strftime("%Y-%m")
        start_date, end_date = _month_range(month)
    else:
        start_date = today - datetime.timedelta(days=(days - 1))
        end_date = today

    # If log system isn't configured, return safe PDF
    if _ExpiryUpdateLog is None:
        buf = BytesIO()
        c = canvas.Canvas(buf, pagesize=A4)
        w, h = A4
        c.setFont("Helvetica-Bold", 14)
        c.drawString(40, h - 50, "RIYADH AL DANA OFFICE - Updated Expiry Report")
        c.setFont("Helvetica", 10)
        c.drawString(40, h - 70, f"Period: {_fmt_date(start_date)} to {_fmt_date(end_date)}")
        c.drawString(40, h - 90, "ExpiryUpdateLog is not configured yet.")
        c.drawString(40, h - 105, "Create ExpiryUpdateLog model + signals to log old/new values.")
        c.save()
        buf.seek(0)
        resp = HttpResponse(buf.getvalue(), content_type="application/pdf")
        resp["Content-Disposition"] = 'attachment; filename="updated_expiry_report_not_configured.pdf"'
        return resp

    wanted = set()
    if types_:
        wanted = {t.strip() for t in types_.split(",") if t.strip()}
    elif type_:
        wanted = {type_}

    qs = _ExpiryUpdateLog.objects.filter(
        created_at__date__gte=start_date,
        created_at__date__lte=end_date,
    ).order_by("category", "created_at")

    if wanted:
        qs = qs.filter(category__in=wanted)

    # Build sections: category -> rows
    by_cat = {}
    for x in qs:
        by_cat.setdefault(x.category, []).append([
            _fmt_date(x.created_at.date()),
            x.display_name or "",
            x.ref1 or "",
            f"{_fmt_date(x.old_value)} → {_fmt_date(x.new_value)}",
        ])

    TITLES = {
        "passport": "Passport Updates",
        "iqama": "Iqama Updates",
        "dl": "Driving License Updates",
        "istimara": "Istimara Updates",
        "mvpi": "MVPI Updates",
        "operation": "Operation Card Updates",
        "drivercard": "Driver Card Updates",
        "driverauth": "Driver Authorization Updates",
        "gps": "GPS Updates",
    }

    sections = []
    for cat, rows in by_cat.items():
        sections.append((TITLES.get(cat, cat.title()), ["Updated On", "Record", "Number", "Change"], rows))

    # ---- PDF ----
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    w, h = A4

    def header():
        c.setFont("Helvetica-Bold", 14)
        c.drawString(40, h - 50, "RIYADH AL DANA OFFICE - Updated Expiry Report")
        c.setFont("Helvetica", 10)
        c.drawString(40, h - 70, f"Period: {_fmt_date(start_date)} to {_fmt_date(end_date)}")
        c.drawString(40, h - 85, f"Generated: {timezone.now().strftime('%d-%m-%Y %H:%M')}")
        c.line(40, h - 92, w - 40, h - 92)

    def table(title, cols, rows, y):
        c.setFont("Helvetica-Bold", 12)
        c.drawString(40, y, title)
        y -= 16

        x = [40, 140, 330, 470]
        c.setFont("Helvetica-Bold", 9)
        for i, col in enumerate(cols):
            c.drawString(x[i], y, col[:18])
        y -= 10
        c.line(40, y, w - 40, y)
        y -= 12

        c.setFont("Helvetica", 9)
        for r in rows:
            if y < 70:
                c.showPage()
                header()
                y = h - 110
            c.drawString(x[0], y, str(r[0])[:14])
            c.drawString(x[1], y, str(r[1])[:26])
            c.drawString(x[2], y, str(r[2])[:18])
            c.drawString(x[3], y, str(r[3])[:20])
            y -= 12

        y -= 12
        return y

    header()
    y = h - 110

    if not sections:
        c.setFont("Helvetica", 12)
        c.drawString(40, y, "No updates found in selected period.")
    else:
        for t, cols, rows in sections:
            y = table(t, cols, rows, y)

    c.save()
    buf.seek(0)

    resp = HttpResponse(buf.getvalue(), content_type="application/pdf")
    resp["Content-Disposition"] = 'attachment; filename="updated_expiry_report.pdf"'
    return resp


# ============================================================
# Standby Status (List / CRUD / Print)
# ============================================================

def _standby_categories():
    """returns list of dicts for dropdown/render"""
    return [{"key": k, "label": v} for (k, v) in StandbyEntry.CATEGORY_CHOICES]


def _parse_report_date(request):
    """
    Safe date parse:
      - accepts ?date=YYYY-MM-DD
      - fallback = today
    """
    d = (request.GET.get("date") or "").strip()
    if not d:
        return timezone.localdate()

    # strict ISO date parsing (YYYY-MM-DD)
    try:
        return timezone.datetime.fromisoformat(d).date()
    except Exception:
        return timezone.localdate()


def _selected_categories_from_query(request):
    """
    Supports:
      - ?category=office                (single)
      - ?categories=office,workshop     (multiple)
      - ?category=office&category=...   (legacy getlist)
    Returns: set(keys)
    """
    selected = set()

    # legacy: ?category=a&category=b
    for x in request.GET.getlist("category"):
        x = (x or "").strip()
        if x:
            selected.add(x)

    # new: ?category=a (single)
    one = (request.GET.get("category") or "").strip()
    if one:
        selected.add(one)

    # new: ?categories=a,b,c
    many = (request.GET.get("categories") or "").strip()
    if many:
        for x in many.split(","):
            x = (x or "").strip()
            if x:
                selected.add(x)

    return selected


def _build_grouped(qs, selected_keys=None, hide_empty=True):
    """
    Builds grouped list like:
      [{"category": {"key","label"}, "items": queryset}, ...]
    selected_keys: set() or None
    hide_empty: if True, remove empty categories (no header too)
    """
    grouped = []
    for c in _standby_categories():
        if selected_keys and c["key"] not in selected_keys:
            continue

        items = qs.filter(category=c["key"]).order_by("sort_order", "employee_name")

        if hide_empty and not items.exists():
            continue

        grouped.append({"category": c, "items": items})
    return grouped


def _carry_forward(previous_date, target_date):
    """
    Copy all entries from previous_date to target_date if target_date is empty.
    Safe: does nothing if target_date already has entries.
    """
    if StandbyEntry.objects.filter(report_date=target_date).exists():
        return

    prev_qs = StandbyEntry.objects.filter(report_date=previous_date).order_by("id")
    if not prev_qs.exists():
        return

    bulk = []
    for e in prev_qs:
        bulk.append(StandbyEntry(
            report_date=target_date,
            category=e.category,
            employee_name=e.employee_name,
            trade=e.trade,
            iqama_passport_no=e.iqama_passport_no,
            nationality=e.nationality,
            remarks=e.remarks,
            additional_info=e.additional_info,
            sort_order=e.sort_order,
        ))
    StandbyEntry.objects.bulk_create(bulk, batch_size=500)


@login_required
def standby_list(request):
    # date filter
    d = request.GET.get("date")
    if d:
        try:
            report_date = timezone.datetime.fromisoformat(d).date()
        except Exception:
            report_date = timezone.localdate()
    else:
        report_date = timezone.localdate()

    # ✅ AUTO CARRY-FORWARD: if this date has no entries, copy from previous day
    prev_date = report_date - timedelta(days=1)
    _carry_forward(prev_date, report_date)

    cat = request.GET.get("category")  # optional single category filter

    qs = StandbyEntry.objects.filter(report_date=report_date)
    if cat:
        qs = qs.filter(category=cat)

    grouped = []
    for c in _standby_categories():
        items = qs.filter(category=c["key"]).order_by("sort_order", "employee_name")
        grouped.append({"category": c, "items": items})

    ctx = {
        "title": "Standby Status",
        "report_date": report_date,
        "day_name": report_date.strftime("%A").upper(),
        "categories": _standby_categories(),
        "active_category": cat or "",
        "grouped": grouped,
    }
    return render(request, "core/standby_list.html", ctx)


@login_required
def standby_create(request):
    if request.method == "POST":
        form = StandbyEntryForm(request.POST)
        if form.is_valid():
            obj = form.save(commit=False)

            # auto sort order if not provided
            if not obj.sort_order:
                mx = (
                    StandbyEntry.objects.filter(report_date=obj.report_date, category=obj.category)
                    .aggregate(m=Max("sort_order"))["m"]
                    or 0
                )
                obj.sort_order = mx + 1

            obj.save()
            return redirect(f"/standby/?date={obj.report_date.isoformat()}")
    else:
        form = StandbyEntryForm(initial={"report_date": timezone.localdate()})

    return render(
        request,
        "core/standby_form.html",
        {"title": "Add Standby Entry", "form": form, "back_url": "/standby/"},
    )


@login_required
def standby_edit(request, pk):
    obj = get_object_or_404(StandbyEntry, pk=pk)

    if request.method == "POST":
        form = StandbyEntryForm(request.POST, instance=obj)
        if form.is_valid():
            form.save()
            return redirect(f"/standby/?date={obj.report_date.isoformat()}")
    else:
        form = StandbyEntryForm(instance=obj)

    return render(
        request,
        "core/standby_form.html",
        {"title": "Edit Standby Entry", "form": form, "back_url": "/standby/"},
    )


@login_required
def standby_delete(request, pk):
    obj = get_object_or_404(StandbyEntry, pk=pk)
    report_date = obj.report_date
    obj.delete()
    return redirect(f"/standby/?date={report_date.isoformat()}")


@login_required
def standby_print(request):
    report_date = _parse_report_date(request)

    # Support printing:
    #  - all (no params)
    #  - one category (?category=office)
    #  - many (?categories=office,workshop)
    selected = _selected_categories_from_query(request)

    qs = StandbyEntry.objects.filter(report_date=report_date)
    if selected:
        qs = qs.filter(category__in=selected)

    # ✅ IMPORTANT: hide empty categories (don’t show header if no rows)
    grouped = _build_grouped(qs, selected_keys=selected if selected else None, hide_empty=True)

    ctx = {
        "report_date": report_date,
        "day_name": report_date.strftime("%A").upper(),
        "grouped": grouped,
    }
    return render(request, "core/standby_print.html", ctx)
