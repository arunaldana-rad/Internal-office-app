# importers.py (SAFE FULL REPLACEMENT)

import json
import datetime as dt
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook

from django.core.serializers.json import DjangoJSONEncoder
from django.db import transaction, models
from django.db.models import Model
from django.db.models.fields import DateField, DateTimeField, IntegerField, DecimalField, BooleanField


# ----------------------------
# JSON safety helpers
# ----------------------------

def _json_safe(obj):
    """
    Convert common non-JSON-serializable types into safe equivalents.
    IMPORTANT:
      - Decimal -> str (keeps exact value)
      - date/datetime -> ISO string
    """
    if obj is None:
        return None
    if isinstance(obj, (str, int, float, bool)):
        return obj
    if isinstance(obj, Decimal):
        return str(obj)
    if isinstance(obj, (date, datetime)):
        return obj.isoformat()
    if isinstance(obj, dict):
        return {str(k): _json_safe(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_json_safe(x) for x in obj]
    return str(obj)


def safe_json_dumps(payload) -> str:
    """
    Use this ONLY if you really need JSON text inside the importer.
    Otherwise: return Python dicts and let the view print them.
    """
    try:
        return json.dumps(payload, cls=DjangoJSONEncoder, ensure_ascii=False)
    except TypeError:
        return json.dumps(_json_safe(payload), ensure_ascii=False)


def _sanitize_jsonfields(model_cls: type[Model], data: dict) -> dict:
    """
    CRITICAL FIX:
    Django JSONField serializes values using json.dumps internally.
    If any JSONField contains Decimal/date/datetime, it can crash with:
      "Object of type Decimal is not JSON serializable"

    This function ONLY touches JSONField keys in `data`.
    It does NOT alter normal model fields like DecimalField/DateField.
    """
    if not data:
        return data

    json_field_names = set()
    for f in model_cls._meta.get_fields():
        # only concrete DB fields that are JSONField
        if getattr(f, "attname", None) and isinstance(f, models.JSONField):
            json_field_names.add(f.name)

    if not json_field_names:
        return data

    out = data
    for k in list(data.keys()):
        if k in json_field_names:
            if out is data:
                out = dict(data)  # copy only when needed
            out[k] = _json_safe(out.get(k))
    return out


# ----------------------------
# Helpers: normalization + conversions
# ----------------------------

def _norm(s: str) -> str:
    """normalize header text for matching"""
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = s.replace("\n", " ").replace("\r", " ")
    for ch in [" ", "-", "_", "(", ")", "/", "\\", ".", ",", ":"]:
        s = s.replace(ch, "")
    return s


def _parse_date_string(s: str):
    """Parse common date string formats into dt.date"""
    if not s:
        return None
    s = str(s).strip()

    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass

    try:
        return dt.datetime.fromisoformat(s).date()
    except Exception:
        return None


def _as_date(v):
    if v is None or v == "":
        return None

    s = str(v).strip().lower()
    if s in ("expired", "exp", "x"):
        return date.today() - timedelta(days=1)

    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v

    txt = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(txt, fmt).date()
        except ValueError:
            pass

    try:
        return date.fromisoformat(txt)
    except Exception:
        return None


def _as_int(v):
    if v is None or v == "":
        return None
    try:
        if isinstance(v, bool):
            return int(v)
        if isinstance(v, (int, float)):
            return int(v)
        return int(str(v).strip())
    except Exception:
        return None


def _as_decimal(v):
    if v is None or v == "":
        return None
    try:
        if isinstance(v, Decimal):
            return v
        return Decimal(str(v).strip())
    except (InvalidOperation, ValueError):
        return None


def _as_bool(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return v
    s = str(v).strip().lower()
    if s in ("1", "true", "yes", "y", "on"):
        return True
    if s in ("0", "false", "no", "n", "off"):
        return False
    return None


def _convert_by_field(model_cls: type[Model], field_name: str, value):
    """Convert value based on Django field type where possible"""
    try:
        f = model_cls._meta.get_field(field_name)
    except Exception:
        return value  # unknown field, keep raw

    if value is None or value == "":
        return None

    # DateField (not datetime)
    if isinstance(f, DateField) and not isinstance(f, DateTimeField):
        return _as_date(value)

    # DateTimeField
    if isinstance(f, DateTimeField):
        if isinstance(value, dt.date) and not isinstance(value, dt.datetime):
            return dt.datetime.combine(value, dt.time.min)
        if isinstance(value, dt.datetime):
            return value

        try:
            return dt.datetime.fromisoformat(str(value).strip())
        except Exception:
            d = _as_date(value)
            if d:
                return dt.datetime.combine(d, dt.time.min)
            return None

    if isinstance(f, IntegerField):
        return _as_int(value)

    if isinstance(f, DecimalField):
        return _as_decimal(value)

    if isinstance(f, BooleanField):
        return _as_bool(value)

    return value


# ----------------------------
# Module configuration (EDIT HERE when you add new columns)
# ----------------------------

def get_import_config():
    """
    Central place to define:
    - model
    - unique_field (for update/upsert)
    - required fields
    - Excel column -> model field map
    """
    from .models import (
        Employee, Vehicle, DriverCard, OperationCard,
        DriverAuthorization, TrafficViolation, MVPI, GPSDataCard, Mobilization
    )

    return {
        "employees": {
            "model": Employee,
            "unique_field": "employee_id",
            "required": ["employee_id", "name"],
            "field_map": {
                "Employee ID": "employee_id",
                "Name": "name",
                "Trade": "trade",
                "Nationality": "nationality",
                "DOB": "dob",
                "Passport Number": "passport_number",
                "Passport Expiry": "passport_expiry",
                "Iqama Number": "iqama_number",
                "Iqama Issued": "iqama_issued",
                "Iqama Expiry": "iqama_expiry",
                "Iqama Renewal": "iqama_renewal",
                "Blood Type": "blood_type",
                "DL Expiry": "dl_expiry",
                "Med Insurance Expiry": "med_insurance_expiry",
                "Mobile": "mobile",
                "Notes": "notes",
            },
        },
        "vehicles": {
            "model": Vehicle,
            "unique_field": "door_no",
            "required": ["door_no"],
            "field_map": {
                "Door No": "door_no",
                "Vehicle Name": "vehicle_name",
                "Model": "model",
                "Color": "color",
                "Plate No": "plate_no",
                "Chassis No": "chassis_no",
                "Istimara No": "istimara_no",
                "Istimara Expiry": "istimara_expiry",
                "Status": "status",
                "Notes": "notes",
            },
        },
        "driver-cards": {
            "model": DriverCard,
            "unique_field": "card_number",
            "required": ["card_number"],
            "field_map": {
                "Card Number": "card_number",
                "Category": "category",
                "Driver Name": "driver_name",
                "Driver ID": "driver_id",
                "Issued Date": "issued_date",
                "Expiry Date": "expiry_date",
                "Status": "status",
            },
        },
        "operation-cards": {
            "model": OperationCard,
            "unique_field": "card_number",
            "required": ["card_number"],
            "field_map": {
                "Card Number": "card_number",
                "Vehicle Door No": "vehicle_door_no",
                "Vehicle Type": "vehicle_type",
                "Plate No": "plate_no",
                "Issued Date": "issued_date",
                "Expiry Date": "expiry_date",
                "Renewed Date": "renewed_date",
            },
        },
        "driver-auth": {
            "model": DriverAuthorization,
            "unique_field": None,
            "required": ["driver_name"],
            "field_map": {
                "Driver Name": "driver_name",
                "Door No": "door_no",
                "Plate No": "plate_no",
                "Start Date": "start_date",
                "End Date": "end_date",
                "Duration Days": "duration_days",
                "Year": "year",
                "Notes": "notes",
            },
        },
        "traffic": {
            "model": TrafficViolation,
            "unique_field": "violation_no",
            "required": ["violation_no"],
            "field_map": {
                "Employee ID": "employee_id",
                "Iqama Number": "iqama_number",
                "Door No": "door_no",
                "Plate No": "plate_no",
                "Violation No": "violation_no",
                "Violation Date": "violation_date",
                "Responsibility": "responsibility",
                "Details": "details",
                "Amount": "amount",
                "Payment Status": "payment_status",
                "Year": "year",
            },
        },
        "mvpi": {
            "model": MVPI,
            "unique_field": "door_no",
            "required": [],
            "field_map": {
                "Door No": "door_no",
                "Vehicle Name": "vehicle_name",
                "Model": "model",
                "Plate No": "plate_no",
                "CR": "cr",
                "MVPI Expiry": "mvpi_expiry",
                "Current Location": "current_location",
                "Assigned Driver": "assigned_driver",
                "Notes": "notes",
            },
        },
        "gps": {
            "model": GPSDataCard,
            "unique_field": "device_id",
            "required": [],
            "field_map": {
                "Device ID": "device_id",
                "Vehicle Door No": "vehicle_door_no",
                "SIM No": "sim_no",
                "Provider": "provider",
                "Issued Date": "issued_date",
                "Expiry Date": "expiry_date",
                "Notes": "notes",
            },
        },
        "mobilization": {
    "model": Mobilization,
    "unique_field": None,  # or set one if you have a true unique key
    "required": [],
    "field_map": {
        "Date": "date",
        "Vehicle Type": "vehicle_type",
        "Door No": "door_no",
        "Plate No": "plate_no",
        "Client": "client",
        "Site": "site",
        "Driver": "driver",
        "End Date": "end_date",
        "Notes": "notes",
    },
},
    }


# ----------------------------
# Main import function (SAFE)
# ----------------------------

def import_xlsx(module: str, file_obj, dry_run: bool = False):
    """
    Safe replacement:
    - Same create/update logic
    - Ensures returned dict/errors are JSON-safe (Decimal/date/datetime)
    - Does NOT change DB types (DecimalField stays Decimal, DateField stays date)
    """
    config = get_import_config().get(module)
    if not config:
        return _json_safe({
            "module": module,
            "dry_run": dry_run,
            "total_rows": 0,
            "created": 0,
            "updated": 0,
            "errors": [{"row": 0, "error": f"Unknown module: {module}"}],
        })

    model_cls = config["model"]
    unique_field = config.get("unique_field")
    required_fields = set(config.get("required") or [])
    field_map = config.get("field_map") or {}

    norm_field_map = {_norm(k): v for k, v in field_map.items()}

    wb = load_workbook(file_obj, data_only=True)
    ws = wb.active

    header_row = next(ws.iter_rows(min_row=1, max_row=1))
    headers_raw = [c.value for c in header_row]
    headers_norm = [_norm(h) for h in headers_raw]
    header_index = {h: i for i, h in enumerate(headers_norm) if h}

    created = 0
    updated = 0
    errors = []
    total = 0

    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if all((c.value is None or str(c.value).strip() == "") for c in row):
            continue

        total += 1
        data = {}

        try:
            # 1) Fill data from Excel columns
            for excel_norm, model_field in norm_field_map.items():
                if excel_norm not in header_index:
                    continue
                value = row[header_index[excel_norm]].value
                value = _convert_by_field(model_cls, model_field, value)
                data[model_field] = value

            # 2) Required check
            missing = []
            for rf in required_fields:
                v = data.get(rf)
                if v is None or v == "":
                    missing.append(rf)
            if missing:
                errors.append(_json_safe({
                    "row": row_idx,
                    "error": f"Missing required: {', '.join(missing)}",
                    "data": data,   # ✅ safe now (Decimal becomes str)
                }))
                continue

            # 3) Upsert logic
            if dry_run:
                continue

            if unique_field and data.get(unique_field):
                lookup = {unique_field: data[unique_field]}
                if hasattr(model_cls, "deleted_at"):
                    lookup["deleted_at__isnull"] = True

                obj = model_cls.objects.filter(**lookup).first()
                if obj:
                    for k, v in data.items():
                        setattr(obj, k, v)
                    with transaction.atomic():
                        obj.save()
                    updated += 1
                else:
                    with transaction.atomic():
                        model_cls.objects.create(**data)
                    created += 1
            else:
                with transaction.atomic():
                    model_cls.objects.create(**data)
                created += 1

        except Exception as e:
            # ✅ This is where your Decimal error was being captured as a string,
            # but you ALSO need the attached data to be JSON safe.
            errors.append(_json_safe({
                "row": row_idx,
                "error": str(e),
                "data": data,  # ✅ safe now
            }))

    return _json_safe({
        "module": module,
        "dry_run": dry_run,
        "total_rows": total,
        "created": created,
        "updated": updated,
        "errors": errors,
    })
