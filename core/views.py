from django.utils.timezone import now
from django.http import HttpResponse
from rest_framework import viewsets, permissions
from rest_framework.decorators import action, api_view, permission_classes
from rest_framework.response import Response
from rest_framework.views import APIView

from django.forms.models import model_to_dict
from django.utils.dateparse import parse_date

import datetime

from .permissions import RolePermission
from .models import (
    Employee, Vehicle, DriverAuthorization, TrafficViolation, MVPI,
    DriverCard, OperationCard, Mobilization, GPSDataCard, AuditLog
)
from .serializers import (
    EmployeeSerializer, VehicleSerializer, DriverAuthorizationSerializer,
    TrafficViolationSerializer, MVPISerializer, DriverCardSerializer,
    OperationCardSerializer, MobilizationSerializer, GPSDataCardSerializer,
    AuditLogSerializer
)

# ✅ IMPORTANT: import _json_safe so AuditLog JSONField never breaks
from .importers import import_xlsx, _json_safe

from .reports import expiry_report_pdf


def parse_excel_date(value):
    """
    Accepts:
      - datetime/date objects
      - Excel serial numbers
      - strings: DD/MM/YYYY, DD-MM-YYYY, YYYY-MM-DD, etc.
    Returns: python date or None
    """
    if value is None:
        return None

    # Already a date/datetime
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value

    # Excel serial (sometimes numbers)
    if isinstance(value, (int, float)):
        # Excel base date (Windows): 1899-12-30
        base = datetime.date(1899, 12, 30)
        try:
            return base + datetime.timedelta(days=int(value))
        except Exception:
            return None

    # Strings
    s = str(value).strip()
    if not s:
        return None

    # Try common formats
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass

    # Django fallback (YYYY-MM-DD mostly)
    return parse_date(s)


class BaseSoftDeleteViewSet(viewsets.ModelViewSet):
    permission_classes = [RolePermission]

    def get_queryset(self):
        return self.queryset.filter(deleted_at__isnull=True)

    def perform_destroy(self, instance):
        # save "before"
        before = model_to_dict(instance)

        instance.deleted_at = now()
        instance.save()

        # audit delete
        req = self.request
        user = req.user if req and req.user.is_authenticated else None
        username = user.username if user else None
        role = user.groups.first().name if user and user.groups.exists() else None

        AuditLog.objects.create(
            user=user,
            username=username,
            role=role,
            action="SOFT_DELETE",
            module=instance.__class__.__name__,
            record_id=instance.pk,
            ip=req.META.get("REMOTE_ADDR") if req else None,
            user_agent=req.META.get("HTTP_USER_AGENT") if req else None,
            before_json=_json_safe(before),  # ✅ ensure safe
            after_json=_json_safe({"deleted_at": str(instance.deleted_at)}),  # ✅ ensure safe
        )


class EmployeeViewSet(BaseSoftDeleteViewSet):
    queryset = Employee.objects.all()
    serializer_class = EmployeeSerializer


class VehicleViewSet(BaseSoftDeleteViewSet):
    queryset = Vehicle.objects.all()
    serializer_class = VehicleSerializer


class DriverAuthorizationViewSet(BaseSoftDeleteViewSet):
    queryset = DriverAuthorization.objects.all()
    serializer_class = DriverAuthorizationSerializer

    def perform_create(self, serializer):
        obj = serializer.save()
        if obj.start_date and obj.end_date:
            obj.duration_days = (obj.end_date - obj.start_date).days
            obj.year = obj.end_date.year
            obj.save()

    def perform_update(self, serializer):
        obj = serializer.save()
        if obj.start_date and obj.end_date:
            obj.duration_days = (obj.end_date - obj.start_date).days
            obj.year = obj.end_date.year
            obj.save()


class TrafficViolationViewSet(BaseSoftDeleteViewSet):
    queryset = TrafficViolation.objects.all()
    serializer_class = TrafficViolationSerializer

    def perform_create(self, serializer):
        obj = serializer.save()
        if obj.violation_date:
            obj.year = obj.violation_date.year
            obj.save()

    def perform_update(self, serializer):
        obj = serializer.save()
        if obj.violation_date:
            obj.year = obj.violation_date.year
            obj.save()


class MVPIViewSet(BaseSoftDeleteViewSet):
    queryset = MVPI.objects.all()
    serializer_class = MVPISerializer


class DriverCardViewSet(BaseSoftDeleteViewSet):
    queryset = DriverCard.objects.all()
    serializer_class = DriverCardSerializer


class OperationCardViewSet(BaseSoftDeleteViewSet):
    queryset = OperationCard.objects.all()
    serializer_class = OperationCardSerializer


class MobilizationViewSet(BaseSoftDeleteViewSet):
    queryset = Mobilization.objects.all()
    serializer_class = MobilizationSerializer


class GPSDataCardViewSet(BaseSoftDeleteViewSet):
    queryset = GPSDataCard.objects.all()
    serializer_class = GPSDataCardSerializer


class AuditLogViewSet(viewsets.ReadOnlyModelViewSet):
    queryset = AuditLog.objects.all()
    serializer_class = AuditLogSerializer
    permission_classes = [permissions.IsAuthenticated]


class ImportView(APIView):
    """
    POST /api/import/<module>/
    Form-data:
      file: .xlsx

    Supports:
      /api/import/<module>/?dry_run=1
    """
    permission_classes = [permissions.IsAuthenticated]

    def post(self, request, module):
        file = request.FILES.get("file")
        if not file:
            return Response({"error": "No file uploaded"}, status=400)

        dry_run = (request.GET.get("dry_run") or "").lower() in ("1", "true", "yes", "on")

        # ✅ Correct signature: import_xlsx(module, file_obj, dry_run=False)
        result = import_xlsx(module, file, dry_run=dry_run)

        # ✅ Ensure JSONField-safe (Decimal/date/datetime etc.)
        safe_result = _json_safe(result)

        # --- AUDIT IMPORT ---
        user = request.user if request.user.is_authenticated else None
        username = user.username if user else None
        role = user.groups.first().name if user and user.groups.exists() else None

        AuditLog.objects.create(
            user=user,
            username=username,
            role=role,
            action="IMPORT",
            module=module,
            record_id=None,
            ip=request.META.get("REMOTE_ADDR"),
            user_agent=request.META.get("HTTP_USER_AGENT"),
            before_json=None,
            after_json=safe_result,
        )

        return Response(safe_result)


@api_view(["GET"])
@permission_classes([permissions.IsAuthenticated])
def expiry_report(request):
    window = int(request.GET.get("window", "30"))
    pdf_bytes = expiry_report_pdf(window_days=window)
    resp = HttpResponse(pdf_bytes, content_type="application/pdf")
    resp["Content-Disposition"] = f'attachment; filename="idcms_expiry_{window}days.pdf"'
    return resp
