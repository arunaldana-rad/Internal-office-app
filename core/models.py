import uuid
from django.db import models
from django.contrib.auth.models import User
from django.core.serializers.json import DjangoJSONEncoder


class SoftDeleteModel(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    deleted_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        abstract = True

    @property
    def is_deleted(self):
        return self.deleted_at is not None

class Employee(SoftDeleteModel):
    employee_id = models.CharField(max_length=50, unique=True)
    name = models.CharField(max_length=200)
    trade = models.CharField(max_length=200, blank=True, null=True)
    nationality = models.CharField(max_length=100, blank=True, null=True)
    dob = models.DateField(blank=True, null=True)

    passport_number = models.CharField(max_length=80, blank=True, null=True)
    passport_expiry = models.DateField(blank=True, null=True)

    iqama_number = models.CharField(max_length=80, blank=True, null=True)
    iqama_issued = models.DateField(blank=True, null=True)
    iqama_expiry = models.DateField(blank=True, null=True)
    iqama_renewal = models.DateField(blank=True, null=True)

    blood_type = models.CharField(max_length=20, blank=True, null=True)
    dl_expiry = models.DateField(blank=True, null=True)
    med_insurance_expiry = models.DateField(blank=True, null=True)
    mobile = models.CharField(max_length=50, blank=True, null=True)
    notes = models.TextField(blank=True, null=True)

    def __str__(self):
        return f"{self.employee_id} - {self.name}"

class Vehicle(SoftDeleteModel):
    door_no = models.CharField(max_length=50, unique=True)
    vehicle_name = models.CharField(max_length=200, blank=True, null=True)
    model = models.CharField(max_length=100, blank=True, null=True)
    color = models.CharField(max_length=50, blank=True, null=True)
    plate_no = models.CharField(max_length=50, unique=True, blank=True, null=True)
    chassis_no = models.CharField(max_length=80, unique=True, blank=True, null=True)

    istimara_no = models.CharField(max_length=80, blank=True, null=True)
    istimara_expiry = models.DateField(blank=True, null=True)

    status = models.CharField(max_length=50, default="Active")
    notes = models.TextField(blank=True, null=True)

    def __str__(self):
        return self.door_no

class DriverAuthorization(SoftDeleteModel):
    door_no = models.CharField(max_length=50, blank=True, null=True)
    plate_no = models.CharField(max_length=50, blank=True, null=True)
    driver_name = models.CharField(max_length=200)
    start_date = models.DateField(blank=True, null=True)
    end_date = models.DateField(blank=True, null=True)
    duration_days = models.IntegerField(blank=True, null=True)
    year = models.IntegerField(blank=True, null=True)
    notes = models.TextField(blank=True, null=True)

class TrafficViolation(SoftDeleteModel):
    employee_id = models.CharField(max_length=50, blank=True, null=True)
    iqama_number = models.CharField(max_length=80, blank=True, null=True)
    door_no = models.CharField(max_length=50, blank=True, null=True)
    plate_no = models.CharField(max_length=50, blank=True, null=True)

    violation_no = models.CharField(max_length=100, unique=True, blank=True, null=True)
    violation_date = models.DateField(blank=True, null=True)
    responsibility = models.CharField(max_length=50, blank=True, null=True)  # Company/Individual
    details = models.TextField(blank=True, null=True)
    amount = models.DecimalField(max_digits=12, decimal_places=2, blank=True, null=True)
    payment_status = models.CharField(max_length=50, blank=True, null=True)  # Paid/Pending
    year = models.IntegerField(blank=True, null=True)

class MVPI(SoftDeleteModel):
    door_no = models.CharField(max_length=50, blank=True, null=True)
    vehicle_name = models.CharField(max_length=200, blank=True, null=True)
    model = models.CharField(max_length=100, blank=True, null=True)
    plate_no = models.CharField(max_length=50, blank=True, null=True)
    cr = models.CharField(max_length=100, blank=True, null=True)
    mvpi_expiry = models.DateField(blank=True, null=True)
    current_location = models.CharField(max_length=200, blank=True, null=True)
    assigned_driver = models.CharField(max_length=200, blank=True, null=True)
    notes = models.TextField(blank=True, null=True)

class DriverCard(SoftDeleteModel):
    card_number = models.CharField(max_length=100, unique=True)
    category = models.CharField(max_length=50, blank=True, null=True)  # Heavy/Bus
    driver_name = models.CharField(max_length=200, blank=True, null=True)
    driver_id = models.CharField(max_length=100, blank=True, null=True)  # iqama id
    issued_date = models.DateField(blank=True, null=True)
    expiry_date = models.DateField(blank=True, null=True)
    status = models.CharField(max_length=50, default="Active")

class OperationCard(SoftDeleteModel):
    card_number = models.CharField(max_length=100, unique=True)
    vehicle_door_no = models.CharField(max_length=50, blank=True, null=True)
    vehicle_type = models.CharField(max_length=80, blank=True, null=True)
    plate_no = models.CharField(max_length=50, blank=True, null=True)
    issued_date = models.DateField(blank=True, null=True)
    expiry_date = models.DateField(blank=True, null=True)
    renewed_date = models.DateField(blank=True, null=True)

class Mobilization(SoftDeleteModel):
    date = models.DateField(blank=True, null=True)

    vehicle_type = models.CharField(max_length=80, blank=True, null=True)
    door_no = models.CharField(max_length=50, blank=True, null=True)
    plate_no = models.CharField(max_length=50, blank=True, null=True)

    client = models.CharField(max_length=200, blank=True, null=True)
    site = models.CharField(max_length=200, blank=True, null=True)

    driver = models.CharField(max_length=200, blank=True, null=True)
    end_date = models.DateField(blank=True, null=True)

    notes = models.TextField(blank=True, null=True)


class GPSDataCard(SoftDeleteModel):
    device_id = models.CharField(max_length=100, unique=True, blank=True, null=True)
    vehicle_door_no = models.CharField(max_length=50, blank=True, null=True)
    sim_no = models.CharField(max_length=100, blank=True, null=True)
    provider = models.CharField(max_length=80, blank=True, null=True)
    issued_date = models.DateField(blank=True, null=True)
    expiry_date = models.DateField(blank=True, null=True)
    notes = models.TextField(blank=True, null=True)

class Attachment(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    module = models.CharField(max_length=50)
    record_id = models.UUIDField()
    file = models.FileField(upload_to="attachments/%Y/%m/")
    file_name = models.CharField(max_length=255)
    mime_type = models.CharField(max_length=100, blank=True, null=True)
    uploaded_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL)
    uploaded_at = models.DateTimeField(auto_now_add=True)

class AuditLog(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    ts = models.DateTimeField(auto_now_add=True)
    user = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL)
    username = models.CharField(max_length=150, blank=True, null=True)
    role = models.CharField(max_length=50, blank=True, null=True)
    action = models.CharField(max_length=50)
    module = models.CharField(max_length=50)
    record_id = models.UUIDField(blank=True, null=True)

    ip = models.GenericIPAddressField(blank=True, null=True)
    user_agent = models.TextField(blank=True, null=True)

    before_json = models.JSONField(blank=True, null=True, encoder=DjangoJSONEncoder)
    after_json  = models.JSONField(blank=True, null=True, encoder=DjangoJSONEncoder)

    class Meta:
        ordering = ["-ts"]


from django.db import models
from django.conf import settings
from django.utils import timezone

class ExpiryUpdateLog(models.Model):
    """
    Stores history when expiry-related fields are changed/renewed.
    """
    created_at = models.DateTimeField(auto_now_add=True)

    # who updated (optional)
    updated_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        null=True, blank=True,
        on_delete=models.SET_NULL,
        related_name="expiry_updates"
    )

    # what record was updated
    model_name = models.CharField(max_length=50)   # e.g. Employee, Vehicle
    object_id = models.CharField(max_length=64)    # UUID as string is fine

    # category (passport/iqama/dl/istimara/...)
    category = models.CharField(max_length=30)

    # identity columns shown in PDF ("relevant number")
    ref1 = models.CharField(max_length=200, blank=True, null=True)  # e.g. passport no / iqama no / card no / etc
    ref2 = models.CharField(max_length=200, blank=True, null=True)  # optional

    # expiry change
    field_name = models.CharField(max_length=50)   # e.g. passport_expiry
    old_value = models.DateField(null=True, blank=True)
    new_value = models.DateField(null=True, blank=True)

    # extra display
    display_name = models.CharField(max_length=200, blank=True, null=True)  # e.g. employee name / vehicle door
    notes = models.TextField(blank=True, null=True)

    def __str__(self):
        return f"{self.category} {self.model_name}:{self.object_id} {self.old_value} -> {self.new_value}"


from django.db import models
from django.utils import timezone

class StandbyEntry(models.Model):
    CATEGORY_OFFICE = "office"
    CATEGORY_WORKSHOP = "workshop"
    CATEGORY_MANPOWER = "manpower"
    CATEGORY_DRIVERS = "drivers"
    CATEGORY_MOB_SCHEDULED = "mob_scheduled"
    CATEGORY_TEMP_REPLACEMENT = "temp_replacement"
    CATEGORY_VACATION = "vacation"
    CATEGORY_NO_WORK = "no_work"
    CATEGORY_AWAITING_DL = "awaiting_dl"

    CATEGORY_CHOICES = [
        (CATEGORY_OFFICE, "Office Staff"),
        (CATEGORY_WORKSHOP, "Workshop employees"),
        (CATEGORY_MANPOWER, "Manpower Available for Supply"),
        (CATEGORY_DRIVERS, "Drivers Available for Supply"),
        (CATEGORY_MOB_SCHEDULED, "Mobilization Scheduled/Docs Submitted"),
        (CATEGORY_TEMP_REPLACEMENT, "Temp Replacement Given"),
        (CATEGORY_VACATION, "Vacation List"),
        (CATEGORY_NO_WORK, "No Work Category"),
        (CATEGORY_AWAITING_DL, "Awaiting Driving License Category"),
    ]

    report_date = models.DateField(default=timezone.localdate, db_index=True)
    category = models.CharField(max_length=32, choices=CATEGORY_CHOICES, db_index=True)

    employee_name = models.CharField(max_length=255)
    trade = models.CharField(max_length=255, blank=True, default="")
    iqama_passport_no = models.CharField(max_length=64, blank=True, default="")
    nationality = models.CharField(max_length=64, blank=True, default="")
    remarks = models.CharField(max_length=255, blank=True, default="")
    additional_info = models.CharField(max_length=255, blank=True, default="")

    sort_order = models.PositiveIntegerField(default=0)

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ["category", "sort_order", "employee_name"]

    def __str__(self):
        return f"{self.report_date} - {self.get_category_display()} - {self.employee_name}"
