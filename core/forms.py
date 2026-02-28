from django import forms

from .models import (
    Employee,
    Vehicle,
    MVPI,
    DriverCard,
    OperationCard,
    DriverAuthorization,
    TrafficViolation,
    Mobilization,
    GPSDataCard,
    StandbyEntry,
)


class EmployeeForm(forms.ModelForm):
    class Meta:
        model = Employee
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class VehicleForm(forms.ModelForm):
    class Meta:
        model = Vehicle
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class MVPIForm(forms.ModelForm):
    class Meta:
        model = MVPI
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class DriverCardForm(forms.ModelForm):
    class Meta:
        model = DriverCard
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class OperationCardForm(forms.ModelForm):
    class Meta:
        model = OperationCard
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class DriverAuthorizationForm(forms.ModelForm):
    class Meta:
        model = DriverAuthorization
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class TrafficViolationForm(forms.ModelForm):
    class Meta:
        model = TrafficViolation
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class MobilizationForm(forms.ModelForm):
    class Meta:
        model = Mobilization
        fields = [
            "date",
            "vehicle_type",
            "door_no",
            "plate_no",
            "client",
            "site",
            "driver",
            "end_date",
            "notes",
        ]
        widgets = {
            "date": forms.DateInput(attrs={"type": "date", "class": "form-control"}),
            "vehicle_type": forms.TextInput(attrs={"class": "form-control"}),
            "door_no": forms.TextInput(attrs={"class": "form-control"}),
            "plate_no": forms.TextInput(attrs={"class": "form-control"}),
            "client": forms.TextInput(attrs={"class": "form-control"}),
            "site": forms.TextInput(attrs={"class": "form-control"}),
            "driver": forms.TextInput(attrs={"class": "form-control"}),
            "end_date": forms.DateInput(attrs={"type": "date", "class": "form-control"}),
            "notes": forms.Textarea(attrs={"class": "form-control", "rows": 3}),
        }


class GPSDeviceForm(forms.ModelForm):
    class Meta:
        model = GPSDataCard
        exclude = ("id", "created_at", "updated_at", "deleted_at")


class StandbyEntryForm(forms.ModelForm):
    class Meta:
        model = StandbyEntry
        fields = [
            "report_date",
            "category",
            "employee_name",
            "trade",
            "iqama_passport_no",
            "nationality",
            "remarks",
            "additional_info",
            "sort_order",
        ]
        widgets = {
            "report_date": forms.DateInput(attrs={"type": "date", "class": "form-control"}),
            "category": forms.Select(attrs={"class": "form-select"}),
            "employee_name": forms.TextInput(attrs={"class": "form-control"}),
            "trade": forms.TextInput(attrs={"class": "form-control"}),
            "iqama_passport_no": forms.TextInput(attrs={"class": "form-control"}),
            "nationality": forms.TextInput(attrs={"class": "form-control"}),
            "remarks": forms.TextInput(attrs={"class": "form-control"}),
            "additional_info": forms.TextInput(attrs={"class": "form-control"}),
            "sort_order": forms.NumberInput(attrs={"class": "form-control"}),
        }
