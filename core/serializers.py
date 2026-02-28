from rest_framework import serializers
from .models import (
    Employee, Vehicle, DriverAuthorization, TrafficViolation, MVPI,
    DriverCard, OperationCard, Mobilization, GPSDataCard, AuditLog
)

class SoftDeleteSerializerMixin(serializers.ModelSerializer):
    class Meta:
        fields = "__all__"
        read_only_fields = ("id", "created_at", "updated_at", "deleted_at")

class EmployeeSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = Employee

class VehicleSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = Vehicle

class DriverAuthorizationSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = DriverAuthorization

class TrafficViolationSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = TrafficViolation

class MVPISerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = MVPI

class DriverCardSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = DriverCard

class OperationCardSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = OperationCard

class MobilizationSerializer(serializers.ModelSerializer):
    class Meta:
        model = Mobilization
        fields = "__all__"

class GPSDataCardSerializer(SoftDeleteSerializerMixin):
    class Meta(SoftDeleteSerializerMixin.Meta):
        model = GPSDataCard

class AuditLogSerializer(serializers.ModelSerializer):
    class Meta:
        model = AuditLog
        fields = "__all__"
