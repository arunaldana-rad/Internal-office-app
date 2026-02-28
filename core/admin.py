from django.contrib import admin
from .models import (
    Employee, Vehicle, DriverAuthorization, TrafficViolation, MVPI,
    DriverCard, OperationCard, Mobilization, GPSDataCard, AuditLog, Attachment
)

admin.site.register(Employee)
admin.site.register(Vehicle)
admin.site.register(DriverAuthorization)
admin.site.register(TrafficViolation)
admin.site.register(MVPI)
admin.site.register(DriverCard)
admin.site.register(OperationCard)
admin.site.register(Mobilization)
admin.site.register(GPSDataCard)
admin.site.register(Attachment)
admin.site.register(AuditLog)
