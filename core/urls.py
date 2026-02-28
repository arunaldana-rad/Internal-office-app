from django.urls import path, include
from rest_framework.routers import DefaultRouter
from .views import (
    EmployeeViewSet, VehicleViewSet, DriverAuthorizationViewSet,
    TrafficViolationViewSet, MVPIViewSet, DriverCardViewSet,
    OperationCardViewSet, MobilizationViewSet, GPSDataCardViewSet,
    AuditLogViewSet, ImportView, expiry_report
)

router = DefaultRouter()
router.register(r"employees", EmployeeViewSet)
router.register(r"vehicles", VehicleViewSet)
router.register(r"driver-auth", DriverAuthorizationViewSet)
router.register(r"traffic", TrafficViolationViewSet)
router.register(r"mvpi", MVPIViewSet)
router.register(r"driver-cards", DriverCardViewSet)
router.register(r"operation-cards", OperationCardViewSet)
router.register(r"mobilization", MobilizationViewSet)
router.register(r"gps", GPSDataCardViewSet)
router.register(r"audit", AuditLogViewSet)

urlpatterns = [
    path("", include(router.urls)),
    path("import/<str:module>/", ImportView.as_view()),
    path("reports/expiry.pdf", expiry_report),
]
