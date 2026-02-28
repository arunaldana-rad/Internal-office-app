from django.urls import path
from . import web_views

app_name = "web"

urlpatterns = [
    # Home (landing page)
    path("", web_views.home, name="home"),

    # Optional: keep old dashboard separately
    path("dashboard/", web_views.dashboard, name="dashboard"),

    # Download Excel template
    path("templates/<str:module>.xlsx", web_views.download_template, name="download_template"),

    # Employees
    path("employees/", web_views.employee_list, name="employee_list"),
    path("employees/new/", web_views.employee_create, name="employee_create"),
    path("employees/<uuid:pk>/edit/", web_views.employee_edit, name="employee_edit"),
    path("employees/<uuid:pk>/delete/", web_views.employee_delete, name="employee_delete"),

    # Vehicles
    path("vehicles/", web_views.vehicle_list, name="vehicle_list"),
    path("vehicles/new/", web_views.vehicle_create, name="vehicle_create"),
    path("vehicles/<uuid:pk>/edit/", web_views.vehicle_edit, name="vehicle_edit"),
    path("vehicles/<uuid:pk>/delete/", web_views.vehicle_delete, name="vehicle_delete"),

    # MVPI
    path("mvpi/", web_views.mvpi_list, name="mvpi_list"),
    path("mvpi/new/", web_views.mvpi_create, name="mvpi_create"),
    path("mvpi/<uuid:pk>/edit/", web_views.mvpi_edit, name="mvpi_edit"),
    path("mvpi/<uuid:pk>/delete/", web_views.mvpi_delete, name="mvpi_delete"),

    # Driver Cards
    path("driver-cards/", web_views.drivercard_list, name="drivercard_list"),
    path("driver-cards/new/", web_views.drivercard_create, name="drivercard_create"),
    path("driver-cards/<uuid:pk>/edit/", web_views.drivercard_edit, name="drivercard_edit"),
    path("driver-cards/<uuid:pk>/delete/", web_views.drivercard_delete, name="drivercard_delete"),

    # Operation Cards
    path("operation-cards/", web_views.operationcard_list, name="operationcard_list"),
    path("operation-cards/new/", web_views.operationcard_create, name="operationcard_create"),
    path("operation-cards/<uuid:pk>/edit/", web_views.operationcard_edit, name="operationcard_edit"),
    path("operation-cards/<uuid:pk>/delete/", web_views.operationcard_delete, name="operationcard_delete"),

    # Driver Authorization
    path("driver-auth/", web_views.driverauth_list, name="driverauth_list"),
    path("driver-auth/new/", web_views.driverauth_create, name="driverauth_create"),
    path("driver-auth/<uuid:pk>/edit/", web_views.driverauth_edit, name="driverauth_edit"),
    path("driver-auth/<uuid:pk>/delete/", web_views.driverauth_delete, name="driverauth_delete"),

    # Traffic
    path("traffic/", web_views.traffic_list, name="traffic_list"),
    path("traffic/new/", web_views.traffic_create, name="traffic_create"),
    path("traffic/<uuid:pk>/edit/", web_views.traffic_edit, name="traffic_edit"),
    path("traffic/<uuid:pk>/delete/", web_views.traffic_delete, name="traffic_delete"),

    # Mobilization
    path("mobilization/", web_views.mobilization_list, name="mobilization_list"),
    path("mobilization/new/", web_views.mobilization_create, name="mobilization_create"),
    path("mobilization/<uuid:pk>/edit/", web_views.mobilization_edit, name="mobilization_edit"),
    path("mobilization/<uuid:pk>/delete/", web_views.mobilization_delete, name="mobilization_delete"),


    # GPS
    path("gps/", web_views.gps_list, name="gps_list"),
    path("gps/new/", web_views.gps_create, name="gps_create"),
    path("gps/<uuid:pk>/edit/", web_views.gps_edit, name="gps_edit"),
    path("gps/<uuid:pk>/delete/", web_views.gps_delete, name="gps_delete"),

    # Import (one reusable page)
    path("import/<str:module>/", web_views.import_page, name="import_page"),

    # PDF report
    path("reports/expiry.pdf", web_views.expiry_report_pdf, name="expiry_report_pdf"),


    # Update Expiry PDF Report
    path("reports/updated-expiry.pdf", web_views.updated_expiry_report_pdf, name="updated_expiry_report_pdf"),

    #Standby

    path("standby/", web_views.standby_list, name="standby_list"),
    path("standby/new/", web_views.standby_create, name="standby_create"),
    path("standby/<int:pk>/edit/", web_views.standby_edit, name="standby_edit"),
    path("standby/<int:pk>/delete/", web_views.standby_delete, name="standby_delete"),
    path("standby/print/", web_views.standby_print, name="standby_print"),
]

