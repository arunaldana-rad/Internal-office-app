import io
from datetime import date, timedelta
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

from .models import Employee, Vehicle, DriverAuthorization, MVPI, DriverCard, OperationCard, GPSDataCard

def expiry_report_pdf(window_days: int = 30):
    """
    Creates a PDF listing items expiring within 'window_days' + already expired.
    """
    today = date.today()
    end = today + timedelta(days=window_days)

    rows = []

    # EMPLOYEE
    for e in Employee.objects.filter(deleted_at__isnull=True):
        if e.passport_expiry and e.passport_expiry <= end:
            rows.append(("Employee", e.employee_id, e.name, "Passport Expiry", str(e.passport_expiry)))
        if e.iqama_expiry and e.iqama_expiry <= end:
            rows.append(("Employee", e.employee_id, e.name, "Iqama Expiry", str(e.iqama_expiry)))
        if e.dl_expiry and e.dl_expiry <= end:
            rows.append(("Employee", e.employee_id, e.name, "DL Expiry", str(e.dl_expiry)))
        if e.med_insurance_expiry and e.med_insurance_expiry <= end:
            rows.append(("Employee", e.employee_id, e.name, "Medical Insurance", str(e.med_insurance_expiry)))

    # VEHICLE
    for v in Vehicle.objects.filter(deleted_at__isnull=True):
        if v.istimara_expiry and v.istimara_expiry <= end:
            rows.append(("Vehicle", v.door_no, v.plate_no or "", "Istimara Expiry", str(v.istimara_expiry)))

    # DRIVER AUTH
    for a in DriverAuthorization.objects.filter(deleted_at__isnull=True):
        if a.end_date and a.end_date <= end:
            rows.append(("DriverAuth", a.driver_name, a.door_no or "", "Authorization End", str(a.end_date)))

    # MVPI
    for m in MVPI.objects.filter(deleted_at__isnull=True):
        if m.mvpi_expiry and m.mvpi_expiry <= end:
            rows.append(("MVPI", m.door_no or "", m.plate_no or "", "MVPI Expiry", str(m.mvpi_expiry)))

    # DRIVER CARD
    for d in DriverCard.objects.filter(deleted_at__isnull=True):
        if d.expiry_date and d.expiry_date <= end:
            rows.append(("DriverCard", d.card_number, d.driver_name or "", "Card Expiry", str(d.expiry_date)))

    # OPERATION CARD
    for o in OperationCard.objects.filter(deleted_at__isnull=True):
        if o.expiry_date and o.expiry_date <= end:
            rows.append(("OperationCard", o.card_number, o.vehicle_door_no or "", "Card Expiry", str(o.expiry_date)))

    # GPS
    for g in GPSDataCard.objects.filter(deleted_at__isnull=True):
        if g.expiry_date and g.expiry_date <= end:
            rows.append(("GPS", g.device_id or "", g.sim_no or "", "Data Expiry", str(g.expiry_date)))

    # Build PDF
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4

    c.setFont("Helvetica-Bold", 14)
    c.drawString(40, height - 40, f"IDCMS Expiry Report (window: {window_days} days)")
    c.setFont("Helvetica", 10)
    c.drawString(40, height - 60, f"Generated: {today.isoformat()}  |  Total Items: {len(rows)}")

    y = height - 90
    c.setFont("Helvetica-Bold", 9)
    c.drawString(40, y, "Module")
    c.drawString(110, y, "Key")
    c.drawString(220, y, "Name/Ref")
    c.drawString(380, y, "Field")
    c.drawString(470, y, "Expiry")
    y -= 16

    c.setFont("Helvetica", 9)
    for r in rows:
        if y < 60:
            c.showPage()
            y = height - 40
            c.setFont("Helvetica", 9)
        c.drawString(40, y, str(r[0])[:10])
        c.drawString(110, y, str(r[1])[:16])
        c.drawString(220, y, str(r[2])[:24])
        c.drawString(380, y, str(r[3])[:16])
        c.drawString(470, y, str(r[4])[:12])
        y -= 14

    c.save()
    buffer.seek(0)
    return buffer.getvalue()
