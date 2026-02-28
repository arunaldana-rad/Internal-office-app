from django.db.models.signals import pre_save, post_save
from django.dispatch import receiver
from django.forms.models import model_to_dict
from django.utils.timezone import now

from django.contrib.auth.models import AnonymousUser
from .threadlocals import get_current_request

import datetime
import uuid

def make_json_safe(obj):
    """
    Convert Python objects (date/datetime/uuid/Decimal, etc.) into JSON-safe types.
    """
    if obj is None:
        return None

    # dict
    if isinstance(obj, dict):
        return {str(k): make_json_safe(v) for k, v in obj.items()}

    # list/tuple
    if isinstance(obj, (list, tuple)):
        return [make_json_safe(v) for v in obj]

    # date/datetime
    if isinstance(obj, (datetime.date, datetime.datetime)):
        return obj.isoformat()

    # uuid
    if isinstance(obj, uuid.UUID):
        return str(obj)

    # fallback: allow basic JSON types
    return obj

from .models import (
    Employee, Vehicle, DriverAuthorization, TrafficViolation, MVPI,
    DriverCard, OperationCard, Mobilization, GPSDataCard, AuditLog
)

AUDITED_MODELS = (
    Employee, Vehicle, DriverAuthorization, TrafficViolation, MVPI,
    DriverCard, OperationCard, Mobilization, GPSDataCard
)

# store old state before saving
_old_state = {}

@receiver(pre_save)
def capture_before(sender, instance, **kwargs):
    if sender not in AUDITED_MODELS:
        return
    if instance.pk:
        try:
            old = sender.objects.get(pk=instance.pk)
            _old_state[(sender.__name__, str(instance.pk))] = model_to_dict(old)
        except sender.DoesNotExist:
            _old_state[(sender.__name__, str(instance.pk))] = None

@receiver(post_save)
def audit_after(sender, instance, created, **kwargs):
    if sender not in AUDITED_MODELS:
        return

    request = get_current_request()
    user = getattr(request, "user", None) if request else None
    if not user or isinstance(user, AnonymousUser):
        user_obj = None
        username = None
        role = None
    else:
        user_obj = user
        username = user.username
        # If you want roles: use Django Groups or a profile field.
        # For now we store group name if exists.
        role = user.groups.first().name if user.groups.exists() else "user"

    ip = None
    ua = None
    if request:
        ip = request.META.get("REMOTE_ADDR")
        ua = request.META.get("HTTP_USER_AGENT")

    before = _old_state.pop((sender.__name__, str(instance.pk)), None)
    after = model_to_dict(instance)

    before = make_json_safe(before)
    after = make_json_safe(after)


    AuditLog.objects.create(
        user=user_obj,
        username=username,
        role=role,
        action="CREATE" if created else "UPDATE",
        module=sender.__name__,
        record_id=instance.pk,
        ip=ip,
        user_agent=ua,
        before_json=before,
        after_json=after
    )
