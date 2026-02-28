from rest_framework.permissions import BasePermission, SAFE_METHODS

def get_role(user):
    if not user or not user.is_authenticated:
        return None
    # We'll store role in Django Group name (ADMIN, OFFICE_L1, OFFICE_L2, OWNER)
    g = user.groups.first()
    return g.name if g else None

class RolePermission(BasePermission):
    """
    Rules:
    - ADMIN: full access
    - OFFICE_L1: can read + create + update, cannot delete
    - OFFICE_L2: can read + create + update, cannot delete
    - OWNER: read-only
    """
    def has_permission(self, request, view):
        role = get_role(request.user)
        if request.method in SAFE_METHODS:
            return True

        if role == "OWNER":
            return False

        # allow create/update for these
        if role in ("ADMIN", "OFFICE_L1", "OFFICE_L2"):
            return True

        return False

    def has_object_permission(self, request, view, obj):
        role = get_role(request.user)
        if request.method in SAFE_METHODS:
            return True

        if role == "OWNER":
            return False

        # delete only for ADMIN
        if request.method == "DELETE":
            return role == "ADMIN"

        return role in ("ADMIN", "OFFICE_L1", "OFFICE_L2")
