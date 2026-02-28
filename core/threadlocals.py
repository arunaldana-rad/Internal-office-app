from threading import local
_storage = local()

def set_current_request(request):
    _storage.request = request

def get_current_request():
    return getattr(_storage, "request", None)

def clear_current_request():
    if hasattr(_storage, "request"):
        del _storage.request
