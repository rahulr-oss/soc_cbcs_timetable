from functools import wraps
from flask import flash, jsonify, redirect, request, session, url_for


def is_coordinator_logged_in() -> bool:
    return session.get("coordinator_logged_in") is True


def _wants_json_response() -> bool:
    if request.is_json or request.path.startswith("/cbcs/api/"):
        return True
    accept = request.accept_mimetypes
    return (
        accept.best == "application/json"
        or request.headers.get("X-Requested-With") == "XMLHttpRequest"
    )


def _full_request_target() -> str:
    if request.query_string:
        return f"{request.path}?{request.query_string.decode('utf-8', errors='ignore')}"
    return request.path


def require_coordinator(f):
    """Decorator gating view functions and API endpoints behind coordinator login."""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not is_coordinator_logged_in():
            next_target = _full_request_target()
            login_target = url_for("login", next=next_target)
            if _wants_json_response():
                return (
                    jsonify(
                        {
                            "status": "error",
                            "error": "Coordinator authentication required.",
                            "login_url": login_target,
                        }
                    ),
                    401,
                )
            flash("Please log in as coordinator to access this module.", "warning")
            return redirect(login_target)
        return f(*args, **kwargs)

    return decorated_function
