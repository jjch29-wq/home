"""Authentication primitives for the central mobile application."""
import os
import secrets

MOBILE_TOKEN_ENV = "PMI_CENTRAL_MOBILE_TOKEN"
MOBILE_COOKIE = "central_mobile_access"


def configured_token():
    return os.environ.get(MOBILE_TOKEN_ENV, "").strip()


def supplied_token(request):
    return (
        request.headers.get("X-Central-Token", "").strip()
        or request.cookies.get(MOBILE_COOKIE, "").strip()
        or request.query_params.get("access_token", "").strip()
    )


def token_is_valid(request, expected):
    supplied = supplied_token(request)
    return bool(supplied) and secrets.compare_digest(supplied, expected)


def remember_query_token(response, request, expected):
    if request.query_params.get("access_token", "").strip():
        response.set_cookie(
            MOBILE_COOKIE,
            expected,
            httponly=True,
            samesite="strict",
            max_age=12 * 60 * 60,
        )
