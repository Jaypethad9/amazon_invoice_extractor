"""Google Identity Services sign-in and explicit linking to a local workspace."""

import re
import secrets

from django.conf import settings
from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_not_required
from django.contrib.auth.models import User
from django.db import IntegrityError, transaction
from django.http import Http404
from django.shortcuts import redirect, render
from django.utils.crypto import constant_time_compare
from django.views.decorators.cache import never_cache
from django.views.decorators.debug import sensitive_post_parameters
from django.views.decorators.http import require_POST

from .forms import NicknameForm
from .models import Workspace, new_workspace_key

CLIENT_FILE = settings.BASE_DIR / ".google-client-id"


def client_id():
    value = settings.GOOGLE_CLIENT_ID
    if not value and CLIENT_FILE.is_file():
        value = CLIENT_FILE.read_text(encoding="utf-8-sig").strip()
    if re.fullmatch(r"[0-9]+-[a-zA-Z0-9_-]+\.apps\.googleusercontent\.com", value):
        return value
    return ""


GOOGLE_PAGES = ("/login/", "/register/", "/connect-google/")


def google_origin(get_response):
    def middleware(request):
        if request.path not in GOOGLE_PAGES or not client_id():
            return get_response(request)
        # Keep the local Google popup on the approved hostname. Never forward POST data.
        if (
            request.method == "GET"
            and request.get_host() == "127.0.0.1:8000"
            and (not request.user.is_authenticated or request.path == "/connect-google/")
        ):
            return redirect("http://localhost:8000" + request.get_full_path())
        response = get_response(request)
        # Google checks the referring origin. Keep query strings and paths private.
        response["Referrer-Policy"] = "strict-origin-when-cross-origin"
        return response

    return middleware


def google_context(request):
    identifier = client_id()
    if not identifier:
        return {}
    context = {"google_client_id": identifier}
    if request.path in GOOGLE_PAGES:
        context["google_nonce"] = request.session.setdefault(
            "google_nonce", secrets.token_urlsafe(32)
        )
    return context


@never_cache
def connect(request):
    if not client_id():
        raise Http404
    return render(request, "connect.html")


class VerificationError(Exception):
    """A safe error to show without exposing credentials."""


def verify(credential, audience):
    from google.auth.exceptions import GoogleAuthError, InvalidValue, TransportError
    from google.auth.transport.requests import Request
    from google.oauth2.id_token import verify_oauth2_token

    try:
        return verify_oauth2_token(
            credential, Request(), audience=audience, clock_skew_in_seconds=15
        )
    except TransportError:
        raise VerificationError(
            "Folio could not reach Google’s verification service. Try again shortly."
        ) from None
    except InvalidValue as error:
        if str(error).startswith(("Token used too early", "Token expired")):
            raise VerificationError(
                "Sign-in time mismatch. Sync your computer clock and try again."
            ) from None
        return {}
    except (ValueError, GoogleAuthError, KeyError, TypeError):
        return {}


@login_not_required
@require_POST
@never_cache
@sensitive_post_parameters("credential", "password")
def sign_in(request):
    audience = client_id()
    if not audience:
        raise Http404
    linking = request.user.is_authenticated
    target = "connect_google" if linking else "login"

    def fail(message):
        messages.error(request, message)
        return redirect(target)

    nonce = request.session.pop("google_nonce", None)
    credential = request.POST.get("credential", "")
    if not nonce or not credential or len(credential) > 16384:
        return fail("Google sign-in expired. Please try again.")
    if linking and not request.user.check_password(request.POST.get("password", "")):
        return fail("Enter the correct Folio password to connect Google.")
    try:
        claims = verify(credential, audience)
    except VerificationError as error:
        return fail(str(error))
    subject = claims.get("sub")
    if not isinstance(subject, str) or not 0 < len(subject) <= 255:
        return fail("Google could not verify this sign-in. Please try again.")
    if not constant_time_compare(claims.get("nonce", ""), nonce):
        return fail(
            "This sign-in no longer matches your browser session. Reload this page and try again."
        )
    if claims.get("email_verified") is not True:
        return fail("Choose a Google account with a verified email address.")
    profile = NicknameForm(request.POST)
    if not profile.is_valid():
        return fail("Use a nickname of up to 32 characters.")
    nickname = profile.cleaned_data["nickname"]

    try:
        with transaction.atomic():
            account = (
                Workspace.objects.select_related("user").filter(google_subject=subject).first()
            )
            if linking:
                if account:
                    return fail("That Google account is already connected.")
                workspace = Workspace.for_user(request.user)
                if not Workspace.objects.filter(pk=workspace.pk, google_subject=None).update(
                    google_subject=subject
                ):
                    return fail("This workspace already has a Google account.")
                messages.success(
                    request, "Google connected. Both login methods open this workspace."
                )
                return redirect("/")
            if account:
                user = account.user
                if not user.is_active:
                    return fail("This account is inactive.")
                account.update_nickname(nickname)
            else:
                user = User.objects.create_user(
                    username="google_" + secrets.token_hex(10),
                    email=claims.get("email", ""),
                    first_name=(claims.get("given_name") or "")[:150],
                )
                Workspace.objects.create(
                    user=user, key=new_workspace_key(), google_subject=subject, nickname=nickname
                )
    except IntegrityError:
        return fail("Could not connect this account. Please try again.")
    login(request, user)
    return redirect("/")
