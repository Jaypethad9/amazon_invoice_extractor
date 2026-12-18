import secrets

from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_not_required
from django.contrib.auth.forms import UserCreationForm
from django.db import IntegrityError, transaction
from django.shortcuts import redirect, render
from django.views.decorators.cache import never_cache
from django.views.decorators.debug import sensitive_post_parameters

from .models import Upload, Workspace


@login_not_required
@never_cache
@sensitive_post_parameters("password1", "password2")
def register(request):
    if request.user.is_authenticated:
        return redirect("/")
    legacy = request.session.get("workspace")
    can_import = (legacy and Upload.objects.filter(owner=legacy).exists()
                  and not Workspace.objects.filter(key=legacy).exists())
    form = UserCreationForm(request.POST if request.method == "POST" else None)
    if form.is_valid():
        key = legacy if can_import and request.POST.get("import_scans") else secrets.token_hex(16)
        try:
            with transaction.atomic():
                user = form.save()
                Workspace.objects.create(user=user, key=key)
        except IntegrityError:
            form.add_error(None, "This username or scan history is already linked to an account.")
        else:
            request.session.pop("workspace", None)
            login(request, user)
            messages.success(request, "Account created.")
            return redirect("/")
    return render(request, "account.html", {"form": form, "registering": True,
                                            "can_import": can_import})
