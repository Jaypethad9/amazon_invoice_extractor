from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_not_required
from django.contrib.auth.views import LoginView
from django.db import IntegrityError, transaction
from django.shortcuts import redirect, render
from django.views.decorators.cache import never_cache
from django.views.decorators.debug import sensitive_post_parameters

from .forms import NicknameForm, RegistrationForm, SignInForm
from .models import Upload, Workspace, new_workspace_key


class SignInView(LoginView):
    template_name = "account.html"
    redirect_authenticated_user = True
    authentication_form = SignInForm

    def form_valid(self, form):
        response = super().form_valid(form)
        if nickname := form.cleaned_data["nickname"]:
            Workspace.for_user(form.get_user()).update_nickname(nickname)
        return response


@never_cache
def edit_nickname(request):
    account = Workspace.for_user(request.user)
    form = NicknameForm(request.POST if request.method == "POST" else None, instance=account)
    if form.is_valid():
        form.save()
        messages.success(request, "Nickname updated." if account.nickname else "Nickname removed.")
        return redirect("/")
    return render(request, "nickname.html", {"form": form})


@login_not_required
@never_cache
@sensitive_post_parameters("password1", "password2")
def register(request):
    if request.user.is_authenticated:
        return redirect("/")
    session_key = request.session.get("workspace")
    can_import = (
        session_key
        and Upload.objects.filter(owner=session_key).exists()
        and not Workspace.objects.filter(key=session_key).exists()
    )
    form = RegistrationForm(request.POST if request.method == "POST" else None)
    if form.is_valid():
        key = (
            session_key if can_import and request.POST.get("import_scans") else new_workspace_key()
        )
        try:
            with transaction.atomic():
                user = form.save()
                Workspace.objects.create(user=user, key=key, nickname=form.cleaned_data["nickname"])
        except IntegrityError:
            form.add_error(None, "This username or scan history is already linked to an account.")
        else:
            request.session.pop("workspace", None)
            login(request, user)
            messages.success(request, "Account created.")
            return redirect("/")
    return render(
        request, "account.html", {"form": form, "registering": True, "can_import": can_import}
    )
