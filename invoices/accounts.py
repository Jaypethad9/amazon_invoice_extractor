import secrets

from django import forms
from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_not_required
from django.contrib.auth.forms import AuthenticationForm, UserCreationForm
from django.contrib.auth.views import LoginView
from django.db import IntegrityError, transaction
from django.shortcuts import redirect, render
from django.views.decorators.cache import never_cache
from django.views.decorators.debug import sensitive_post_parameters

from .models import Upload, Workspace


def nickname_field():
    return forms.CharField(required=False, max_length=32,
                           widget=forms.TextInput(attrs={"autocomplete": "nickname", "form": "credentials"}))


class RegistrationForm(UserCreationForm):
    nickname = nickname_field()


class SignInForm(AuthenticationForm):
    nickname = nickname_field()


class SignInView(LoginView):
    template_name = "account.html"
    redirect_authenticated_user = True
    authentication_form = SignInForm

    def form_valid(self, form):
        response = super().form_valid(form)
        if nickname := form.cleaned_data["nickname"]:
            account, _ = Workspace.objects.get_or_create(
                user=form.get_user(), defaults={"key": secrets.token_hex(16)})
            account.nickname = nickname
            account.save(update_fields=["nickname"])
        return response


@never_cache
def edit_nickname(request):
    account, _ = Workspace.objects.get_or_create(
        user=request.user, defaults={"key": secrets.token_hex(16)})
    form = NicknameForm(request.POST if request.method == "POST" else None, instance=account)
    if form.is_valid():
        form.save()
        messages.success(request, "Nickname updated." if account.nickname else "Nickname removed.")
        return redirect("/")
    return render(request, "nickname.html", {"form": form})


class NicknameForm(forms.ModelForm):
    class Meta:
        model = Workspace
        fields = ["nickname"]
        widgets = {"nickname": forms.TextInput(attrs={"autocomplete": "nickname"})}


@login_not_required
@never_cache
@sensitive_post_parameters("password1", "password2")
def register(request):
    if request.user.is_authenticated:
        return redirect("/")
    legacy = request.session.get("workspace")
    can_import = (legacy and Upload.objects.filter(owner=legacy).exists()
                  and not Workspace.objects.filter(key=legacy).exists())
    form = RegistrationForm(request.POST if request.method == "POST" else None)
    if form.is_valid():
        key = legacy if can_import and request.POST.get("import_scans") else secrets.token_hex(16)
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
    return render(request, "account.html", {"form": form, "registering": True,
                                            "can_import": can_import})
