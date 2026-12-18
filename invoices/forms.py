from typing import ClassVar

from django import forms
from django.contrib.auth.forms import AuthenticationForm, UserCreationForm

from .models import Workspace


def amount(label):
    return forms.DecimalField(label=label, max_digits=15, decimal_places=2, min_value=0)


class InvoiceForm(forms.Form):
    number = forms.CharField(label="Invoice number", max_length=60)
    date = forms.DateField(label="Order date (DD.MM.YYYY)", input_formats=["%d.%m.%Y"])
    issued = forms.DateField(
        label="Invoice issued (DD.MM.YYYY)", input_formats=["%d.%m.%Y"], required=False
    )
    order = forms.CharField(label="Order ID", required=False, max_length=60)
    seller = forms.CharField(label="Seller name", required=False, max_length=500)
    gst = forms.CharField(label="Seller's GST", required=False, max_length=15)
    buyer = forms.CharField(label="Buyer's GST", required=False, max_length=15)
    rates = forms.CharField(label="Tax rates", required=False, max_length=500)
    billing = forms.CharField(
        label="Billing address",
        widget=forms.Textarea(attrs={"rows": 4}),
        required=False,
        max_length=10000,
    )
    description = forms.CharField(
        label="First product",
        widget=forms.Textarea(attrs={"rows": 4}),
        required=False,
        max_length=10000,
    )
    net = amount("Net amount (₹)")
    IGST = amount("IGST amount (₹)")
    CGST = amount("CGST amount (₹)")
    SGST = amount("SGST amount (₹)")

    def invoice_data(self):
        data = self.cleaned_data.copy()
        data["month"] = data["date"].strftime("%B")
        for key in ("date", "issued"):
            data[key] = data[key].strftime("%d.%m.%Y") if data[key] else ""
        for key in ("gst", "buyer"):
            data[key] = data[key].upper()
        data["tax"] = data["IGST"] + data["CGST"] + data["SGST"]
        data["total"] = data["net"] + data["tax"]
        for key in ("net", "IGST", "CGST", "SGST", "tax", "total"):
            data[key] = format(data[key], ".2f")
        return data


def nickname_field():
    return forms.CharField(
        required=False,
        max_length=32,
        widget=forms.TextInput(attrs={"autocomplete": "nickname", "form": "credentials"}),
    )


class AccountFormMixin:
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # Avoid scrolling past the sign-in options on short screens.
        self.fields["username"].widget.attrs.pop("autofocus", None)


class RegistrationForm(AccountFormMixin, UserCreationForm):
    nickname = nickname_field()


class SignInForm(AccountFormMixin, AuthenticationForm):
    nickname = nickname_field()


class NicknameForm(forms.ModelForm):
    class Meta:
        model = Workspace
        fields = ("nickname",)
        widgets: ClassVar = {"nickname": forms.TextInput(attrs={"autocomplete": "nickname"})}
