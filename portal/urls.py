from django.urls import path
from django.contrib.auth.views import LoginView, LogoutView
from invoices import views, accounts, google_login

urlpatterns = [
    path("google/sign-in/", google_login.sign_in, name="google_sign_in"),
    path("connect-google/", google_login.connect, name="connect_google"),
    path("login/", LoginView.as_view(template_name="account.html", redirect_authenticated_user=True), name="login"),
    path("register/", accounts.register, name="register"),
    path("logout/", LogoutView.as_view(), name="logout"),
    path("", views.home),
    path("invoice/<int:pk>/edit/", views.edit_invoice, name="edit_invoice"),
    path("reset/", views.reset_scans),
    path("invoice/<int:pk>/delete/", views.delete_scan, name="delete_invoice"),
    path("upload/<int:pk>/delete/", views.delete_scan, {"whole_file": True}, name="delete_upload"),
    path("excel/", views.excel),
    path("pdf/<int:pk>/", views.pdf),
    path("invoice/<int:pk>/preview/", views.preview, name="invoice_preview"),
]
