from django.urls import path
from django.contrib.auth.views import LogoutView
from invoices import views, accounts, google_login, demo

urlpatterns = [
    path("demo/", demo.dashboard, name="demo"),
    path("demo/preview/<int:index>/", demo.preview, name="demo_preview"),
    path("demo/excel/", demo.excel, name="demo_excel"),
    path("samples/<slug:sample>/", demo.sample_pdf, name="sample_pdf"),
    path("google/sign-in/", google_login.sign_in, name="google_sign_in"),
    path("connect-google/", google_login.connect, name="connect_google"),
    path("login/", accounts.SignInView.as_view(), name="login"),
    path("nickname/", accounts.edit_nickname, name="edit_nickname"),
    path("register/", accounts.register, name="register"),
    path("logout/", LogoutView.as_view(), name="logout"),
    path("", views.home),
    path("invoice/<int:pk>/edit/", views.edit_invoice, name="edit_invoice"),
    path("reset/", views.reset_scans),
    path("invoice/<int:pk>/delete/", views.delete_scan, name="delete_invoice"),
    path("upload/<int:pk>/delete/", views.delete_scan, {"whole_file": True}, name="delete_upload"),
    path("bulk/", views.bulk),
    path("upload/<int:pk>/compare/", views.compare, name="compare"),
    path("excel/", views.excel),
    path("pdf/<int:pk>/", views.pdf),
    path("invoice/<int:pk>/preview/", views.preview, name="invoice_preview"),
]
