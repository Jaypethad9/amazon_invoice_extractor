from django.urls import path
from invoices import views

urlpatterns = [
    path("", views.home),
    path("invoice/<int:pk>/edit/", views.edit_invoice, name="edit_invoice"),
    path("reset/", views.reset_scans),
    path("invoice/<int:pk>/delete/", views.delete_scan, name="delete_invoice"),
    path("upload/<int:pk>/delete/", views.delete_scan, {"whole_file": True}, name="delete_upload"),
    path("excel/", views.excel),
    path("pdf/<int:pk>/", views.pdf),
    path("invoice/<int:pk>/preview/", views.preview, name="invoice_preview"),
]
