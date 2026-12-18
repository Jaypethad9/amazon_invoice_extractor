from django.urls import path
from invoices import views

urlpatterns = [
    path("", views.home),
    path("excel/", views.excel),
    path("pdf/<int:pk>/", views.pdf),
]
