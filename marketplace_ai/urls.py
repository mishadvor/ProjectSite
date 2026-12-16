from django.urls import path
from . import views

app_name = "marketplace_ai"

urlpatterns = [
    path("wb/", views.wb_analysis_view, name="wb_analysis"),
    path("wb/new/", views.wb_new_analysis_view, name="wb_new_analysis"),
    path("settings/", views.marketplace_settings_view, name="settings"),
    path("wb/trends/", views.wb_trends_view, name="wb_trends"),
    path("wb/orders/trends/", views.wb_orders_trends_view, name="wb_orders_trends"),
    path("wb/funnel/trends/", views.wb_funnel_trends_view, name="wb_funnel_trends"),
    path("wb/delete/", views.wb_delete_data_view, name="wb_delete_data"),
]
