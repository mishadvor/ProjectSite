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
    path(
        "wb/pricer/",
        views.wb_pricer_home_view,
        name="wb_pricer_home",
    ),
    path(
        "wb/pricer/sync/",
        views.wb_pricer_sync_view,
        name="wb_pricer_sync",
    ),
    path(
        "wb/pricer/check/",
        views.wb_pricer_check_view,
        name="wb_pricer_check",
    ),
    path(
        "wb/prices/",
        views.wb_price_references_view,
        name="wb_price_references",
    ),
    path(
        "wb/prices/<int:pk>/edit/",
        views.wb_price_reference_edit_view,
        name="wb_price_reference_edit",
    ),
    path(
        "wb/prices/<int:pk>/delete/",
        views.wb_price_reference_delete_view,
        name="wb_price_reference_delete",
    ),
]
