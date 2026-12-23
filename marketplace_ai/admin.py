from django.contrib import admin
from .models import (
    UserMarketplaceSettings,
    WBSalesSnapshot,
    WBOrdersSnapshot,
    WBFunnelSnapshot,
    WBPriceReference,
)


@admin.register(UserMarketplaceSettings)
class UserMarketplaceSettingsAdmin(admin.ModelAdmin):
    list_display = ("user", "wb_sandbox")
    search_fields = ("user__username",)


@admin.register(WBPriceReference)
class WBPriceReferenceAdmin(admin.ModelAdmin):
    list_display = ("user", "nm_id", "target_price", "target_discount", "updated_at")
    list_filter = ("user",)
    search_fields = ("nm_id", "user__username")


@admin.register(WBSalesSnapshot)
class WBSalesSnapshotAdmin(admin.ModelAdmin):
    list_display = ("user", "sale_date", "nm_id", "supplier_article", "revenue")
    list_filter = ("user", "sale_date")
    search_fields = ("nm_id", "supplier_article")


@admin.register(WBOrdersSnapshot)
class WBOrdersSnapshotAdmin(admin.ModelAdmin):
    list_display = ("user", "order_date", "nm_id", "orders_count", "canceled_count")
    list_filter = ("user", "order_date")


@admin.register(WBFunnelSnapshot)
class WBFunnelSnapshotAdmin(admin.ModelAdmin):
    list_display = ("user", "report_date", "nm_id", "order_count", "buyout_count")
    list_filter = ("user", "report_date")


# Register your models here.
