from django.db import models
from django.contrib.auth.models import User


class UserMarketplaceSettings(models.Model):
    user = models.OneToOneField(
        User, on_delete=models.CASCADE, related_name="marketplace_settings"
    )
    wb_api_token = models.CharField(
        "API-токен Wildberries (чтение)",
        max_length=500,
        blank=True,
    )
    wb_prices_read_token = models.CharField(
        "API-токен WB для чтения цен (боевой)",
        max_length=500,
        blank=True,
        help_text="Токен с категорией «Цены и скидки», уровень «Только чтение»",
    )

    wb_write_token = models.CharField(
        "API-токен WB для записи (цены)",
        max_length=500,
        blank=True,
        help_text="Токен с категорией «Цены и скидки» и правом записи",
    )
    wb_sandbox_token = models.CharField(
        "Тестовый токен песочницы WB",
        max_length=500,
        blank=True,
        help_text="Создаётся в ЛК WB → Интеграции по API → Тестовый токен",
    )
    wb_sandbox = models.BooleanField(
        "Режим песочницы WB",
        default=True,
        help_text="Включи для тестирования на тестовом контуре WB",
    )

    aitunnel_api_key = models.CharField("Ключ AITUNNEL", max_length=500, blank=True)

    def __str__(self):
        return f"Настройки {self.user.username}"


class WBSalesSnapshot(models.Model):
    """Одна запись = один артикул за один день."""

    user = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        related_name="wb_snapshots",
        verbose_name="Пользователь",
    )
    sale_date = models.DateField("Дата продажи")
    nm_id = models.BigIntegerField("Артикул WB", null=True, blank=True)
    supplier_article = models.CharField("Название артикула", max_length=500, blank=True)

    revenue = models.DecimalField("Выручка", max_digits=14, decimal_places=2, default=0)
    returns = models.DecimalField(
        "Возвраты", max_digits=14, decimal_places=2, default=0
    )
    sales_count = models.PositiveIntegerField("Продаж, шт.", default=0)
    returns_count = models.PositiveIntegerField("Возвратов, шт.", default=0)

    created_at = models.DateTimeField("Когда сохранено", auto_now_add=True)

    class Meta:
        verbose_name = "Снимок продаж"
        verbose_name_plural = "Снимки продаж"
        indexes = [
            models.Index(fields=["user", "sale_date"]),
            models.Index(fields=["user", "nm_id", "sale_date"]),
        ]
        constraints = [
            models.UniqueConstraint(
                fields=["user", "nm_id", "sale_date"],
                name="unique_user_nm_date",
            ),
        ]

    def __str__(self):
        return f"{self.supplier_article or self.nm_id} — {self.sale_date}"


class WBOrdersSnapshot(models.Model):
    """Одна запись = один артикул за один день (заказы)."""

    user = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        related_name="wb_orders_snapshots",
        verbose_name="Пользователь",
    )
    order_date = models.DateField("Дата заказа")
    nm_id = models.BigIntegerField("Артикул WB", null=True, blank=True)
    supplier_article = models.CharField("Название артикула", max_length=500, blank=True)

    orders_count = models.PositiveIntegerField("Заказов, шт.", default=0)
    canceled_count = models.PositiveIntegerField("Отмен, шт.", default=0)
    total_price = models.DecimalField(
        "Сумма заказов", max_digits=14, decimal_places=2, default=0
    )

    created_at = models.DateTimeField("Когда сохранено", auto_now_add=True)
    updated_at = models.DateTimeField("Когда обновлено", auto_now=True)

    class Meta:
        verbose_name = "Снимок заказов"
        verbose_name_plural = "Снимки заказов"
        ordering = ["order_date"]
        indexes = [
            models.Index(fields=["user", "order_date"]),
            models.Index(fields=["user", "nm_id", "order_date"]),
        ]
        constraints = [
            models.UniqueConstraint(
                fields=["user", "nm_id", "order_date"],
                name="unique_user_order_nm_date",
            ),
        ]

    def __str__(self):
        return f"{self.supplier_article or self.nm_id} — {self.order_date}"


class WBFunnelSnapshot(models.Model):
    """Одна запись = один артикул за один день (воронка продаж)."""

    user = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        related_name="wb_funnel_snapshots",
        verbose_name="Пользователь",
    )
    report_date = models.DateField("Дата отчёта")
    nm_id = models.BigIntegerField("Артикул WB", null=True, blank=True)
    supplier_article = models.CharField("Название артикула", max_length=500, blank=True)
    brand_name = models.CharField("Бренд", max_length=200, blank=True)
    subject_name = models.CharField("Предмет", max_length=200, blank=True)

    open_count = models.PositiveIntegerField("Переходов в карточку", default=0)
    cart_count = models.PositiveIntegerField("Добавлений в корзину", default=0)
    order_count = models.PositiveIntegerField("Заказов, шт.", default=0)
    order_sum = models.DecimalField(
        "Сумма заказов", max_digits=14, decimal_places=2, default=0
    )
    buyout_count = models.PositiveIntegerField("Выкупов, шт.", default=0)
    buyout_sum = models.DecimalField(
        "Сумма выкупов", max_digits=14, decimal_places=2, default=0
    )
    cancel_count = models.PositiveIntegerField("Отмен, шт.", default=0)
    cancel_sum = models.DecimalField(
        "Сумма отмен", max_digits=14, decimal_places=2, default=0
    )
    add_to_wishlist = models.PositiveIntegerField("В отложенные", default=0)
    avg_price = models.DecimalField(
        "Средняя цена", max_digits=14, decimal_places=2, default=0
    )
    share_order_percent = models.DecimalField(
        "Доля в выручке продавца, %", max_digits=6, decimal_places=2, default=0
    )

    # Остатки (из блока product.stocks)
    stocks_wb = models.IntegerField("Остатки на складах WB", default=0)
    stocks_mp = models.IntegerField("Остатки на складах продавца", default=0)
    stocks_balance_sum = models.DecimalField(
        "Сумма остатков", max_digits=14, decimal_places=2, default=0
    )
    add_to_cart_percent = models.DecimalField(
        "Конверсия в корзину, %", max_digits=6, decimal_places=2, default=0
    )

    cart_to_order_percent = models.DecimalField(
        "Конверсия в заказ, %", max_digits=6, decimal_places=2, default=0
    )
    buyout_percent = models.DecimalField(
        "Процент выкупа, %", max_digits=6, decimal_places=2, default=0
    )

    created_at = models.DateTimeField("Когда сохранено", auto_now_add=True)
    updated_at = models.DateTimeField("Когда обновлено", auto_now=True)

    class Meta:
        verbose_name = "Снимок воронки"
        verbose_name_plural = "Снимки воронки"
        ordering = ["report_date"]
        indexes = [
            models.Index(fields=["user", "report_date"]),
            models.Index(fields=["user", "nm_id", "report_date"]),
        ]
        constraints = [
            models.UniqueConstraint(
                fields=["user", "nm_id", "report_date"],
                name="unique_user_funnel_nm_date",
            ),
        ]

    def __str__(self):
        return f"{self.supplier_article or self.nm_id} — {self.report_date}"


class WBPriceReference(models.Model):
    """Эталонная цена и скидка товара (устанавливается вручную)."""

    user = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        related_name="wb_price_references",
        verbose_name="Пользователь",
    )
    nm_id = models.BigIntegerField("Артикул WB")
    target_price = models.DecimalField(
        "Целевая цена продавца после скидки (discountedPrice)",
        max_digits=12,
        decimal_places=2,
        help_text="Цена, которую вы устанавливаете в кабинете WB. СПП не учитывается",
    )
    target_discount = models.PositiveSmallIntegerField(
        "Целевая скидка, %",
        null=True,
        blank=True,
        help_text="Необязательно. Если указано, сравнивается и скидка",
    )

    created_at = models.DateTimeField("Когда создано", auto_now_add=True)
    updated_at = models.DateTimeField("Когда обновлено", auto_now=True)

    class Meta:
        verbose_name = "Эталонная цена WB"
        verbose_name_plural = "Эталонные цены WB"
        constraints = [
            models.UniqueConstraint(
                fields=["user", "nm_id"],
                name="unique_user_price_reference_nm",
            ),
        ]
        indexes = [
            models.Index(fields=["user", "nm_id"]),
        ]

    def __str__(self):
        return f"{self.nm_id} → {self.target_price}"


class WBPriceCheckResult(models.Model):
    """Результат одной проверки цен (сохраняется для отображения на сайте)."""

    user = models.ForeignKey(
        User, on_delete=models.CASCADE, related_name="wb_price_checks"
    )
    checked_at = models.DateTimeField("Когда проверено", auto_now_add=True)
    total = models.IntegerField("Всего эталонов", default=0)
    matched = models.IntegerField("Совпадает", default=0)
    mismatched = models.IntegerField("Расхождений", default=0)
    not_found = models.IntegerField("Не найдено", default=0)
    details = models.TextField("Детали", blank=True)  # текстовый вывод

    class Meta:
        ordering = ["-checked_at"]
