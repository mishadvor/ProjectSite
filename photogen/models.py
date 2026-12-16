from django.db import models
from django.conf import settings
from django.core.cache import cache
from django.db.models.signals import post_save, post_delete
from django.dispatch import receiver
from io import BytesIO
from PIL import Image as PilImage
from django.core.files.base import ContentFile


class ImageAsset(models.Model):
    """Изображение в библиотеке референсов."""

    CATEGORY_CHOICES = [
        ("model", "Модель"),
        ("skirt", "Юбка"),
        ("top", "Топ"),
        ("bag", "Сумка"),
        ("shoes", "Обувь"),
        ("master", "Мастер модель"),
        ("location", "Локация"),
        ("location_model", "Модель в локации"),
        ("man", "Мужчина"),
        ("pose_ref", "Референс позы"),
    ]
    MAX_SIZE = (1500, 1500)

    category = models.CharField("Категория", max_length=20, choices=CATEGORY_CHOICES)
    image = models.ImageField("Изображение", upload_to="assets/%Y/%m/")
    uploaded_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.CASCADE,
        related_name="photogen_assets",
        verbose_name="Загрузил",
    )
    created_at = models.DateTimeField("Загружено", auto_now_add=True)

    class Meta:
        verbose_name = "Референс"
        verbose_name_plural = "Референсы"
        ordering = ["-created_at"]

    def __str__(self):
        return f"{self.get_category_display()} — {self.image.name}"

    def save(self, *args, **kwargs):
        if self.pk is None and self.image:
            try:
                img = PilImage.open(self.image)
                if img.width > self.MAX_SIZE[0] or img.height > self.MAX_SIZE[1]:
                    img.thumbnail(self.MAX_SIZE, PilImage.LANCZOS)
                    output = BytesIO()
                    fmt = (
                        img.format if img.format in ("JPEG", "PNG", "WEBP") else "JPEG"
                    )
                    img.save(output, format=fmt, quality=88, optimize=True)
                    output.seek(0)
                    self.image.save(
                        self.image.name, ContentFile(output.read()), save=False
                    )
            except Exception:
                pass
        super().save(*args, **kwargs)


class GenerationTask(models.Model):
    """Одна задача генерации."""

    MODE_CHOICES = [
        ("outfit", "Сборка образа"),
        ("poses", "Генерация поз"),
        ("pose", "Мастер-модель + локация"),
        ("person", "Модель в локации + человек"),
    ]

    STATUS_CHOICES = [
        ("pending", "Ожидает"),
        ("running", "Выполняется"),
        ("done", "Готово"),
        ("failed", "Ошибка"),
    ]

    user = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.CASCADE,
        related_name="photogen_tasks",
        verbose_name="Пользователь",
    )
    mode = models.CharField("Режим", max_length=10, choices=MODE_CHOICES)
    model_name = models.CharField("Модель AI", max_length=50)
    size = models.CharField("Разрешение", max_length=16, default="2K")
    poses = models.JSONField("Выбранные позы", default=list, blank=True)
    selected_assets = models.JSONField("Выбранные референсы", default=dict, blank=True)
    status = models.CharField(
        "Статус", max_length=10, choices=STATUS_CHOICES, default="pending"
    )

    error_message = models.TextField("Ошибка", blank=True)
    cost_rub = models.DecimalField(
        "Стоимость, ₽", max_digits=6, decimal_places=2, default=0
    )
    created_at = models.DateTimeField("Создано", auto_now_add=True)
    finished_at = models.DateTimeField("Завершено", null=True, blank=True)

    assets = models.ManyToManyField(
        ImageAsset,
        blank=True,
        related_name="tasks",
        verbose_name="Использованные референсы",
    )

    class Meta:
        verbose_name = "Задача генерации"
        verbose_name_plural = "Задачи генерации"
        ordering = ["-created_at"]

    def __str__(self):
        return f"#{self.pk} {self.get_mode_display()} — {self.get_status_display()}"


class GenerationResult(models.Model):
    """Одно сгенерированное изображение внутри задачи."""

    task = models.ForeignKey(
        GenerationTask,
        on_delete=models.CASCADE,
        related_name="results",
        verbose_name="Задача",
    )
    image = models.ImageField("Изображение", upload_to="results/%Y/%m/")
    pose = models.CharField("Поза", max_length=20, blank=True)
    created_at = models.DateTimeField("Создано", auto_now_add=True)
    order = models.PositiveSmallIntegerField("Порядок", default=0)

    class Meta:
        verbose_name = "Результат"
        verbose_name_plural = "Результаты"
        ordering = ["order", "id"]

    def __str__(self):
        return f"Результат #{self.pk} задачи #{self.task_id}"

    def pose_display(self):
        """Человекочитаемое название позы из PromptPreset."""
        if not self.pose:
            return "—"
        obj = PromptPreset.objects.filter(kind="pose", code=self.pose).first()
        return obj.title if obj else self.pose


class PromptPreset(models.Model):
    """Редактируемый промт: текст позы, обёртка Muse, промт Flux и т.п."""

    KIND_CHOICES = [
        ("outfit", "Сборка образа"),
        ("poses", "Поза для генерации поз"),
        ("pose_wrapper", "Обёртка промта"),
        ("pose", "Поза"),
        ("location", "Локация"),
        ("person_wrapper", "Обёртка: модель + человек"),
    ]

    kind = models.CharField("Тип", max_length=20, choices=KIND_CHOICES)
    code = models.SlugField("Код", max_length=50)
    title = models.CharField("Название", max_length=150)
    template = models.TextField(
        "Текст промта",
        help_text="Для kind=pose_wrapper доступен плейсхолдер {pose}",
    )
    location_tag = models.CharField(
        "Тег локации",
        max_length=50,
        blank=True,
        null=True,
        help_text="Для поз: к какой локации относится (например, airport, cafe, studio). Оставьте пустым для универсальных поз.",
    )
    order = models.PositiveSmallIntegerField("Порядок", default=0)
    is_active = models.BooleanField("Активен", default=True)
    created_at = models.DateTimeField("Создано", auto_now_add=True)
    updated_at = models.DateTimeField("Обновлено", auto_now=True)

    class Meta:
        verbose_name = "Промт"
        verbose_name_plural = "Промты"
        ordering = ["kind", "order", "title"]
        unique_together = [("kind", "code")]
        indexes = [models.Index(fields=["kind", "is_active"])]

    def __str__(self):
        return f"[{self.get_kind_display()}] {self.title}"


@receiver([post_save, post_delete], sender=PromptPreset)
def _clear_prompt_cache(sender, instance, **kwargs):
    cache.delete(f"photogen_prompt_{instance.kind}_{instance.code}")
