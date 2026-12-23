"""
Логика генерации изображений через AITUNNEL.
"""

import base64
import random
from datetime import datetime

from django.core.cache import cache
from django.core.files.base import ContentFile
from django.utils import timezone

from config import client
from .models import ImageAsset, GenerationTask, GenerationResult, PromptPreset

CACHE_TTL = 300  # 5 минут

PROMPT_OUTFIT = (
    "Image 1 is the model. Keep her face, hairstyle, and body shape unchanged. "
    "Dress her in the skirt from Image 2, the top from Image 3, "
    "the bag from Image 4, and the shoes from Image 5. "
    "Keep the exact design, color, and material of each item from its source image. "
    "Use the background and lighting from Image 1."
)

# Дефолтная обертка (если в базе ничего не найдено)
PROMPT_POSE = """Use @Image1 as the sole reference for the woman’s appearance, the skirt, and her entire look. Do not alter the color, texture, size, length, or details of the skirt. The skirt is the key element and must be reproduced as accurately as possible from @Image1.
Use @Image2 as the reference for the STYLING of the location.
KEEP THE FOLLOWING ABSOLUTELY UNCHANGED from @Image1:
- Face, hairstyle, makeup, and jewelry.
- Clothing: the skirt, top, footwear, and bag—exactly as they appear in @Image1.
Create a FULL-LENGTH photograph of this woman:
{pose}
The face and clothing must match @Image1; the style of the location must match @Image2.
"""


def _get_prompt(kind: str, code: str | None, default: str = "") -> str:
    """Возвращает текст промта из БД с кэшем. Если нет — default."""
    key = f"photogen_prompt_{kind}_{code or ''}"
    text = cache.get(key)
    if text is None:
        qs = PromptPreset.objects.filter(kind=kind, is_active=True)
        if code is not None:
            qs = qs.filter(code=code)
        obj = qs.first()
        text = obj.template if obj else default
        cache.set(key, text, CACHE_TTL)
    return text


# ============================================================
# Вспомогательные функции
# ============================================================


import io


def _detect_image_ext(data: bytes):
    """Смотрит на первые байты файла и говорит, что это за картинка."""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png", "image/png"
    if data[:3] == b"\xff\xd8\xff":
        return ".jpg", "image/jpeg"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp", "image/webp"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return ".gif", "image/gif"
    return ".png", "image/png"  # если не поняли — пусть будет png


def _pick_asset(category: str, selected: dict = None):
    """Возвращает случайный файл либо конкретный (по id из selected)."""
    selected = selected or {}
    ids = selected.get(category) or []

    if ids:
        assets = list(ImageAsset.objects.filter(id__in=ids))
    else:
        assets = list(ImageAsset.objects.filter(category=category))

    if not assets:
        raise FileNotFoundError(
            f"В библиотеке нет изображений для категории «{category}». "
            f"Загрузите хотя бы одно фото на странице генератора."
        )
    if ids:
        # Если пользователь выбрал конкретные — берём ПЕРВОЕ из выбранных
        asset = assets[0]
    else:
        # Если не выбрал — берём случайное из категории
        asset = random.choice(assets)

    # ▼▼▼ ЧИТАЕМ ФАЙЛ В ПАМЯТЬ И СОЗДАЕМ НОВЫЙ ОБЪЕКТ С НУЖНЫМ ИМЕНЕМ ▼▼▼
    with open(asset.image.path, "rb") as f:
        file_data = f.read()

    # ▼▼▼ НОВОЕ: определяем реальный формат файла ▼▼▼
    ext, mime = _detect_image_ext(file_data)

    file_obj = io.BytesIO(file_data)
    file_obj.name = f"{asset.id}{ext}"  # <-- теперь .png или .webp или .jpg
    file_obj.content_type = mime  # <-- на всякий случай, чтобы ИИ точно знал

    return file_obj, asset


def _save_one_result(task, order_idx: int, pose_key: str, item):
    """Сохраняет один GenerationResult сразу — чтобы UI видел прогресс."""
    if getattr(item, "b64_json", None):
        image_data = base64.b64decode(item.b64_json)
    elif getattr(item, "url", None):
        import requests

        resp = requests.get(item.url, timeout=60)
        resp.raise_for_status()
        image_data = resp.content
    else:
        return  # битый результат

    # ▼▼▼ НОВОЕ: определяем реальный формат по содержимому ▼▼▼
    ext, mime = _detect_image_ext(image_data)

    filename = f"result_{task.id}_{order_idx+1}_{datetime.now():%Y%m%d_%H%M%S}{ext}"
    result = GenerationResult(task=task, order=order_idx, pose=pose_key)
    result.image.save(filename, ContentFile(image_data), save=True)


def _save_results(task, results):
    """Сохраняет ВСЕ результаты в GenerationResult (для режима Outfit)."""
    if not results:
        raise ValueError("Модель вернула пустой результат")

    for idx, entry in enumerate(results):
        if isinstance(entry, tuple) and len(entry) == 2:
            pose_key, item = entry
        else:
            pose_key, item = "", entry

        if getattr(item, "b64_json", None):
            image_data = base64.b64decode(item.b64_json)
        elif getattr(item, "url", None):
            import requests

            resp = requests.get(item.url, timeout=60)
            resp.raise_for_status()
            image_data = resp.content
        else:
            continue

        # ▼▼▼ НОВОЕ: определяем реальный формат по содержимому ▼▼▼
        ext, mime = _detect_image_ext(image_data)

        filename = f"result_{task.id}_{idx+1}_{datetime.now():%Y%m%d_%H%M%S}{ext}"
        result = GenerationResult(task=task, order=idx, pose=pose_key)
        result.image.save(filename, ContentFile(image_data), save=True)


# ============================================================
# ============================================================
# Генерация: два режима
# ============================================================

# Маппинг: имя модели в AITUNNEL → код промта в PromptPreset
OUTFIT_PROMPT_CODES = {
    "flux-3-image": "flux",
    "gemini-3.1-flash-image": "gemini",
    "gpt-image-2": "gpt",
    "muse-image": "muse",
}


def generate_outfit(task: GenerationTask):
    # Ранний выход для отключённых моделей — до открытия файлов
    if task.model_name == "qwen-image-2.1-pro":
        raise ValueError(
            "Qwen Image 2.1 Pro временно отключён в режиме «Сборка образа»: "
            "модель не поддерживает 5 reference-изображений. "
            "Выберите Flux, Gemini или GPT Image."
        )

    files = []
    used_assets = []
    try:
        for cat in ["model", "skirt", "top", "bag", "shoes"]:
            f, asset = _pick_asset(cat, task.selected_assets)
            files.append(f)
            used_assets.append(asset)

        # ▼▼▼ ВЫБОР ПРОМТА ПО МОДЕЛИ ▼▼▼
        prompt_code = OUTFIT_PROMPT_CODES.get(task.model_name)
        if prompt_code:
            prompt = _get_prompt("outfit", prompt_code, default=PROMPT_OUTFIT)
        else:
            prompt = _get_prompt("outfit", "outfit", default=PROMPT_OUTFIT)
        # ▲▲▲ КОНЕЦ ▲▲▲

        if task.model_name == "flux-3-image":
            response = client.images.edit(
                model="flux-3-image",
                image=files,
                prompt=prompt,
                extra_body={
                    "resolution": "1K",
                    "aspect_ratio": "1:1",
                    "safety_tolerance": 4,
                },
            )
            cost = 3.69

        elif task.model_name == "gemini-3.1-flash-image":
            response = client.images.edit(
                model="gemini-3.1-flash-image",
                image=files,
                prompt=prompt,
                size="1024x1024",
            )
            cost = 18.38

        elif task.model_name == "gpt-image-2":
            response = client.images.edit(
                model="gpt-image-2",
                image=files,
                prompt=prompt,
                size="1024x1024",
            )
            cost = 22.11

        elif task.model_name == "muse-image":
            response = client.images.edit(
                model="muse-image",
                image=files,
                prompt=prompt,
                size="1024x1024",
                extra_body={"sequential_image_generation": "disabled"},
            )
            cost = 1.8

        else:
            raise ValueError(
                f"Неизвестная модель для сборки образа: '{task.model_name}'. "
                f"Проверьте, что она правильно передается из формы."
            )

        task.assets.set(used_assets)
        return response.data, cost

    finally:
        for f in files:
            f.close()


def generate_pose(task: GenerationTask, poses_selected):
    """Режим «Мастер-модель + локация».
    Поддерживает работу с несколькими локациями и генерацию фона без локации.
    """
    master_file, master_asset = _pick_asset("master", task.selected_assets)

    # Получаем все ID локаций, которые пользователь отметил галочками
    location_ids = task.selected_assets.get("location") or []

    # Формируем список локаций для обработки
    locations_to_process = []

    if location_ids:
        # Если выбраны галочки — берем ВСЕ выбранные локации
        for loc_id in location_ids:
            f, asset = _pick_asset("location", {"location": [loc_id]})
            locations_to_process.append((f, asset))
    else:
        # Если галочек нет — добавляем "пустую" локацию (None)
        locations_to_process.append((None, None))

    total_cost = 0
    order_idx = 0
    used_assets = [master_asset]  # Сюда будем собирать все использованные фото

    try:
        # Проходимся по каждой выбранной локации
        for location_file, location_asset in locations_to_process:

            # Определяем, какую обертку использовать (с локацией или без)
            if location_file:
                wrapper_code = "main"
                used_assets.append(location_asset)
            else:
                wrapper_code = "main_no_location"

            wrapper = _get_prompt("pose_wrapper", wrapper_code, default=PROMPT_POSE)

            # Для каждой локации проходимся по всем выбранным позам
            for pose_key in poses_selected:
                pose_text = _get_prompt("pose", pose_key)
                if not pose_text:
                    continue
                prompt = wrapper.format(pose=pose_text)

                # ▼ Сброс указателей ДО отправки — следующая итерация
                #   (или повторный вызов SDK) гарантированно прочитает файл с нуля
                master_file.seek(0)
                if location_file:
                    location_file.seek(0)

                # Формируем список картинок для отправки
                images_to_send = [master_file]
                if location_file:
                    images_to_send.append(location_file)

                # ВЫБОР МОДЕЛИ (Muse, Gemini, Qwen и т.д.)
                if task.model_name == "muse-image":
                    response = client.images.edit(
                        model="muse-image",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                        extra_body={"sequential_image_generation": "disabled"},
                    )
                    cost_for_one = 1.8

                elif task.model_name == "gemini-3.1-flash-image":
                    response = client.images.edit(
                        model="gemini-3.1-flash-image",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 18.38

                elif task.model_name == "qwen-image-2.1-turbo":
                    response = client.images.edit(
                        model="qwen-image-2.1-turbo",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 3.31

                elif task.model_name == "qwen-image-2.1-pro":
                    response = client.images.edit(
                        model="qwen-image-2.1-pro",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 8.28

                elif task.model_name == "gpt-image-2.5-sunburst":
                    response = client.images.edit(
                        model="gpt-image-2.5-sunburst",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 7.67

                elif task.model_name == "gpt-image-2":
                    response = client.images.edit(
                        model="gpt-image-2",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 22.11

                else:
                    response = client.images.edit(
                        model="muse-image",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                        extra_body={"sequential_image_generation": "disabled"},
                    )
                    cost_for_one = 1.8

                # Сохраняем результаты
                for item in response.data:
                    _save_one_result(task, order_idx, pose_key, item)
                    order_idx += 1

                total_cost += cost_for_one

        # Сохраняем все использованные ассеты в историю
        task.assets.set(used_assets)
        return total_cost

    finally:
        # Закрываем файлы
        master_file.close()
        for loc_file, _ in locations_to_process:
            if loc_file:
                loc_file.close()


def generate_person(task: GenerationTask):
    """
    Режим «Модель в локации + человек».
    Берёт ОДНО фото женщины в локации (location_model) + ОДНО фото второго человека (man).
    Добавляет второго человека рядом, всё остальное не меняет.
    """
    woman_file, woman_asset = _pick_asset("location_model", task.selected_assets)
    man_file, man_asset = _pick_asset("man", task.selected_assets)

    prompt = _get_prompt(
        "person_wrapper",
        "main",
        default=(
            "Image 1: the main woman (keep her face, hairstyle, makeup, body shape, "
            "ALL clothing items, AND her pose EXACTLY as in Image 1). "
            "Keep the background and lighting from Image 1 — she is already in the location.\n\n"
            "Image 2: the second person. Add them NEXT TO the woman, in the same scene. "
            "Keep their face, hairstyle, and clothing EXACTLY as in Image 2. "
            "Do NOT copy the background from Image 2.\n\n"
            "Compose the scene so the woman and the second person look like they are "
            "interacting naturally in the same space. Ensure the lighting on both people "
            "matches the background. Maintain consistent shadows and perspective.\n\n"
            "Output: A photorealistic full-body photograph of the woman (from Image 1) "
            "and the second person (from Image 2) together in the location."
        ),
    )

    woman_file.seek(0)
    man_file.seek(0)
    images_to_send = [woman_file, man_file]

    if task.model_name == "muse-image":
        response = client.images.edit(
            model="muse-image",
            image=images_to_send,
            prompt=prompt,
            size="1024x1024",
            extra_body={"sequential_image_generation": "disabled"},
        )
        cost = 1.8
    elif task.model_name == "flux-3-image":
        response = client.images.edit(
            model="flux-3-image",
            image=images_to_send,
            prompt=prompt,
            extra_body={
                "resolution": "1K",
                "aspect_ratio": "1:1",
                "safety_tolerance": 4,
            },
        )
        cost = 3.69
    elif task.model_name == "gemini-3.1-flash-image":
        response = client.images.edit(
            model="gemini-3.1-flash-image",
            image=images_to_send,
            prompt=prompt,
            size="1024x1024",
        )
        cost = 18.38
    elif task.model_name == "gpt-image-2":
        response = client.images.edit(
            model="gpt-image-2",
            image=images_to_send,
            prompt=prompt,
            size="1024x1024",
        )
        cost = 22.11
    elif task.model_name == "qwen-image-2.1-turbo":
        response = client.images.edit(
            model="qwen-image-2.1-turbo",
            image=images_to_send,
            prompt=prompt,
            size="1024x1024",
        )
        cost = 3.31
    elif task.model_name == "qwen-image-2.1-pro":
        response = client.images.edit(
            model="qwen-image-2.1-pro",
            image=images_to_send,
            prompt=prompt,
            size="1024x1024",
        )
        cost = 8.28
    else:
        raise ValueError(
            f"Неизвестная модель для генерации с человеком: '{task.model_name}'"
        )

    order_idx = 0
    for item in response.data:
        _save_one_result(task, order_idx, "", item)
        order_idx += 1

    task.assets.set([woman_asset, man_asset])
    woman_file.close()
    man_file.close()

    return cost


def generate_poses(task: GenerationTask, poses_selected=None):
    """
    Режим «Генерация поз» (по референсам).
    Берёт НЕСКОЛЬКО фото одетой модели + N референсов поз.
    Для каждой пары «модель × референс» генерирует отдельное фото:
    модель повторяет позу с референса.

    Порядок: сначала все референсы для model#1, потом для model#2, и т.д.
    (Вариант А — внешний цикл по моделям, внутренний по референсам.)
    """
    # ▼▼▼ Берём ВСЕ выбранные модели (а не только первую) ▼▼▼
    master_ids = (task.selected_assets or {}).get("master") or []
    if not master_ids:
        raise ValueError("Не выбрано ни одного фото модели")

    master_files = []
    master_assets = []
    for mid in master_ids:
        f, a = _pick_asset("master", {"master": [mid]})
        master_files.append(f)
        master_assets.append(a)
    # ▲▲▲ КОНЕЦ ▲▲▲

    pose_ref_ids = (task.selected_assets or {}).get("pose_ref") or []
    if not pose_ref_ids:
        raise ValueError("Не выбрано ни одного референса позы")

    total_cost = 0
    order_idx = 0
    used_assets = list(master_assets)  # все модели — в историю

    try:
        # ▼▼▼ Вариант А: внешний цикл — модели, внутренний — референсы ▼▼▼
        for master_file, master_asset in zip(master_files, master_assets):
            for ref_id in pose_ref_ids:
                pose_ref_file, pose_ref_asset = _pick_asset(
                    "pose_ref", {"pose_ref": [ref_id]}
                )
                used_assets.append(pose_ref_asset)

                # Короткий, однозначный промт: роли изображений + что менять, что нет
                prompt = (
                    "Image 1: the woman (keep her face, hairstyle, makeup, skin tone, "
                    "body shape, ALL clothing items — exact design, color, material — "
                    "and the background/lighting EXACTLY as they are in Image 1).\n\n"
                    "Image 2: the POSE REFERENCE. Copy ONLY the body position from Image 2: "
                    "arm placement, leg stance, torso angle, head tilt, and overall posture.\n"
                    "Do NOT copy the person, clothing, or background from Image 2.\n\n"
                    "Apply the exact pose from Image 2 to the woman from Image 1. "
                    "She must remain the same person with the same clothing and same background.\n\n"
                    "Output: full-body photorealistic photo, same style and framing as Image 1."
                )

                # Сброс указателей ДО отправки — на каждой паре (важно!)
                master_file.seek(0)
                pose_ref_file.seek(0)
                images_to_send = [master_file, pose_ref_file]

                if task.model_name == "flux-3-image":
                    response = client.images.edit(
                        model="flux-3-image",
                        image=images_to_send,
                        prompt=prompt,
                        extra_body={
                            "resolution": "1K",
                            "aspect_ratio": "1:1",
                            "safety_tolerance": 4,
                        },
                    )
                    cost_for_one = 3.69
                elif task.model_name == "gemini-3.1-flash-image":
                    response = client.images.edit(
                        model="gemini-3.1-flash-image",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 18.38
                elif task.model_name == "gpt-image-2":
                    response = client.images.edit(
                        model="gpt-image-2",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 22.11
                elif task.model_name == "muse-image":
                    response = client.images.edit(
                        model="muse-image",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                        extra_body={"sequential_image_generation": "disabled"},
                    )
                    cost_for_one = 1.8
                elif task.model_name == "qwen-image-2.1-turbo":
                    response = client.images.edit(
                        model="qwen-image-2.1-turbo",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 3.31
                elif task.model_name == "qwen-image-2.1-pro":
                    response = client.images.edit(
                        model="qwen-image-2.1-pro",
                        image=images_to_send,
                        prompt=prompt,
                        size="1024x1024",
                    )
                    cost_for_one = 8.28
                else:
                    raise ValueError(
                        f"Неизвестная модель для генерации поз: '{task.model_name}'"
                    )

                for item in response.data:
                    _save_one_result(task, order_idx, pose_ref_asset.id, item)
                    order_idx += 1

                total_cost += cost_for_one

                pose_ref_file.close()

        task.assets.set(used_assets)
        return total_cost

    finally:
        for f in master_files:
            f.close()


# ============================================================
# Главная точка входа для воркера
# ============================================================


def run_task(task_id: int):
    """Выполняет задачу генерации и обновляет её статус."""
    task = GenerationTask.objects.get(pk=task_id)
    task.status = "running"
    task.save(update_fields=["status"])

    try:
        if task.mode == "outfit":
            results, cost = generate_outfit(task)
            _save_results(task, results)
        elif task.mode == "poses":
            cost = generate_poses(task, task.poses or [])
        elif task.mode == "person":
            cost = generate_person(task)
        else:
            cost = generate_pose(task, task.poses or [])

        task.cost_rub = cost
        task.status = "done"
        task.finished_at = timezone.now()
        task.save()

    except Exception as e:
        task.status = "failed"
        task.error_message = str(e)
        task.finished_at = timezone.now()
        task.save()
