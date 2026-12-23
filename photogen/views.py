import threading

from django.contrib import messages
from django.contrib.admin.views.decorators import staff_member_required
from django.contrib.auth.decorators import login_required
from django.http import JsonResponse
from django.shortcuts import render, redirect, get_object_or_404

from .models import GenerationTask, ImageAsset, GenerationResult, PromptPreset
from .forms import PromptPresetForm
from .tasks import run_task
from .tasks import run_task, OUTFIT_PROMPT_CODES


@login_required
def generator(request):
    """Главная страница: выбор режима, поз, кнопка «Сгенерировать»."""
    if request.method == "POST":
        mode = request.POST.get("mode")
        print(">>> MODE:", repr(mode))
        print(">>> OUTFIT MODEL:", repr(request.POST.get("model_choice_outfit")))
        print(">>> FULL POST:", dict(request.POST))
        size = request.POST.get("size", "2K")

        selected = {
            "model": request.POST.getlist("model_ids"),
            "skirt": request.POST.getlist("skirt_ids"),
            "top": request.POST.getlist("top_ids"),
            "bag": request.POST.getlist("bag_ids"),
            "shoes": request.POST.getlist("shoes_ids"),
            "master": request.POST.getlist("master_ids"),
            "location": request.POST.getlist("location_ids"),
            "man": request.POST.getlist("man_ids"),
            "location_model": request.POST.getlist("location_model_ids"),
        }

        if mode == "outfit":
            # Читаем выбранную модель для сборки образа (по умолчанию flux)
            chosen_model = request.POST.get("model_choice_outfit")
            if not chosen_model:
                messages.error(request, "Не выбрана модель для сборки образа")
                return redirect("photogen:generator")
            task = GenerationTask.objects.create(
                user=request.user,
                mode="outfit",
                model_name=chosen_model,
                size=size,
                selected_assets=selected,
            )

        elif mode == "poses":
            chosen_model = request.POST.get("model_choice_poses", "flux-3-image")

            poses_master_ids = request.POST.getlist("poses_master_ids")
            if not poses_master_ids:
                messages.error(request, "Выберите фото одетой модели")
                return redirect("photogen:generator")

            pose_ref_ids = request.POST.getlist("poses_pose_ref_ids")
            if not pose_ref_ids:
                messages.error(request, "Выберите хотя бы один референс позы")
                return redirect("photogen:generator")

            task = GenerationTask.objects.create(
                user=request.user,
                mode="poses",
                model_name=chosen_model,
                poses=[],
                size=size,
                selected_assets={
                    "master": poses_master_ids,
                    "pose_ref": pose_ref_ids,
                },
            )

        elif mode == "pose":
            poses = request.POST.getlist("poses")
            if not poses:
                messages.error(request, "Выберите хотя бы одну позу")
                return redirect("photogen:generator")

            chosen_model = request.POST.get("model_choice_pose", "muse-image")

            task = GenerationTask.objects.create(
                user=request.user,
                mode="pose",
                model_name=chosen_model,
                poses=poses,
                size=size,
                selected_assets=selected,
            )

        elif mode == "person":
            chosen_model = request.POST.get("model_choice_person", "muse-image")

            location_model_ids = request.POST.getlist("person_location_model_ids")
            if not location_model_ids:
                messages.error(request, "Выберите фото модели в локации")
                return redirect("photogen:generator")

            man_ids = request.POST.getlist("person_man_ids")
            if not man_ids:
                messages.error(request, "Выберите фото второго человека")
                return redirect("photogen:generator")

            task = GenerationTask.objects.create(
                user=request.user,
                mode="person",
                model_name=chosen_model,
                poses=[],
                size=size,
                selected_assets={
                    "location_model": location_model_ids,
                    "man": man_ids,
                },
            )
        else:
            messages.error(request, "Неверный режим генерации")
            return redirect("photogen:generator")

        # Запускаем в фоне, чтобы не держать HTTP-запрос
        threading.Thread(target=run_task, args=(task.id,), daemon=True).start()

        return redirect("photogen:result", task_id=task.id)

    # Счётчики для интерфейса
    counts = []
    for cat, label in ImageAsset.CATEGORY_CHOICES:
        n = ImageAsset.objects.filter(category=cat, uploaded_by=request.user).count()
        counts.append((label, n))

    # Референсы для выбора (Flux)
    refs_outfit = []
    for cat, label in [
        ("model", "Модель"),
        ("skirt", "Юбка"),
        ("top", "Топ"),
        ("bag", "Сумка"),
        ("shoes", "Обувь"),
    ]:
        assets = ImageAsset.objects.filter(category=cat, uploaded_by=request.user)
        refs_outfit.append((cat, label, assets))

    # Референсы для выбора (Muse)
    refs_pose = []
    for cat, label in [
        ("master", "Мастер модель"),
        ("location_model", "Модель в локации"),
        ("location", "Локация"),
        ("man", "Второй человек"),
        ("pose_ref", "Референс позы"),
    ]:
        assets = ImageAsset.objects.filter(category=cat, uploaded_by=request.user)
        refs_pose.append((cat, label, assets))

        # ▼▼▼ НОВАЯ ЛОГИКА ▼▼▼
    all_poses = PromptPreset.objects.filter(kind="pose", is_active=True).order_by(
        "order", "title"
    )

    # Группируем позы по тегу локации
    poses_by_location = {}
    for pose in all_poses:
        # Если тег не указан, относим к универсальным ("universal")
        loc = pose.location_tag or "universal"
        if loc not in poses_by_location:
            poses_by_location[loc] = []
        poses_by_location[loc].append({"code": pose.code, "title": pose.title})

    # Получаем список уникальных тегов для выпадающего списка
    available_locations = list(poses_by_location.keys())
    # ▲▲▲ КОНЕЦ НОВОЙ ЛОГИКИ ▲▲▲

    # ▼▼▼ НОВОЕ: позы для режима «Генерация поз» ▼▼▼
    all_poses_simple = PromptPreset.objects.filter(
        kind="poses", is_active=True
    ).order_by("order", "title")
    poses_simple = [{"code": p.code, "title": p.title} for p in all_poses_simple]
    # ▲▲▲ КОНЕЦ ▲▲▲

    return render(
        request,
        "photogen/generator.html",
        {
            "counts": counts,
            "refs_outfit": refs_outfit,
            "refs_pose": refs_pose,
            # ▼▼▼ Передаем новые переменные ▼▼▼
            "poses_by_location": poses_by_location,
            "available_locations": available_locations,
            "outfit_prompt_codes": OUTFIT_PROMPT_CODES,
            "poses_simple": poses_simple,
        },
    )


@login_required
def result(request, task_id):
    """Страница результата генерации (с polling статуса)."""
    task = get_object_or_404(GenerationTask, pk=task_id, user=request.user)
    return render(request, "photogen/result.html", {"task": task})


@login_required
def task_status(request, task_id):
    """JSON-статус задачи для polling из JS."""
    task = get_object_or_404(GenerationTask, pk=task_id, user=request.user)
    results = [{"url": r.image.url, "pose": r.pose} for r in task.results.all()]

    # Для pose-режима — прогресс по позам
    selected_poses = task.poses or []
    done_poses = [r.pose for r in task.results.all()]
    # Текущая поза — первая из выбранных, которая ещё не готова
    current_pose = None
    if task.mode == "pose" and task.status in ("pending", "running"):
        for code in selected_poses:
            if code not in done_poses:
                current_pose = code
                break

    # Названия поз (для красивого отображения на клиенте)
    pose_titles = {p.code: p.title for p in PromptPreset.objects.filter(kind="pose")}

    # ▼▼▼ НОВОЕ: прогресс для mode="poses" (по моделям) ▼▼▼
    master_payload = []
    total_masters = 0
    done_masters = 0
    if task.mode == "poses":
        master_ids = (task.selected_assets or {}).get("master") or []
        pose_ref_ids = (task.selected_assets or {}).get("pose_ref") or []
        total_refs_for_one = len(pose_ref_ids) or 1  # ← сколько референсов на модель
        total_masters = len(master_ids)

        # сколько результатов уже готово для каждого master_id:
        # но в GenerationResult.pose лежит ID референса, а не модели!
        # Поэтому «готово для модели» считаем по order_idx:
        #   model#1 → results[0 .. N-1]
        #   model#2 → results[N .. 2N-1]
        #   ...
        # done_poses здесь — это ID референсов, но они повторяются по моделям.
        # Проще: считать общее число готовых результатов и делить на N.
        total_done = len(done_poses)
        for i, mid in enumerate(master_ids):
            asset = ImageAsset.objects.filter(pk=mid).first()
            title = (
                f"{asset.get_category_display()} #{asset.pk}"
                if asset
                else f"Модель #{mid}"
            )
            # сколько результатов готово для этой модели:
            # results[0 .. total_done-1], границы — i*N .. (i+1)*N
            got = max(0, min(total_done - i * total_refs_for_one, total_refs_for_one))
            is_done = got >= total_refs_for_one
            if is_done:
                done_masters += 1
            master_payload.append(
                {
                    "code": str(mid),
                    "title": title,
                    "done": is_done,
                    "got": got,
                    "total": total_refs_for_one,
                }
            )
    # ▲▲▲ КОНЕЦ НОВОГО ▲▲▲

    return JsonResponse(
        {
            "status": task.status,
            "error": task.error_message,
            "results": results,
            "cost_rub": str(task.cost_rub),
            "mode": task.mode,
            "total": total_masters if task.mode == "poses" else len(selected_poses),
            "done": done_masters if task.mode == "poses" else len(done_poses),
            "current_pose": current_pose,
            "current_pose_title": (
                pose_titles.get(current_pose, "") if current_pose else ""
            ),
            "poses": (
                master_payload
                if task.mode == "poses"
                else [
                    {"code": c, "title": pose_titles.get(c, c), "done": c in done_poses}
                    for c in selected_poses
                ]
            ),
        }
    )


@login_required
def upload_asset(request):
    """Загрузка одного или нескольких файлов в библиотеку."""
    if request.method == "POST":
        category = request.POST.get("category")
        images = request.FILES.getlist("images")

        if not category or not images:
            messages.error(request, "Выберите категорию и файлы")
            return redirect("photogen:library")

        for img in images:
            ImageAsset.objects.create(
                category=category,
                image=img,
                uploaded_by=request.user,
            )
        messages.success(request, f"Загружено файлов: {len(images)}")
    return redirect("photogen:library")


@login_required
def library(request):
    """Страница библиотеки — все загруженные референсы с фильтрами."""
    category = request.GET.get("category")
    qs = ImageAsset.objects.filter(uploaded_by=request.user)
    if category:
        qs = qs.filter(category=category)

    # Список (код, название, количество) — сразу с числами, готово для шаблона
    categories_with_counts = []
    for cat, label in ImageAsset.CATEGORY_CHOICES:
        n = ImageAsset.objects.filter(category=cat, uploaded_by=request.user).count()
        categories_with_counts.append((cat, label, n))

    total_count = ImageAsset.objects.filter(uploaded_by=request.user).count()

    return render(
        request,
        "photogen/library.html",
        {
            "assets": qs,
            "active_category": category,
            "categories": ImageAsset.CATEGORY_CHOICES,
            "categories_with_counts": categories_with_counts,
            "total_count": total_count,
        },
    )


@login_required
def delete_asset(request, asset_id):
    """Удаление одного референса."""
    asset = get_object_or_404(ImageAsset, pk=asset_id, uploaded_by=request.user)
    if request.method == "POST":
        asset.delete()
        messages.success(request, "Референс удалён")
    return redirect("photogen:library")


@login_required
def history(request):
    tasks = GenerationTask.objects.filter(user=request.user).order_by("-created_at")[
        :100
    ]
    return render(request, "photogen/history.html", {"tasks": tasks})


@login_required
def task_detail(request, task_id):
    """Детали одной задачи: параметры, использованные референсы, все результаты."""
    task = get_object_or_404(GenerationTask, pk=task_id, user=request.user)
    return render(request, "photogen/task_detail.html", {"task": task})


@login_required
def delete_task(request, task_id):
    """Удаление задачи вместе с её результатами и физическими файлами."""
    task = get_object_or_404(GenerationTask, pk=task_id, user=request.user)
    if request.method == "POST":
        for r in task.results.all():
            if r.image:
                r.image.delete(save=False)
        task.delete()
        messages.success(request, f"Задача #{task_id} удалена")
    return redirect("photogen:history")


@login_required
def delete_tasks_bulk(request):
    """Массовое удаление выбранных задач."""
    if request.method != "POST":
        return redirect("photogen:history")

    ids = request.POST.getlist("task_ids")
    if not ids:
        messages.warning(request, "Ничего не выбрано")
        return redirect("photogen:history")

    # Только задачи текущего пользователя
    tasks = GenerationTask.objects.filter(id__in=ids, user=request.user)

    # Удаляем физические файлы результатов
    for t in tasks:
        for r in t.results.all():
            if r.image:
                r.image.delete(save=False)

    deleted_count, _ = (
        tasks.delete()
    )  # вернёт число удалённых объектов (включая результаты)
    # deleted_count включает задачи + результаты, поэтому для сообщения:
    n = len(ids)
    messages.success(request, f"Удалено задач: {n}")
    return redirect("photogen:history")


# ============================================================
# Управление промтами (только для staff)
# ============================================================


@staff_member_required
def prompt_list(request):
    kind = request.GET.get("kind")
    qs = PromptPreset.objects.all()
    if kind:
        qs = qs.filter(kind=kind)
    return render(
        request,
        "photogen/prompt_list.html",
        {
            "prompts": qs,
            "kinds": PromptPreset.KIND_CHOICES,
            "active_kind": kind,
        },
    )


@staff_member_required
def prompt_edit(request, pk=None):
    obj = get_object_or_404(PromptPreset, pk=pk) if pk else None
    if request.method == "POST":
        form = PromptPresetForm(request.POST, instance=obj)
        if form.is_valid():
            saved = form.save()
            messages.success(request, f"Промт «{saved.title}» сохранён")
            return redirect("photogen:prompt_list")
    else:
        form = PromptPresetForm(instance=obj)
    return render(request, "photogen/prompt_edit.html", {"form": form, "obj": obj})


@staff_member_required
def prompt_delete(request, pk):
    obj = get_object_or_404(PromptPreset, pk=pk)
    if request.method == "POST":
        obj.delete()
        messages.success(request, "Промт удалён")
    return redirect("photogen:prompt_list")
