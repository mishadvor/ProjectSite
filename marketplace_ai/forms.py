from django import forms
from .models import UserMarketplaceSettings


class UserMarketplaceSettingsForm(forms.ModelForm):
    class Meta:
        model = UserMarketplaceSettings
        fields = ["wb_api_token", "aitunnel_api_key"]
        widgets = {
            "wb_api_token": forms.PasswordInput(
                render_value=True,
                attrs={
                    "class": "form-control",
                    "placeholder": "Вставьте API-токен Wildberries",
                },
            ),
            "aitunnel_api_key": forms.PasswordInput(
                render_value=True,
                attrs={"class": "form-control", "placeholder": "sk-aitunnel-..."},
            ),
        }
        labels = {
            "wb_api_token": "API-токен Wildberries",
            "aitunnel_api_key": "Ключ AITUNNEL",
        }


DATA_TYPE_CHOICES = [
    ("sales", "Продажи"),
    ("orders", "Заказы"),
    ("stocks", "Остатки"),
    ("incomes", "Поставки"),
    ("funnel", "Воронка продаж"),
]


class AnalysisSettingsForm(forms.Form):
    report_date = forms.DateField(
        label="Дата",
        widget=forms.DateInput(attrs={"type": "date", "class": "form-control"}),
    )
    data_type = forms.ChoiceField(
        label="Тип данных",
        choices=DATA_TYPE_CHOICES,
        widget=forms.Select(attrs={"class": "form-select"}),
    )
    nm_id = forms.IntegerField(
        label="Артикул WB (необязательно)",
        required=False,
        widget=forms.NumberInput(
            attrs={"class": "form-control", "placeholder": "Например, 264930816"}
        ),
        help_text="Оставьте пустым, чтобы получить общую сводку",
    )
    with_analysis = forms.BooleanField(
        label="С анализом ИИ",
        required=False,
        initial=False,
        widget=forms.CheckboxInput(attrs={"class": "form-check-input"}),
        help_text="Если выключено — данные будут показаны без отправки в AITUNNEL",
    )


class DeleteDataForm(forms.Form):
    date_from = forms.DateField(
        label="Дата с",
        widget=forms.DateInput(attrs={"type": "date", "class": "form-control"}),
    )
    date_to = forms.DateField(
        label="Дата по",
        widget=forms.DateInput(attrs={"type": "date", "class": "form-control"}),
    )
