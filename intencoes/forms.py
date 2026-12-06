from django import forms
from django.core.exceptions import ValidationError
from .models import IntencaoMissa, Missa, Pagamento


class MissaForm(forms.ModelForm):
    class Meta:
        model = Missa
        fields = ['data', 'horario']
        widgets = {
            'data': forms.DateInput(attrs={'class': 'form-control', 'type': 'date'}),
            'horario': forms.TimeInput(attrs={'class': 'form-control', 'type': 'time'}),
        }


class IntencaoMissaForm(forms.ModelForm):
    class Meta:
        model = IntencaoMissa
        fields = ['nome_intencao', 'tipo']
        widgets = {
            'nome_intencao': forms.TextInput(attrs={
                'class': 'form-control',
                'placeholder': 'Nome da pessoa ou intenção',
                'autofocus': True,
                'autocomplete': 'off'
            }),
            'tipo': forms.Select(attrs={'class': 'form-select'}),
        }


class PagamentoForm(forms.ModelForm):
    forma = forms.ChoiceField(
        label="Forma de Pagamento",
        choices=[
            ('', '-- Selecione a forma de pagamento --'),
            ('dinheiro', 'Dinheiro'),
            ('pix', 'Pix'),
        ],
        required=True,
        error_messages={
            'required': 'É obrigatório selecionar uma forma de pagamento (Dinheiro ou Pix).'
        },
        widget=forms.Select(attrs={'class': 'form-select', 'id': 'id_forma'})
    )

    class Meta:
        model = Pagamento
        fields = ['forma', 'valor_recebido', 'doacao', 'nome_pix']
        widgets = {
            'valor_recebido': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.50', 'id': 'id_valor_recebido'}),
            'doacao': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.50', 'id': 'id_doacao', 'value': '0.00'}),
            'nome_pix': forms.TextInput(attrs={'class': 'form-control', 'id': 'id_nome_pix', 'placeholder': 'Nome completo de quem fez o Pix'}),
        }

    def clean_nome_pix(self):
        nome = (self.cleaned_data.get('nome_pix') or '').strip()
        if nome:
            return nome.title()
        return nome

    def clean(self):
        cleaned_data = super().clean()
        forma = cleaned_data.get('forma')
        nome_pix = (cleaned_data.get('nome_pix') or '').strip()

        if forma == 'pix' and not nome_pix:
            self.add_error('nome_pix', 'É obrigatório informar o nome do responsável pelo Pix para conferência.')

        return cleaned_data


class UploadDocxForm(forms.Form):
    arquivo = forms.FileField(
        label="Selecione o arquivo Word (.docx)",
        widget=forms.FileInput(attrs={'class': 'form-control', 'accept': '.docx'})
    )


from django.contrib.auth import get_user_model
from django.contrib.auth.forms import AuthenticationForm, PasswordChangeForm
from .permissoes import GRUPO_ADMIN, GRUPO_SECRETARIA, GRUPO_VOLUNTARIO

User = get_user_model()


class LoginOperadorForm(AuthenticationForm):
    username = forms.CharField(
        label="Usuário (Login)",
        widget=forms.TextInput(attrs={
            'class': 'form-control form-control-lg',
            'placeholder': 'Ex: maria.silva',
            'autofocus': True,
            'autocomplete': 'off',
            'autocapitalize': 'none',
        }),
    )
    password = forms.CharField(
        label="Senha",
        strip=False,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control form-control-lg',
            'placeholder': 'Digite sua senha',
            'autocomplete': 'new-password',
        }),
    )


class AlterarMinhaSenhaForm(PasswordChangeForm):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        for field in self.fields.values():
            field.widget.attrs.update({
                'class': 'form-control',
                'autocomplete': 'new-password',
            })


class _BaseCriacaoOperadorForm(forms.Form):
    username = forms.CharField(
        label="Login de Acesso",
        max_length=150,
        widget=forms.TextInput(attrs={
            'class': 'form-control',
            'placeholder': 'Ex: joao.dizimo',
            'autocomplete': 'off',
        }),
    )
    nome_completo = forms.CharField(
        label="Nome Completo do Voluntário / Funcionário",
        max_length=150,
        widget=forms.TextInput(attrs={
            'class': 'form-control',
            'placeholder': 'Ex: João Batista da Silva',
            'autocomplete': 'off',
        }),
    )
    senha = forms.CharField(
        label="Senha Inicial",
        min_length=6,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Mínimo de 6 caracteres',
            'autocomplete': 'new-password',
        }),
    )
    confirmar_senha = forms.CharField(
        label="Confirmar Senha Inicial",
        min_length=6,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Repita a senha',
            'autocomplete': 'new-password',
        }),
    )

    def clean_username(self):
        username = self.cleaned_data['username'].strip().lower()
        if User.objects.filter(username__iexact=username).exists():
            raise ValidationError("Já existe uma conta cadastrada com este login.")
        return username

    def clean(self):
        cleaned = super().clean()
        s1 = cleaned.get('senha')
        s2 = cleaned.get('confirmar_senha')
        if s1 and s2 and s1 != s2:
            self.add_error('confirmar_senha', 'As duas senhas digitadas não conferem.')
        return cleaned


class CriarOperadorForm(_BaseCriacaoOperadorForm):
    PERFIL_CHOICES = [
        (GRUPO_VOLUNTARIO, 'Voluntário (Atendimento de Balcão)'),
        (GRUPO_SECRETARIA, 'Secretaria (Consulta, Relatórios e Auditoria)'),
        (GRUPO_ADMIN, 'Administrador (Gestão Completa)'),
    ]

    field_order = ['username', 'nome_completo', 'perfil', 'senha', 'confirmar_senha']

    perfil = forms.ChoiceField(
        label="Perfil de Permissão",
        choices=PERFIL_CHOICES,
        initial=GRUPO_VOLUNTARIO,
        widget=forms.RadioSelect(attrs={'class': 'form-check-input mt-0'}),
    )


class PrimeiroAdminForm(_BaseCriacaoOperadorForm):
    """Formulário exibido apenas quando não existe nenhum usuário cadastrado no banco."""


class RedefinirSenhaOperadorForm(forms.Form):
    nova_senha = forms.CharField(
        label="Nova Senha",
        min_length=6,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Nova senha (mín. 6 caracteres)',
            'autocomplete': 'new-password',
        }),
    )
    confirmar_senha = forms.CharField(
        label="Confirmar Nova Senha",
        min_length=6,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Repita a nova senha',
            'autocomplete': 'new-password',
        }),
    )

    def clean(self):
        cleaned = super().clean()
        s1 = cleaned.get('nova_senha')
        s2 = cleaned.get('confirmar_senha')
        if s1 and s2 and s1 != s2:
            self.add_error('confirmar_senha', 'As senhas não conferem.')
        return cleaned
