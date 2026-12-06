from decimal import Decimal
import os
from django.contrib import messages
from django.contrib.auth import get_user_model, login, logout, update_session_auth_hash
from django.db import transaction
from django.db.models import Count, Sum
from django.http import FileResponse, Http404
from django.shortcuts import get_object_or_404, redirect, render
from django.utils.http import url_has_allowed_host_and_scheme
from django.views.decorators.http import require_POST

from .backup_service import _obter_pasta_backups_padrao, criar_backup_sqlite, listar_backups
from .forms import (
    AlterarMinhaSenhaForm,
    CriarOperadorForm,
    LoginOperadorForm,
    PrimeiroAdminForm,
    RedefinirSenhaOperadorForm,
)
from .models import IntencaoMissa, Missa, Pagamento, RegistroCaixa
from .permissoes import (
    GRUPO_ADMIN,
    apenas_admin,
    apenas_secretaria_ou_admin,
    definir_perfil_usuario,
    obter_nome_exibicao,
    obter_perfil_usuario,
)

User = get_user_model()


def _criar_usuario_com_nome(username, nome_completo, senha, eh_superuser=False):
    partes_nome = nome_completo.strip().title().split(' ', 1)
    primeiro_nome = partes_nome[0]
    sobrenome = partes_nome[1] if len(partes_nome) > 1 else ''

    usuario = User(
        username=username,
        first_name=primeiro_nome,
        last_name=sobrenome,
        is_active=True,
        is_superuser=eh_superuser,
        is_staff=eh_superuser,
    )
    usuario.set_password(senha)
    usuario.save()
    return usuario


def entrar_view(request):
    """
    Tela de login local dos voluntários, secretaria e administração.
    Se o banco ainda não possuir nenhum usuário, habilita o modo seguro de
    'Primeiro Acesso' para criar o Administrador inicial pela própria tela.
    """
    if request.user.is_authenticated:
        return redirect('painel_missas')

    next_url = request.GET.get('next') or request.POST.get('next') or ''
    primeiro_acesso = not User.objects.exists()

    if primeiro_acesso:
        if request.method == 'POST':
            form = PrimeiroAdminForm(request.POST)
            if form.is_valid():
                with transaction.atomic():
                    if User.objects.exists():
                        messages.error(request, "Já existe um administrador cadastrado. Faça login normalmente.")
                        return redirect('entrar')

                    novo_admin = _criar_usuario_com_nome(
                        username=form.cleaned_data['username'],
                        nome_completo=form.cleaned_data['nome_completo'],
                        senha=form.cleaned_data['senha'],
                        eh_superuser=True,
                    )
                    definir_perfil_usuario(novo_admin, GRUPO_ADMIN)

                login(request, novo_admin)
                messages.success(
                    request,
                    f"Conta de Administrador '{obter_nome_exibicao(novo_admin)}' criada com sucesso! "
                    "Agora você já pode cadastrar os voluntários em Gestão de Voluntários."
                )
                return redirect('painel_missas')
        else:
            form = PrimeiroAdminForm()

        return render(request, 'intencoes/login.html', {
            'form': form,
            'next': next_url,
            'primeiro_acesso': True,
        })

    if request.method == 'POST':
        form = LoginOperadorForm(request, data=request.POST)
        if form.is_valid():
            usuario = form.get_user()
            login(request, usuario)
            messages.success(request, f"Bem-vindo(a), {obter_nome_exibicao(usuario)}!")

            if next_url and url_has_allowed_host_and_scheme(next_url, allowed_hosts={request.get_host()}):
                return redirect(next_url)
            return redirect('painel_missas')
    else:
        form = LoginOperadorForm(request)

    return render(request, 'intencoes/login.html', {
        'form': form,
        'next': next_url,
        'primeiro_acesso': False,
    })


@require_POST
def sair_view(request):
    """Encerra a sessão do operador com segurança (via POST para evitar CSRF/prefetch)."""
    logout(request)
    messages.info(request, "Sessão encerrada com segurança. Faça login para outro operador continuar.")
    return redirect('entrar')


def alterar_minha_senha_view(request):
    """Permite que qualquer operador logado altere sua própria senha."""
    if request.method == 'POST':
        form = AlterarMinhaSenhaForm(user=request.user, data=request.POST)
        if form.is_valid():
            user = form.save()
            update_session_auth_hash(request, user)
            messages.success(request, "Sua senha foi atualizada com sucesso!")
            return redirect('painel_missas')
    else:
        form = AlterarMinhaSenhaForm(user=request.user)

    return render(request, 'intencoes/alterar_senha.html', {'form': form})


@apenas_admin
def gestao_equipe_view(request):
    """Painel exclusivo do Administrador para criar e gerenciar contas de voluntários."""
    if request.method == 'POST':
        form = CriarOperadorForm(request.POST)
        if form.is_valid():
            novo_user = _criar_usuario_com_nome(
                username=form.cleaned_data['username'],
                nome_completo=form.cleaned_data['nome_completo'],
                senha=form.cleaned_data['senha'],
                eh_superuser=False,
            )
            definir_perfil_usuario(novo_user, form.cleaned_data['perfil'])

            messages.success(
                request,
                f"Conta '{novo_user.username}' ({obter_nome_exibicao(novo_user)}) criada com sucesso!"
            )
            return redirect('gestao_equipe')
    else:
        form = CriarOperadorForm()

    usuarios_qs = User.objects.prefetch_related('groups').order_by('-is_active', 'first_name', 'username')
    intencoes_por_op = dict(
        IntencaoMissa.objects.values('operador_id')
        .annotate(total=Count('id'))
        .values_list('operador_id', 'total')
    )
    pagamentos_por_op = dict(
        Pagamento.objects.filter(status='pago')
        .values('operador_quitacao_id')
        .annotate(total=Count('id'))
        .values_list('operador_quitacao_id', 'total')
    )

    lista_equipe = []
    for u in usuarios_qs:
        lista_equipe.append({
            'obj': u,
            'nome': obter_nome_exibicao(u),
            'perfil': obter_perfil_usuario(u),
            'intencoes_count': intencoes_por_op.get(u.id, 0),
            'pagamentos_count': pagamentos_por_op.get(u.id, 0),
        })

    return render(request, 'intencoes/equipe.html', {
        'form': form,
        'lista_equipe': lista_equipe,
    })


@apenas_admin
@require_POST
def alternar_ativo_usuario_view(request, user_id):
    """Ativa ou desativa a conta de um voluntário sem apagar seu histórico."""
    alvo = get_object_or_404(User, pk=user_id)
    if alvo.pk == request.user.pk:
        messages.error(request, "Você não pode desativar a sua própria conta em uso.")
        return redirect('gestao_equipe')

    alvo.is_active = not alvo.is_active
    alvo.save(update_fields=['is_active'])
    estado = "reativada" if alvo.is_active else "desativada"
    messages.success(request, f"A conta de '{obter_nome_exibicao(alvo)}' foi {estado}.")
    return redirect('gestao_equipe')


@apenas_admin
def redefinir_senha_usuario_view(request, user_id):
    """Permite ao Administrador redefinir a senha de um voluntário que a esqueceu."""
    alvo = get_object_or_404(User, pk=user_id)

    if request.method == 'POST':
        form = RedefinirSenhaOperadorForm(request.POST)
        if form.is_valid():
            alvo.set_password(form.cleaned_data['nova_senha'])
            alvo.save()
            if alvo.pk == request.user.pk:
                update_session_auth_hash(request, alvo)
            messages.success(request, f"Senha de '{obter_nome_exibicao(alvo)}' redefinida com sucesso!")
            return redirect('gestao_equipe')
    else:
        form = RedefinirSenhaOperadorForm()

    return render(request, 'intencoes/alterar_senha.html', {
        'form': form,
        'usuario_alvo': alvo,
        'nome_alvo': obter_nome_exibicao(alvo),
    })


@apenas_secretaria_ou_admin
def auditoria_sistema_view(request):
    """Tela da Secretaria/Admin com filtro por voluntário, integridade SHA-256 e backups."""
    operador_id = request.GET.get('operador', '').strip()
    missa_id = request.GET.get('missa', '').strip()

    registros_qs = RegistroCaixa.objects.select_related('missa', 'operador').order_by('-criado_em', '-id')
    if operador_id.isdigit():
        registros_qs = registros_qs.filter(operador_id=int(operador_id))
    if missa_id.isdigit():
        registros_qs = registros_qs.filter(missa_id=int(missa_id))

    todas_missas = list(Missa.objects.order_by('-data', '-horario'))
    alertas_integridade = []
    for m in todas_missas:
        integro, reg_falha_id = RegistroCaixa.verificar_integridade_missa(m)
        if not integro:
            alertas_integridade.append({
                'missa': m,
                'registro_id': reg_falha_id,
            })

    operadores = User.objects.prefetch_related('groups').order_by('first_name', 'username')
    intencoes_por_op = dict(
        IntencaoMissa.objects.values('operador_id')
        .annotate(total=Count('id'))
        .values_list('operador_id', 'total')
    )
    pagos_por_op = {
        row['operador_quitacao_id']: row
        for row in (
            Pagamento.objects.filter(status='pago', forma__in=['dinheiro', 'pix'])
            .values('operador_quitacao_id')
            .annotate(qtd=Count('id'), total=Sum('valor_total'))
        )
    }

    resumo_operadores = []
    for op in operadores:
        dados_pag = pagos_por_op.get(op.id) or {}
        resumo_operadores.append({
            'usuario': op,
            'nome': obter_nome_exibicao(op),
            'perfil': obter_perfil_usuario(op),
            'qtd_intencoes': intencoes_por_op.get(op.id, 0),
            'qtd_pagamentos': dados_pag.get('qtd', 0),
            'total_recebido': dados_pag.get('total') or Decimal('0.00'),
        })

    backups = listar_backups()

    return render(request, 'intencoes/auditoria.html', {
        'registros': registros_qs[:200],
        'todas_missas': todas_missas,
        'operadores': operadores,
        'operador_selecionado': operador_id,
        'missa_selecionada': missa_id,
        'resumo_operadores': resumo_operadores,
        'alertas_integridade': alertas_integridade,
        'backups': backups[:15],
    })


@apenas_secretaria_ou_admin
@require_POST
def gerar_backup_sistema_view(request):
    """Dispara um backup manual imediato pela interface web."""
    try:
        caminho = criar_backup_sqlite(motivo='painel_web')
        messages.success(request, f"Backup '{caminho.name}' gerado com sucesso!")
    except Exception as exc:
        messages.error(request, f"Não foi possível gerar o backup: {exc}")
    return redirect('auditoria_sistema')


@apenas_secretaria_ou_admin
def baixar_backup_arquivo_view(request, nome_arquivo):
    """Faz download seguro de um arquivo .zip de backup (para salvar em pen drive)."""
    if (
        os.path.basename(nome_arquivo) != nome_arquivo
        or not nome_arquivo.startswith('backup_intencoes_')
        or not nome_arquivo.endswith('.zip')
    ):
        raise Http404("Arquivo de backup inválido.")

    pasta = _obter_pasta_backups_padrao().resolve()
    caminho = (pasta / nome_arquivo).resolve()
    if caminho.parent != pasta or not caminho.is_file():
        raise Http404("Backup não encontrado.")

    return FileResponse(
        open(caminho, 'rb'),
        as_attachment=True,
        filename=caminho.name,
        content_type='application/zip',
    )
