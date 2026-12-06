from django.urls import path
from . import auth_views, views

urlpatterns = [
    # Autenticação, Equipe e Auditoria (Fase 3)
    path('entrar/', auth_views.entrar_view, name='entrar'),
    path('sair/', auth_views.sair_view, name='sair'),
    path('minha-conta/senha/', auth_views.alterar_minha_senha_view, name='alterar_minha_senha'),
    path('equipe/', auth_views.gestao_equipe_view, name='gestao_equipe'),
    path('equipe/<int:user_id>/alternar-ativo/', auth_views.alternar_ativo_usuario_view, name='alternar_ativo_usuario'),
    path('equipe/<int:user_id>/redefinir-senha/', auth_views.redefinir_senha_usuario_view, name='redefinir_senha_usuario'),
    path('auditoria/', auth_views.auditoria_sistema_view, name='auditoria_sistema'),
    path('auditoria/gerar-backup/', auth_views.gerar_backup_sistema_view, name='gerar_backup_sistema'),
    path('auditoria/backups/<str:nome_arquivo>/', auth_views.baixar_backup_arquivo_view, name='baixar_backup_arquivo'),

    # Painel inicial com os cards ("quadrados em sequência")
    path('', views.painel_missas, name='painel_missas'),
    path('painel/', views.painel_missas, name='listar_intencoes'),

    # Tela exclusiva de uma celebração selecionada
    path('missas/<int:missa_id>/', views.detalhes_missa, name='detalhes_missa'),

    # Operações da missa
    path('missas/nova/', views.criar_missa, name='criar_missa'),
    path('missas/<int:missa_id>/cadastrar/', views.cadastrar_intencao, name='cadastrar_intencao'),
    path('missas/<int:missa_id>/remover-pendente/<int:intencao_id>/', views.remover_intencao_pendente, name='remover_intencao_pendente'),
    path('missas/<int:missa_id>/salvar-pendente/', views.salvar_lote_pendente, name='salvar_lote_pendente'),
    path('missas/<int:missa_id>/cancelar-rodada/', views.cancelar_rodada, name='cancelar_rodada'),
    path('missas/<int:missa_id>/pagamento/', views.pagamento, name='pagamento'),
    path('missas/<int:missa_id>/pagamento/<int:pagamento_id>/', views.pagamento, name='pagamento_lote'),
    path('missas/<int:missa_id>/excluir-pendente/<int:pagamento_id>/', views.excluir_lote_pendente, name='excluir_lote_pendente'),
    path('missas/<int:missa_id>/imprimir-docx/', views.baixar_docx, name='baixar_docx'),
    path('missas/<int:missa_id>/imprimir-pdf/', views.baixar_pdf, name='baixar_pdf'),
    path('missas/<int:missa_id>/imprimir-excel/', views.baixar_excel, name='baixar_excel'),
    path('missas/<int:missa_id>/caixa/', views.caixa_missa, name='caixa_missa'),
    path('missas/<int:missa_id>/importar-docx/', views.importar_docx_view, name='importar_docx'),
    path('importar-docx/', views.importar_docx_view, name='importar_docx_geral'),
    path('intencoes/<int:intencao_id>/editar/', views.editar_intencao, name='editar_intencao'),
    path('intencoes/<int:intencao_id>/excluir/', views.excluir_intencao, name='excluir_intencao'),
]
