import os
from datetime import date, time, timedelta
from django.contrib.auth import get_user_model
from django.test import TestCase, Client
from django.urls import reverse
from django.utils import timezone
from .models import Missa, IntencaoMissa, Pagamento, RegistroCaixa
from .docx_generator import gerar_docx_missa
from .docx_importer import importar_docx_para_missa
from .excel_generator import gerar_excel_missa
from .pdf_generator import gerar_pdf_missa
from docx import Document as DocxDocument
from openpyxl import load_workbook


class IntencoesMissaTests(TestCase):
    def setUp(self):
        self.client = Client()
        User = get_user_model()
        self.operador = User.objects.create_user(
            username='voluntario_teste',
            password='SenhaForte123',
            first_name='João',
            last_name='Voluntário',
        )
        self.client.force_login(self.operador)

        agora = timezone.localtime()
        data_futura = (agora + timedelta(days=2)).date()
        self.missa = Missa.objects.create(
            data=data_futura,
            horario=time(19, 0)
        )

    def test_painel_missas_view(self):
        response = self.client.get(reverse('painel_missas'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Painel de Celebrações')
        self.assertContains(response, self.missa.data.strftime('%d/%m/%Y'))

    def test_detalhes_missa_view(self):
        response = self.client.get(reverse('detalhes_missa', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Intenções por Categoria Litúrgica')
        self.assertContains(response, 'Controle do Caixa da Sessão')
        self.assertContains(response, 'Doações do Troco')

    def test_criar_missa_view(self):
        agora = timezone.localtime()
        data_nova = (agora + timedelta(days=5)).date()
        response = self.client.post(reverse('criar_missa'), {
            'data': data_nova.strftime('%Y-%m-%d'),
            'horario': '10:00'
        })
        self.assertEqual(response.status_code, 302)
        self.assertTrue(Missa.objects.filter(horario=time(10, 0), data=data_nova).exists())

    def test_timer_colorido(self):
        agora = timezone.localtime()

        # 1. Verde (> 1 dia)
        m_verde = Missa.objects.create(data=(agora + timedelta(days=3)).date(), horario=time(18, 0))
        self.assertEqual(m_verde.status_timer['cor'], 'verde')

        # 2. Amarelo (< 24h e > 10 min)
        dt_amarelo = agora + timedelta(hours=5)
        m_amarelo = Missa.objects.create(data=dt_amarelo.date(), horario=time(dt_amarelo.hour, dt_amarelo.minute))
        self.assertEqual(m_amarelo.status_timer['cor'], 'amarelo')

        # 3. Vermelho (<= 10 min)
        dt_vermelho = agora + timedelta(minutes=5)
        m_vermelho = Missa.objects.create(data=dt_vermelho.date(), horario=time(dt_vermelho.hour, dt_vermelho.minute))
        self.assertEqual(m_vermelho.status_timer['cor'], 'vermelho')

        # 4. Cinza (+ 3h encerrada)
        dt_cinza = agora - timedelta(hours=4)
        m_cinza = Missa.objects.create(data=dt_cinza.date(), horario=time(dt_cinza.hour, dt_cinza.minute))
        self.assertEqual(m_cinza.status_timer['cor'], 'cinza')
        self.assertTrue(m_cinza.esta_bloqueada)

    def test_bloqueio_apos_3_horas(self):
        agora = timezone.localtime()
        dt_antiga = agora - timedelta(hours=4)
        missa_bloqueada = Missa.objects.create(
            data=dt_antiga.date(),
            horario=time(dt_antiga.hour, dt_antiga.minute)
        )
        self.assertTrue(missa_bloqueada.esta_bloqueada)

        response = self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': missa_bloqueada.id}),
            {'nome_intencao': 'teste', 'tipo': 'falecido'}
        )
        self.assertEqual(response.status_code, 302)
        self.assertRedirects(response, reverse('detalhes_missa', kwargs={'missa_id': missa_bloqueada.id}))
        self.assertEqual(missa_bloqueada.intencoes.count(), 0)

        intencao = IntencaoMissa.objects.create(missa=missa_bloqueada, nome_intencao='Original', tipo='falecido')
        response_edit = self.client.post(
            reverse('editar_intencao', kwargs={'intencao_id': intencao.id}),
            {'nome_intencao': 'Modificado', 'tipo': 'saude'}
        )
        self.assertEqual(response_edit.status_code, 302)
        intencao.refresh_from_db()
        self.assertEqual(intencao.nome_intencao, 'Original')

        response_del = self.client.post(reverse('excluir_intencao', kwargs={'intencao_id': intencao.id}))
        self.assertEqual(response_del.status_code, 302)
        self.assertEqual(missa_bloqueada.intencoes.count(), 1)

        res_docx = self.client.get(reverse('baixar_docx', kwargs={'missa_id': missa_bloqueada.id}))
        self.assertEqual(res_docx.status_code, 200)
        res_caixa = self.client.get(reverse('caixa_missa', kwargs={'missa_id': missa_bloqueada.id}))
        self.assertEqual(res_caixa.status_code, 200)

    def test_lote_pendente_e_auditoria(self):
        # 1. Cadastra intenções na rodada
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'joao silva', 'tipo': 'falecido'}
        )
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'maria sousa', 'tipo': 'saude'}
        )
        self.assertEqual(self.missa.intencoes.count(), 2)

        # 2. Suspende e salva como pendente
        response_salvar = self.client.get(reverse('salvar_lote_pendente', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response_salvar.status_code, 302)

        # Verifica auditoria gerada
        reg_pendente = RegistroCaixa.objects.filter(missa=self.missa, texto__contains='PAGAMENTO PENDENTE').first()
        self.assertIsNotNone(reg_pendente)
        self.assertIn('Joao Silva', reg_pendente.texto)

        # Verifica que NÃO entra no Word (DOCX)
        buffer = gerar_docx_missa(self.missa)
        # Como as 2 intenções são pendentes, o docx não deve conter seus nomes
        self.assertEqual(self.missa.intencoes_sessao_count, 0)
        self.assertEqual(self.missa.total_sessao, 0)

        # 3. Quita o lote a partir do menu da missa
        lote_pendente = self.missa.lotes_pendentes.first()
        self.assertIsNotNone(lote_pendente)

        response_pagar = self.client.post(
            reverse('pagamento_lote', kwargs={'missa_id': self.missa.id, 'pagamento_id': lote_pendente.id}),
            {
                'forma': 'pix',
                'valor_recebido': '6.00',
                'doacao': '0.00',
                'nome_pix': 'carlos alberto da costa'  # testa .title()
            }
        )
        self.assertEqual(response_pagar.status_code, 302)

        lote_pendente.refresh_from_db()
        self.assertEqual(lote_pendente.status, 'pago')
        self.assertEqual(lote_pendente.nome_pix, 'Carlos Alberto Da Costa')

        # Verifica auditoria de pagamento confirmado
        reg_confirmado = RegistroCaixa.objects.filter(missa=self.missa, texto__contains='CONFIRMADO').first()
        self.assertIsNotNone(reg_confirmado)
        self.assertIn('Carlos Alberto Da Costa', reg_confirmado.texto)

        # Agora as intenções entram no total da sessão e no Word
        self.assertEqual(self.missa.intencoes_sessao_count, 2)
        self.assertEqual(self.missa.total_sessao, 6.00)

    def test_cadastrar_intencao_e_remover_pendente(self):
        response = self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'joao silva', 'tipo': 'falecido'}
        )
        self.assertEqual(response.status_code, 302)
        intencao = IntencaoMissa.objects.first()
        self.assertIsNotNone(intencao)
        self.assertEqual(intencao.nome_intencao, 'Joao Silva')

        response = self.client.get(
            reverse('remover_intencao_pendente', kwargs={'missa_id': self.missa.id, 'intencao_id': intencao.id})
        )
        self.assertEqual(response.status_code, 302)
        self.assertEqual(IntencaoMissa.objects.count(), 0)

    def test_cancelar_rodada(self):
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'maria sousa', 'tipo': 'saude'}
        )
        self.assertEqual(IntencaoMissa.objects.count(), 1)

        response = self.client.get(reverse('cancelar_rodada', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 302)
        self.assertEqual(IntencaoMissa.objects.count(), 0)

    def test_validacao_impede_pagamento_sem_forma(self):
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'antonio carlos', 'tipo': 'falecido'}
        )
        response = self.client.post(
            reverse('pagamento', kwargs={'missa_id': self.missa.id}),
            {
                'forma': '',
                'valor_recebido': '3.00',
                'doacao': '0.00',
                'nome_pix': ''
            }
        )
        self.assertEqual(response.status_code, 200)
        self.assertFormError(response.context['form'], 'forma', 'É obrigatório selecionar uma forma de pagamento (Dinheiro ou Pix).')

    def test_validacao_impede_pix_sem_nome_responsavel(self):
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'antonio carlos', 'tipo': 'falecido'}
        )
        response = self.client.post(
            reverse('pagamento', kwargs={'missa_id': self.missa.id}),
            {
                'forma': 'pix',
                'valor_recebido': '3.00',
                'doacao': '0.00',
                'nome_pix': '   '
            }
        )
        self.assertEqual(response.status_code, 200)
        self.assertFormError(response.context['form'], 'nome_pix', 'É obrigatório informar o nome do responsável pelo Pix para conferência.')

    def test_fluxo_pagamento_dinheiro_com_troco_e_doacao(self):
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'intencao 1', 'tipo': 'acao_gracas'}
        )
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'intencao 2', 'tipo': 'honra'}
        )

        response = self.client.post(
            reverse('pagamento', kwargs={'missa_id': self.missa.id}),
            {
                'forma': 'dinheiro',
                'valor_recebido': '10.00',
                'doacao': '2.00',
                'nome_pix': ''
            }
        )
        self.assertEqual(response.status_code, 302)

        pagamento = Pagamento.objects.filter(status='pago').first()
        self.assertIsNotNone(pagamento)
        self.assertEqual(pagamento.valor_total, 6.00)
        self.assertEqual(pagamento.valor_recebido, 10.00)
        self.assertEqual(pagamento.doacao, 2.00)
        self.assertEqual(pagamento.troco, 2.00)

    def test_separacao_total_sessao_e_secretaria(self):
        p_sessao = Pagamento.objects.create(
            missa=self.missa, forma='dinheiro', status='pago', valor_total=6.00, valor_recebido=6.00
        )
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Intencao 1', tipo='falecido', pagamento=p_sessao)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Intencao 2', tipo='saude', pagamento=p_sessao)

        p_sec = Pagamento.objects.create(
            missa=self.missa, forma='secretaria', status='pago', valor_total=9.00, valor_recebido=9.00
        )
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Sec 1', tipo='niver', pagamento=p_sec)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Sec 2', tipo='honra', pagamento=p_sec)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Sec 3', tipo='acao_gracas', pagamento=p_sec)

        self.assertEqual(self.missa.intencoes_sessao_count, 2)
        self.assertEqual(self.missa.intencoes_secretaria_count, 3)
        self.assertEqual(self.missa.total_sessao, 6.00)
        self.assertEqual(self.missa.total_secretaria, 9.00)
        self.assertEqual(self.missa.total_arrecadado, 15.00)

    def test_importacao_docx_com_deteccao_automatica_e_ja_pago(self):
        caminho_docx = 'exemplo/intencoes.docx'
        if not os.path.exists(caminho_docx):
            caminho_docx = 'input/intencoes.docx'
        if os.path.exists(caminho_docx):
            missa_resultado, qtd, criada = importar_docx_para_missa(caminho_docx)
            self.assertEqual(missa_resultado.data, date(2026, 11, 7))
            self.assertEqual(missa_resultado.horario, time(19, 0))
            self.assertTrue(qtd > 0)

            intencoes = missa_resultado.intencoes.all()
            self.assertEqual(intencoes.count(), qtd)
            for item in intencoes:
                self.assertIsNotNone(item.pagamento)
                self.assertEqual(item.pagamento.forma, 'secretaria')
                self.assertEqual(item.pagamento.status, 'pago')

    def test_editar_e_excluir_intencao(self):
        intencao = IntencaoMissa.objects.create(
            missa=self.missa,
            nome_intencao='Nome Errado',
            tipo='falecido'
        )

        response = self.client.post(
            reverse('editar_intencao', kwargs={'intencao_id': intencao.id}),
            {'nome_intencao': 'Nome Corrigido', 'tipo': 'saude'}
        )
        self.assertEqual(response.status_code, 302)
        intencao.refresh_from_db()
        self.assertEqual(intencao.nome_intencao, 'Nome Corrigido')
        self.assertEqual(intencao.tipo, 'saude')

        response = self.client.post(reverse('excluir_intencao', kwargs={'intencao_id': intencao.id}))
        self.assertEqual(response.status_code, 302)
        self.assertEqual(IntencaoMissa.objects.filter(id=intencao.id).count(), 0)

    def test_gerar_docx_missa(self):
        p_pago = Pagamento.objects.create(missa=self.missa, forma='dinheiro', status='pago', valor_total=3.00, valor_recebido=3.00)
        IntencaoMissa.objects.create(
            missa=self.missa,
            nome_intencao='João Paulo II',
            tipo='honra',
            pagamento=p_pago
        )
        buffer = gerar_docx_missa(self.missa)
        self.assertTrue(buffer.getbuffer().nbytes > 1000)

        response = self.client.get(reverse('baixar_docx', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response['Content-Type'],
            'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    def test_caixa_missa_view(self):
        Pagamento.objects.create(
            missa=self.missa,
            forma='dinheiro',
            status='pago',
            valor_total=6.00,
            valor_recebido=10.00,
            doacao=1.00
        )
        Pagamento.objects.create(
            missa=self.missa,
            forma='pix',
            status='pago',
            valor_total=3.00,
            valor_recebido=3.00,
            nome_pix='Carlos Eduardo'
        )

        response = self.client.get(reverse('caixa_missa', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Carlos Eduardo')

        response_txt = self.client.get(reverse('caixa_missa', kwargs={'missa_id': self.missa.id}) + '?exportar=txt')
        self.assertEqual(response_txt.status_code, 200)
        txt = response_txt.content.decode('utf-8')
        self.assertIn('=== REGISTRO DE CAIXA - CATEDRAL DIVINO ESPÍRITO SANTO ===', txt)
        self.assertIn('Total de Intenções Pagas:', txt)
        self.assertIn('- Numero de intenções marcadas com dinheiro:', txt)
        self.assertIn('- Numero de inteções marcadas com pix:', txt)
        self.assertIn('- Numero de doações feitas:', txt)
        self.assertIn('- Numero de intenções marcadas na secretária:', txt)
        self.assertIn('Valor Total Arrecadado (Confirmado):', txt)
        self.assertIn('- Dinheiro em Caixa (Sessão):', txt)
        self.assertIn('- Pix Confirmado (Sessão):', txt)
        self.assertIn('- Doações Recebidas:', txt)
        self.assertIn('- Secretaria / Importado:', txt)
        self.assertIn('--- DETALHAMENTO DE PAGAMENTOS PIX CONFIRMADOS ---', txt)
        self.assertIn('Carlos Eduardo', txt)
        self.assertIn('--- TRILHA DE AUDITORIA E MOVIMENTAÇÃO (HISTÓRICO) ---', txt)

    def test_gerar_excel_missa(self):
        p_pago = Pagamento.objects.create(missa=self.missa, forma='dinheiro', status='pago', valor_total=3.00, valor_recebido=3.00)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Santa Teresinha', tipo='honra', pagamento=p_pago)

        buffer = gerar_excel_missa(self.missa)
        wb = load_workbook(buffer)
        self.assertIn('Intenções da Missa', wb.sheetnames)
        self.assertIn('Fechamento de Caixa', wb.sheetnames)

        response = self.client.get(reverse('baixar_excel', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response['Content-Type'],
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    def test_gerar_pdf_missa(self):
        p_pago = Pagamento.objects.create(missa=self.missa, forma='dinheiro', status='pago', valor_total=3.00, valor_recebido=3.00)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='São José', tipo='honra', pagamento=p_pago)

        buffer = gerar_pdf_missa(self.missa)
        conteudo_bytes = buffer.getvalue()
        self.assertTrue(len(conteudo_bytes) > 1000)
        self.assertTrue(conteudo_bytes.startswith(b'%PDF'))

        response = self.client.get(reverse('baixar_pdf', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response['Content-Type'], 'application/pdf')
        self.assertTrue(response.get('Content-Disposition').endswith('.pdf"'))

    def test_asterisco_primeira_intencao_sessao_docx(self):
        # 1 intenção da secretaria
        p_sec = Pagamento.objects.create(missa=self.missa, forma='secretaria', status='pago', valor_total=3.00, valor_recebido=3.00)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Ana Secretaria', tipo='honra', pagamento=p_sec)

        # 2 intenções da sessão
        p_ses = Pagamento.objects.create(missa=self.missa, forma='dinheiro', status='pago', valor_total=6.00, valor_recebido=6.00)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Bruno Sessao Um', tipo='honra', pagamento=p_ses)
        IntencaoMissa.objects.create(missa=self.missa, nome_intencao='Claudio Sessao Dois', tipo='honra', pagamento=p_ses)

        buffer = gerar_docx_missa(self.missa)
        doc = DocxDocument(buffer)

        textos_tabela = []
        for t in doc.tables:
            for r in t.rows:
                for c in r.cells:
                    for p in c.paragraphs:
                        if p.text.strip():
                            textos_tabela.append(p.text.strip())

        # Primeira intenção da sessão deve ter '*'
        self.assertIn('Bruno Sessao Um *', textos_tabela)
        # Segunda intenção da sessão NÃO deve ter '*'
        self.assertIn('Claudio Sessao Dois', textos_tabela)
        self.assertNotIn('Claudio Sessao Dois *', textos_tabela)
        # Secretaria NÃO deve ter '*'
        self.assertIn('Ana Secretaria', textos_tabela)
        self.assertNotIn('Ana Secretaria *', textos_tabela)

    def test_importacao_docx_com_asterisco(self):
        import io
        from docx import Document

        doc = Document()
        doc.add_paragraph("Intenções de 15/11/2026 - Missa das 19h")
        t = doc.add_table(rows=5, cols=1)
        t.rows[0].cells[0].text = "HONRA E LOUVOR:"
        t.rows[1].cells[0].text = "Maria Aparecida Secretaria"
        t.rows[2].cells[0].text = "Jose Balcao Um *"
        t.rows[3].cells[0].text = "Antonio Balcao Dois"
        t.rows[4].cells[0].text = "Fim"

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)

        missa_res, qtd, criada = importar_docx_para_missa(buf)
        self.assertEqual(qtd, 3)

        # Secretaria
        self.assertEqual(missa_res.intencoes_secretaria_count, 1)
        it_sec = missa_res.intencoes.filter(nome_intencao__contains='Maria Aparecida').first()
        self.assertIsNotNone(it_sec)
        self.assertEqual(it_sec.pagamento.forma, 'secretaria')

        # Sessão (identificadas a partir do asterisco)
        self.assertEqual(missa_res.intencoes_sessao_count, 2)
        it_ses1 = missa_res.intencoes.filter(nome_intencao__contains='Jose Balcao Um').first()
        it_ses2 = missa_res.intencoes.filter(nome_intencao__contains='Antonio Balcao Dois').first()
        self.assertIsNotNone(it_ses1)
        self.assertIsNotNone(it_ses2)
        self.assertEqual(it_ses1.pagamento.forma, 'dinheiro')
        self.assertEqual(it_ses2.pagamento.forma, 'dinheiro')
        # O asterisco deve ter sido removido do nome
        self.assertNotIn('*', it_ses1.nome_intencao)
        self.assertEqual(it_ses1.nome_intencao, 'Jose Balcao Um')

    def test_assets_100_offline_sem_cdn(self):
        from django.conf import settings

        rotas = [
            reverse('painel_missas'),
            reverse('detalhes_missa', kwargs={'missa_id': self.missa.id}),
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            reverse('caixa_missa', kwargs={'missa_id': self.missa.id}),
        ]
        for url in rotas:
            res = self.client.get(url)
            self.assertEqual(res.status_code, 200)
            html = res.content.decode('utf-8')
            self.assertNotIn('cdn.jsdelivr.net', html)
            self.assertNotIn('fonts.googleapis.com', html)
            self.assertNotIn('css/fonts.css', html)
            self.assertNotIn('bi-book-half', html)
            self.assertIn('tema_catedral.css', html)
            self.assertIn('bootstrap.min.css', html)
            self.assertIn('aureola-sobre-i', html)
            self.assertIn('Rafael Alves Faria', html)
            self.assertIn('@rafa_16.dev', html)
            self.assertIn('github.com/rafa16w34', html)
            self.assertIn('2025', html)

        res_login = Client().get(reverse('entrar'))
        self.assertEqual(res_login.status_code, 200)
        html_login = res_login.content.decode('utf-8')
        self.assertNotIn('cdn.jsdelivr.net', html_login)
        self.assertIn('tema_catedral.css', html_login)

        arquivos_estaticos = [
            'vendor/bootstrap/bootstrap.min.css',
            'vendor/bootstrap/bootstrap.bundle.min.js',
            'vendor/bootstrap-icons/bootstrap-icons.min.css',
            'vendor/bootstrap-icons/fonts/bootstrap-icons.woff2',
            'vendor/bootstrap-icons/fonts/bootstrap-icons.woff',
            'css/tema_catedral.css',
        ]
        for rel_path in arquivos_estaticos:
            full_path = os.path.join(settings.BASE_DIR, 'static', rel_path)
            self.assertTrue(os.path.exists(full_path), f"Arquivo estático ausente: {rel_path}")
            self.assertGreater(os.path.getsize(full_path), 0, f"Arquivo estático vazio: {rel_path}")

    def test_novos_icones_monocromaticos_categorias(self):
        p_pago = Pagamento.objects.create(
            missa=self.missa, forma='dinheiro', status='pago', valor_total=3.00, valor_recebido=3.00
        )
        IntencaoMissa.objects.create(
            missa=self.missa, nome_intencao='Teste Icones', tipo='acao_gracas', pagamento=p_pago
        )
        res = self.client.get(reverse('detalhes_missa', kwargs={'missa_id': self.missa.id}))
        self.assertEqual(res.status_code, 200)
        html = res.content.decode('utf-8')

        for chave in ('acao_gracas', 'intencao', 'setimo', 'falecido'):
            marcador = f'data-icone-categoria="{chave}"'
            self.assertIn(marcador, html)
            trecho = html.split(marcador, 1)[1].split('</span>', 1)[0]
            self.assertIn('<svg', trecho)
            self.assertIn('currentColor', trecho)

    def test_compatibilidade_sintaxe_python38(self):
        import ast
        from django.conf import settings

        base = settings.BASE_DIR
        arquivos_py = [
            os.path.join(base, 'manage.py'),
            os.path.join(base, 'run_server.py'),
        ]
        for pasta in ('core', 'intencoes'):
            for raiz, _, nomes in os.walk(os.path.join(base, pasta)):
                if '__pycache__' in raiz:
                    continue
                for nome in nomes:
                    if nome.endswith('.py'):
                        arquivos_py.append(os.path.join(raiz, nome))

        self.assertGreater(len(arquivos_py), 10)
        for caminho in arquivos_py:
            with open(caminho, 'r', encoding='utf-8') as f:
                codigo = f.read()
            ast.parse(codigo, filename=caminho, feature_version=(3, 8))

    def test_seguranca_settings_e_secret_key(self):
        import tempfile
        from django.conf import settings
        from core.settings import _carregar_ou_gerar_secret_key

        with tempfile.TemporaryDirectory() as tmp_dir:
            chave_1 = _carregar_ou_gerar_secret_key(tmp_dir)
            self.assertTrue(len(chave_1) >= 40)
            self.assertTrue(os.path.exists(os.path.join(tmp_dir, '.secret_key')))
            chave_2 = _carregar_ou_gerar_secret_key(tmp_dir)
            self.assertEqual(chave_1, chave_2)

        self.assertEqual(settings.DEFAULT_AUTO_FIELD, 'django.db.models.BigAutoField')
        self.assertIn('whitenoise.middleware.WhiteNoiseMiddleware', settings.MIDDLEWARE)
        self.assertTrue(settings.SESSION_EXPIRE_AT_BROWSER_CLOSE)
        self.assertEqual(settings.SESSION_COOKIE_AGE, 1800)
        self.assertTrue(settings.SESSION_COOKIE_HTTPONLY)

    def test_sqlite_wal_mode_em_arquivo(self):
        import contextlib
        import sqlite3
        import tempfile
        from types import SimpleNamespace
        from intencoes.apps import configurar_pragmas_sqlite

        with tempfile.TemporaryDirectory() as tmp_dir:
            db_file = os.path.join(tmp_dir, 'teste_wal.sqlite3')
            conn = sqlite3.connect(db_file)
            try:
                wrapper = SimpleNamespace(
                    vendor='sqlite',
                    settings_dict={'NAME': db_file},
                    cursor=lambda: contextlib.closing(conn.cursor()),
                )
                configurar_pragmas_sqlite(sender=None, connection=wrapper)
                modo = conn.execute('PRAGMA journal_mode;').fetchone()[0]
                fk = conn.execute('PRAGMA foreign_keys;').fetchone()[0]
                self.assertEqual(modo.lower(), 'wal')
                self.assertEqual(fk, 1)
            finally:
                conn.close()

    def test_backup_sqlite_rotacao_e_diario(self):
        import json
        import sqlite3
        import tempfile
        import time as py_time
        import zipfile
        from intencoes.backup_service import criar_backup_sqlite, garantir_backup_diario, listar_backups

        with tempfile.TemporaryDirectory() as tmp_dir:
            db_file = os.path.join(tmp_dir, 'origem.sqlite3')
            bkp_dir = os.path.join(tmp_dir, 'backups')

            conn = sqlite3.connect(db_file)
            conn.execute('CREATE TABLE teste_bkp (id INTEGER PRIMARY KEY, nome TEXT);')
            conn.execute("INSERT INTO teste_bkp (nome) VALUES ('Catedral');")
            conn.commit()
            conn.close()

            # 1. Backup diário cria apenas 1 vez por dia
            bkp_diario_1 = garantir_backup_diario(origem_path=db_file, destino_dir=bkp_dir)
            bkp_diario_2 = garantir_backup_diario(origem_path=db_file, destino_dir=bkp_dir)
            self.assertIsNotNone(bkp_diario_1)
            self.assertEqual(bkp_diario_1, bkp_diario_2)
            self.assertEqual(len(listar_backups(bkp_dir)), 1)

            # Verifica integridade do zip e do banco interno
            with zipfile.ZipFile(bkp_diario_1, 'r') as zf:
                nomes = zf.namelist()
                self.assertIn('origem.sqlite3', nomes)
                self.assertIn('metadata.json', nomes)
                meta = json.loads(zf.read('metadata.json').decode('utf-8'))
                self.assertEqual(meta['motivo'], 'diario')
                zf.extract('origem.sqlite3', tmp_dir)

            conn_ext = sqlite3.connect(os.path.join(tmp_dir, 'origem.sqlite3'))
            val = conn_ext.execute('SELECT nome FROM teste_bkp;').fetchone()[0]
            conn_ext.close()
            self.assertEqual(val, 'Catedral')

            # 2. Rotação mantendo no máximo 3 backups
            for idx in range(4):
                py_time.sleep(0.02)
                criar_backup_sqlite(origem_path=db_file, destino_dir=bkp_dir, motivo=f'rot_{idx}', max_backups=3)

            self.assertEqual(len(listar_backups(bkp_dir)), 3)

    def test_pdf_fallback_erro_amigavel(self):
        from unittest.mock import patch
        from intencoes.pdf_generator import ConversorPDFIndisponivelError, gerar_pdf_missa

        p_pago = Pagamento.objects.create(
            missa=self.missa, forma='dinheiro', status='pago', valor_total=3.00, valor_recebido=3.00
        )
        IntencaoMissa.objects.create(
            missa=self.missa, nome_intencao='Teste Sem Conversor', tipo='honra', pagamento=p_pago
        )

        with patch('intencoes.pdf_generator.encontrar_libreoffice', return_value=None), \
             patch('intencoes.pdf_generator.os.name', 'posix'):
            with self.assertRaises(ConversorPDFIndisponivelError):
                gerar_pdf_missa(self.missa)

            res = self.client.get(reverse('baixar_pdf', kwargs={'missa_id': self.missa.id}), follow=True)
            self.assertEqual(res.status_code, 200)
            self.assertContains(res, 'Nenhum conversor de PDF')

    def test_bloqueio_sem_login_redireciona_para_entrar(self):
        anonimo = Client()
        res = anonimo.get(reverse('painel_missas'))
        self.assertEqual(res.status_code, 302)
        self.assertIn(reverse('entrar'), res['Location'])

        # Logout via POST redireciona para tela de login e revoga sessão
        res_sair = self.client.post(reverse('sair'))
        self.assertEqual(res_sair.status_code, 302)
        self.assertIn(reverse('entrar'), res_sair['Location'])
        res_apos = self.client.get(reverse('painel_missas'))
        self.assertEqual(res_apos.status_code, 302)
        self.assertIn(reverse('entrar'), res_apos['Location'])

    def test_primeiro_acesso_bootstrap_admin(self):
        User = get_user_model()
        User.objects.all().delete()

        anonimo = Client()
        res_get = anonimo.get(reverse('entrar'))
        self.assertEqual(res_get.status_code, 200)
        self.assertContains(res_get, 'Criar Administrador')

        res_post = anonimo.post(reverse('entrar'), {
            'username': 'rafa',
            'nome_completo': 'Rafael Alves Faria',
            'senha': 'SenhaSuperSegura123',
            'confirmar_senha': 'SenhaSuperSegura123',
        })
        self.assertRedirects(res_post, reverse('painel_missas'))
        admin_criado = User.objects.get(username='rafa')
        self.assertTrue(admin_criado.is_superuser)

        # Após existir 1 usuário, a tela /entrar/ não permite mais criar admin
        anonimo_2 = Client()
        res_login_normal = anonimo_2.get(reverse('entrar'))
        self.assertNotContains(res_login_normal, 'Criar Administrador')
        self.assertContains(res_login_normal, 'Identificação do Operador')

    def test_permissoes_voluntario_secretaria_admin(self):
        from intencoes.permissoes import GRUPO_ADMIN, GRUPO_SECRETARIA, definir_perfil_usuario

        User = get_user_model()

        # Voluntário comum NÃO acessa auditoria nem gestão de equipe
        self.assertRedirects(self.client.get(reverse('auditoria_sistema')), reverse('painel_missas'))
        self.assertRedirects(self.client.get(reverse('gestao_equipe')), reverse('painel_missas'))

        # Secretaria acessa auditoria e protege contra Path Traversal em backup, mas NÃO acessa equipe
        sec = User.objects.create_user(username='sec_teste', password='SenhaForte123')
        definir_perfil_usuario(sec, GRUPO_SECRETARIA)
        self.client.force_login(sec)
        self.assertEqual(self.client.get(reverse('auditoria_sistema')).status_code, 200)
        self.assertRedirects(self.client.get(reverse('gestao_equipe')), reverse('painel_missas'))
        res_traversal = self.client.get(reverse('baixar_backup_arquivo', kwargs={'nome_arquivo': '..db.sqlite3'}))
        self.assertEqual(res_traversal.status_code, 404)

        # Administrador acessa ambos e não pode desativar a si mesmo
        adm = User.objects.create_user(username='adm_teste', password='SenhaForte123')
        definir_perfil_usuario(adm, GRUPO_ADMIN)
        self.client.force_login(adm)
        self.assertEqual(self.client.get(reverse('auditoria_sistema')).status_code, 200)
        self.assertEqual(self.client.get(reverse('gestao_equipe')).status_code, 200)
        self.client.post(reverse('alternar_ativo_usuario', kwargs={'user_id': adm.id}))
        adm.refresh_from_db()
        self.assertTrue(adm.is_active)

    def test_vinculo_operador_e_integridade_hash_caixa(self):
        self.client.post(
            reverse('cadastrar_intencao', kwargs={'missa_id': self.missa.id}),
            {'nome_intencao': 'jose pereira', 'tipo': 'falecido'},
        )
        self.client.post(
            reverse('pagamento', kwargs={'missa_id': self.missa.id}),
            {'forma': 'dinheiro', 'valor_recebido': '3.00', 'doacao': '0.00', 'nome_pix': ''},
        )

        intencao = IntencaoMissa.objects.first()
        pagamento = Pagamento.objects.filter(status='pago').first()
        self.assertEqual(intencao.operador, self.operador)
        self.assertEqual(pagamento.operador_criacao, self.operador)
        self.assertEqual(pagamento.operador_quitacao, self.operador)

        # Cadeia íntegra
        integro, falha_id = RegistroCaixa.verificar_integridade_missa(self.missa)
        self.assertTrue(integro)
        self.assertIsNone(falha_id)

        # Simula adulteração direta no banco SQLite por fora do Django
        reg = RegistroCaixa.objects.filter(missa=self.missa).first()
        RegistroCaixa.objects.filter(pk=reg.pk).update(texto='Valor adulterado manualmente')

        integro_apos, falha_apos = RegistroCaixa.verificar_integridade_missa(self.missa)
        self.assertFalse(integro_apos)
        self.assertEqual(falha_apos, reg.pk)

    def test_criar_voluntario_pela_tela_equipe_sem_select_nativo(self):
        from django.conf import settings
        from intencoes.permissoes import GRUPO_ADMIN, GRUPO_VOLUNTARIO, definir_perfil_usuario

        User = get_user_model()
        adm = User.objects.create_user(username='adm_equipe', password='SenhaForte123')
        definir_perfil_usuario(adm, GRUPO_ADMIN)
        self.client.force_login(adm)

        res_get = self.client.get(reverse('gestao_equipe'))
        self.assertEqual(res_get.status_code, 200)
        html = res_get.content.decode('utf-8')
        self.assertNotIn('<select name="perfil"', html)
        self.assertIn('type="radio"', html)
        self.assertIn('name="perfil"', html)

        res_post = self.client.post(reverse('gestao_equipe'), {
            'username': 'maria.dizimo',
            'nome_completo': 'Maria Aparecida',
            'perfil': GRUPO_VOLUNTARIO,
            'senha': 'SenhaVoluntario123',
            'confirmar_senha': 'SenhaVoluntario123',
        })
        self.assertRedirects(res_post, reverse('gestao_equipe'))
        novo = User.objects.get(username='maria.dizimo')
        self.assertTrue(novo.groups.filter(name=GRUPO_VOLUNTARIO).exists())

        css_path = os.path.join(settings.BASE_DIR, 'static', 'css', 'tema_catedral.css')
        with open(css_path, 'r', encoding='utf-8') as f:
            self.assertNotIn('background-attachment: fixed', f.read())

    def test_modo_escuro_presente_nos_templates_e_css(self):
        from django.conf import settings

        for res in (self.client.get(reverse('painel_missas')), Client().get(reverse('entrar'))):
            self.assertEqual(res.status_code, 200)
            html = res.content.decode('utf-8')
            self.assertIn('id="btn-alternar-tema"', html)
            self.assertIn('id="btn-alternar-tema-menu"', html)
            self.assertIn('alternarModoEscuro()', html)
            self.assertIn('tema_catedral_modo', html)
            self.assertIn('bi-moon-stars-fill', html)

        css_path = os.path.join(settings.BASE_DIR, 'static', 'css', 'tema_catedral.css')
        with open(css_path, 'r', encoding='utf-8') as f:
            css = f.read()
        self.assertIn('[data-bs-theme="dark"]', css)
        self.assertNotIn('background-attachment: fixed', css)


