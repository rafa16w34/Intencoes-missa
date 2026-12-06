# Memória do Projeto — Sistema de Intenções de Missa

**Paróquia / Local:** Catedral do Divino Espírito Santo — Divinópolis/MG  
**Branch principal de desenvolvimento web:** `Django`  
**Valor unitário padrão por intenção:** `R$ 3,00` (`VALOR_UNITARIO_INTENCAO = 3` em `intencoes/models.py`)

---

## 1. Visão Geral e Motivação da Migração

O sistema nasceu como uma aplicação inteiramente de terminal (`terminal_legado/`, originalmente `src/`) para agilizar a marcação de intenções no balcão antes das missas, controlar dinheiro/Pix e gerar a folha oficial da diocese.

A migração para **Django** foi feita para:
- Tornar o uso acessível a secretárias e voluntários leigos via navegador;
- Permitir gerenciar várias missas (datas e horários) simultaneamente sem depender de um único arquivo por vez;
- Garantir persistência em banco de dados (`SQLite`), auditoria de caixa e geração sob demanda de Word, PDF, Excel e TXT.

---

## 2. Arquitetura e Organização de Pastas

- `core/`: Configurações globais do Django (`settings.py`, `urls.py`, `wsgi.py`).
  - `LANGUAGE_CODE = 'pt-br'`, `TIME_ZONE = 'America/Sao_Paulo'`.
  - Seleção dinâmica do banco via variável de ambiente `DJANGO_DB` (padrão: `db.sqlite3`).
- `intencoes/`: App principal com modelos, formulários, views, templates, testes e módulos de exportação/importação.
  - `models.py`: `Missa`, `Pagamento`, `IntencaoMissa`, `RegistroCaixa`.
  - `docx_generator.py`: Gera a folha oficial `.docx` no padrão da Mitra Diocesana.
  - `pdf_generator.py`: Converte o `.docx` gerado para `.pdf` via LibreOffice headless (`writer_pdf_Export`), mantendo a formatação idêntica ao Word.
  - `excel_generator.py`: Gera `.xlsx` com duas abas (`Intenções da Missa` em 4 colunas e `Fechamento de Caixa`).
  - `docx_importer.py`: Lê `.docx` da secretaria, identifica data/horário automaticamente, cria a missa se não existir e importa os itens.
- `static/img/`: Brasões oficiais (`logo_diocese.jpg` e `logo_cated.jpg`) usados no cabeçalho do Word/PDF.
- `templates/`: Template base (`base.html`) com navbar limpa e menu lateral retrátil (offcanvas).
- `scripts/`: Scripts `.sh` e `.bat` para ambiente oficial, modo de testes e limpeza do banco de testes.
- `iniciar.sh` / `iniciar.bat`: Atalhos na raiz para abrir rapidamente o sistema oficial.
- `exemplo/`: Contém `intencoes.docx` para demonstração e testes de importação.
- `terminal_legado/`: Código histórico original de terminal preservado apenas para consulta.

---

## 3. Regras de Negócio e Decisões Importantes (e o "Porquê")

### A. Painel Inicial em Cards + Timers Coloridos + Bloqueio (+3h)
- **Como funciona:** A tela inicial (`painel_missas.html`) exibe todas as missas em cards sequenciais com contagem regressiva colorida (`Missa.status_timer`):
  - **Verde:** falta mais de 1 dia (`> 24h`);
  - **Amarelo:** faltam horas (`< 24h` e `> 10 min`);
  - **Vermelho:** faltam `<= 10 min` (alerta visual de hora de imprimir);
  - **Cinza:** missa já iniciada ou encerrada há mais de 3 horas (`esta_bloqueada = True`).
- **Por quê:** Evita confusão na escolha da missa certa na correria do balcão e impede edições acidentais em missas antigas já encerradas (mantendo apenas leitura, caixa e download de arquivos). Não há seletor para pular entre missas dentro da tela de detalhes — para trocar, volta-se ao painel.

### B. Menu da Missa, Menu Lateral e Resumo Financeiro
- **Menu lateral (offcanvas):** Botão no canto superior esquerdo (`base.html`) concentra navegação global (*Painel de Missas*, *+ Nova Missa*, *Importar DOCX*) para deixar o topo limpo.
- **Agrupamento por categoria:** Na tela da missa (`detalhes_missa.html`), as intenções ficam organizadas em dropdowns/accordions pelas 8 categorias litúrgicas oficiais (`Honra e Louvor`, `Aniversários Natalícios`, `Aniversário de Casamento`, `Ação de Graças`, `Intenções Particulares`, `Recuperação de Saúde`, `7° Dia`, `Irmãos Falecidos`).
- **Resumo abaixo das intenções + Doações separadas:** Os cards financeiros ficam abaixo da lista de intenções, com um card exclusivo para **Doações do Troco** (sem dividir espaço com o Pix).
- **Normalização de nomes:** `nome_intencao` e `nome_pix` aplicam `.strip().title()` automaticamente para padronizar iniciais maiúsculas.
- **Validação de pagamento:** Não permite concluir pagamento sem selecionar `forma` (`dinheiro` ou `pix`) nem concluir Pix sem informar `nome_pix`.

### C. Separação Estrita: Secretaria vs. Sessão (Balcão)
- **Por quê:** Intenções trazidas pela secretaria (via `.docx`) já foram pagas antecipadamente na secretaria e **não** devem somar no dinheiro/Pix do caixa da sessão do balcão.
- **Como funciona:**
  - `Missa.total_sessao` e `Missa.intencoes_sessao_count` consideram apenas pagamentos confirmados com `forma` em `['dinheiro', 'pix']`.
  - Valores com `forma='secretaria'` aparecem em painel separado (`total_secretaria` / `intencoes_secretaria_count`).

### D. Tratamento de Pagamentos Pendentes (Lotes por Pessoa)
- **Por quê:** Antes, ao sair da tela de cadastro/pagamento, a intenção ficava salva como pendente sem poder ser quitada depois e ainda saía impressa no Word. Além disso, cada fiel precisa pagar todas as suas intenções juntas, sem misturar intenções de pessoas diferentes.
- **Como funciona:**
  - Cada atendimento na sessão cria/usa um lote único (`Pagamento` com `status='pendente'`) vinculado à sessão do navegador (`lote_pendente_missa_<id>`).
  - Não é permitido sair livremente sem aviso: há um botão específico para suspender (`Suspender e Deixar Pendente`) com modal explicando as consequências.
  - Intenções com `status='pendente'` **não** entram no `.docx`/`.pdf` (`pagamento__status='pago'`) e **não** entram nos totais do caixa.
  - No menu da missa, lotes pendentes aparecem listados por pessoa com botão **Quitar Pagamento** (quita o lote inteiro de uma vez) ou opção de descarte.
  - `RegistroCaixa` grava uma linha quando o lote fica pendente e outra linha quando o pagamento é confirmado.

### E. Marcação com Asterisco (`*`) no Word e Reimportação
- **Por quê:** Caso um `.docx` gerado pelo sistema seja reimportado depois, é preciso diferenciar o que veio da secretaria do que já havia sido marcado na sessão.
- **Como funciona:**
  - Na geração (`docx_generator.py` e `excel_generator.py`), dentro de cada categoria, os itens da secretaria vêm primeiro e a **primeira intenção da sessão** recebe ` *` no final.
  - Na leitura (`docx_importer.py`), ao mudar de categoria o marcador é resetado; ao encontrar `*`, o asterisco é removido do nome e aquela intenção + todas abaixo dela (até a próxima categoria) são importadas como da sessão (`forma='dinheiro'`, `status='pago'`). As anteriores ficam como `forma='secretaria'`.

### F. Exportações Unificadas
- Botão único **"Baixar"** com dropdown para:
  - **Word (`.docx`)**
  - **PDF (`.pdf`)** — conversão idêntica ao Word via LibreOffice
  - **Planilha Excel (`.xlsx`)**
  - **Relatório de Caixa (`.txt`)** (na tela do caixa, no formato oficial paroquial com separadores de 75 `=`, contadores de dinheiro/pix/doações/secretaria, detalhamento Pix e trilha de auditoria).

---

## 4. Comandos de Referência (Copiar e Colar)

### Iniciar Sistema Oficial (`db.sqlite3`)
- **Atalho:** `./iniciar.sh` (Linux/macOS) ou `iniciar.bat` (Windows)
- **Terminal Linux/macOS:**
  ```bash
  unset DJANGO_DB && ./venv/bin/python manage.py runserver
  ```
- **Terminal Windows (CMD):**
  ```cmd
  set DJANGO_DB= && venv\Scripts\python.exe manage.py runserver
  ```

### Iniciar Modo de Testes (`db_teste.sqlite3`)
- **Atalho:** `./scripts/iniciar_teste.sh` (Linux/macOS) ou `scripts\iniciar_teste.bat` (Windows)
- **Terminal Linux/macOS:**
  ```bash
  DJANGO_DB=db_teste.sqlite3 ./venv/bin/python manage.py runserver
  ```
- **Terminal Windows (CMD):**
  ```cmd
  set DJANGO_DB=db_teste.sqlite3 && venv\Scripts\python.exe manage.py runserver
  ```

### Excluir / Zerar Banco de Testes (`db_teste.sqlite3`)
- **Atalho:** `./scripts/zerar_banco_teste.sh` (Linux/macOS) ou `scripts\zerar_banco_teste.bat` (Windows)
- **Terminal Linux/macOS:**
  ```bash
  rm -f db_teste.sqlite3 && DJANGO_DB=db_teste.sqlite3 ./venv/bin/python manage.py migrate
  ```
- **Terminal Windows (CMD):**
  ```cmd
  del db_teste.sqlite3 && set DJANGO_DB=db_teste.sqlite3 && venv\Scripts\python.exe manage.py migrate
  ```

### Rodar Suíte de Testes Automatizados
```bash
./venv/bin/python manage.py test
```

---

## 5. Próximos Passos Planejados (Backlog)

1. **Sistema de Contas / Login Local (Secretaria vs. Voluntário):**
   - Evitar dependência de internet ou de servidor ligado 24/7 (decidido trabalhar de forma desacoplada entre computador da secretaria e computador do balcão).
   - Perfis distintos para identificar quem cadastrou cada intenção/pagamento (`operador`) e separar menus/auditorias de **Secretaria** e **Sessão (Balcão)**.
2. **Exportação e Importação de Carga da Missa (`.json` + `.docx`):**
   - Permitir que a secretaria exporte um pacote estruturado ao encerrar as marcações da semana e o voluntário importe no balcão antes da missa, mantendo auditoria e totais 100% separados.
