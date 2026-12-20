# Conciliador Automático de Veículos na Base

Aplicação em Python e Streamlit para automatizar a conciliação entre relatórios PDF exportados do portal de monitoramento e a planilha de controle de veículos na base (via **Google Sheets** ou **Excel local `.xlsx`**).

O sistema substitui conferências manuais sujeitas a erro de digitação, quebra de fórmulas e desalinhamento de linhas por um fluxo determinístico, auditável e com travas de segurança.

---

## Principais funcionalidades

- **Leitura estruturada de PDF por seções:** processa PDFs multipágina gerados via impressão do navegador (`Ctrl+P`), removendo cabeçalhos/rodapés de página e separando automaticamente:
  - `Veículos na Base`
  - `Serviços Agendados`
  - `Serviços Em Andamento`
  - *(Seções como Pendentes e Acionados são ignoradas.)*
- **Filtro estrito por serviço:** considera apenas registros com `Serviço = REBOQUE` e lista os demais serviços descartados em uma aba de auditoria.
- **Revisão obrigatória de duplicidades (2 etapas):** bloqueia o avanço até a conferência manual sempre que uma placa aparece mais de uma vez em `Veículos na Base` ou simultaneamente na base e em `Em Andamento`/`Agendados`.
- **Trava de segurança (*Circuit Breaker*):** alerta e bloqueia gravações automáticas caso mais de `40%` dos veículos ativos de um sistema sejam marcados como saída de uma só vez (proteção contra PDF incompleto ou seleção incorreta de sistema).
- **Histórico por abas datadas (`DD/MM/AAAA`):** lê a aba datada mais recente mantendo-a intacta como backup e cria uma nova aba com a data atual para aplicar entradas, agendamentos e saídas.
- **Limpeza automática entre datas:** veículos que já estavam como `Retirado da base` na aba anterior não são transportados para a nova data; as saídas detectadas no dia atual permanecem registradas na aba de hoje.
- **Preservação de formatação e tabela nativa:** grava fórmulas explícitas para novas linhas, aplica quebra de texto e altura automática na coluna `Situação`, remove filtros soltos (`basicFilter`) e renomeia/expande a tabela nativa (`Tabela DD.MM.AA` no Google Sheets e `Tabela_DD_MM_AA` no Excel local).
- **Relatório de auditoria:** exporta um resumo `.xlsx` multiabas com novas entradas, saídas, agendamentos, duplicidades conferidas, registros ignorados e alertas.
- **Execução local com 1 clique e empacotamento portátil:** inclui lançador sem janela de console (`Iniciar_Conciliador.vbs`) e gerador de executável portátil via PyInstaller (`Gerar_Executavel_Portatil.bat`).

---

## Arquitetura do projeto

| Arquivo | Responsabilidade |
| :--- | :--- |
| `app.py` | Interface web Streamlit, controle de sessão em 2 etapas, KPIs e modos Online/Offline. |
| `pdf_parser.py` | Limpeza de texto do PDF, detecção de seções, filtro `REBOQUE` e extração de placas, protocolos, datas e tomadores. |
| `reconciler.py` | Regras de conciliação (entradas, saídas, agendamentos, reentradas), normalização e validação de duplicidades/anomalias. |
| `sheets_sync.py` | Integração com Google Sheets API (`gspread`) e Excel local (`openpyxl`), geração de fórmulas, tabelas nativas e exportação `.xlsx`. |
| `config.py` | Leitura de variáveis de ambiente, constantes operacionais (`ANOMALY_EXIT_THRESHOLD`, `ALLOWED_SERVICE`) e regras de normalização de associações. |
| `launcher.py` | Sobe o Streamlit em uma porta local livre (a partir da `8501`) e abre o navegador automaticamente. |
| `Iniciar_Conciliador.vbs` | Atalho Windows sem console; cria a `.venv` e instala dependências na primeira execução. |
| `Gerar_Executavel_Portatil.bat` | Compila a pasta portátil `dist\ConciliadorBase\` com `ConciliadorBase.exe` via PyInstaller. |

---

## Estrutura esperada da planilha

A conciliação trabalha com duas estruturas principais:

### 1. Aba principal (datada `DD/MM/AAAA` ou fallback `MAIN_WORKSHEET`)

| Coluna | Cabeçalho | Preenchimento |
| :---: | :--- | :--- |
| **A** | `Placa` | Normalizada em maiúsculas, sem espaços ou hífen. |
| **B** | `Associação` | Nome padronizado via regras de `config.py` e `Contatos_Associacoes`. |
| **C** | `Situação` | Fórmula automática para associações com retirada própria; preserva notas manuais em linhas existentes. |
| **D** | `Status` | `Está na base`, `Retirada agendada`, `Retirado da base` ou `Retirada realizada`. |
| **E** | `Sistema` | Identificador do sistema selecionado na barra lateral (`SAME` ou `MCK`). |
| **F** | `Data envio base` | Data de entrada na base (`DD/MM/AAAA`). |
| **G** | `Fazer contato` | Fórmula condicional (`Sim` / `Não`) conforme status e regras da associação. |
| **H** | `Mandar e-mail?` | Fórmula condicional (`Sim` quando `Está na base`, `Não` nos demais status). |
| **I** | `e-mail` | Fórmula `VLOOKUP` (`PROCV`) buscando o contato na aba `Contatos_Associacoes`. |

### 2. Aba de contatos (`Contatos_Associacoes`)
- **Coluna A:** nome padronizado da associação.
- **Coluna B:** e-mail(s) de contato correspondentes.

---

## Como preparar o PDF de entrada

1. No portal de monitoramento, expanda todos os blocos/accordions relevantes (`Serviços Em Andamento`, `Serviços Agendados` e `Veículos na Base`).
2. Use a impressão do navegador (`Ctrl+P` → **Salvar como PDF**) para gerar um único arquivo PDF consolidado.
3. Envie o PDF na barra lateral da aplicação.

---

## Configuração e execução

### Pré-requisitos
- **Python 3.10+** (para execução via código ou compilação do executável portátil).
- *(Opcional — apenas para modo Google Sheets)* Arquivo `credentials.json` de uma Conta de Serviço do Google Cloud com acesso de edição à planilha de destino.

### 1. Configurar variáveis de ambiente
Copie `.env.example` para `.env` na raiz do projeto e preencha conforme o seu ambiente:

```env
SPREADSHEET_ID=cole_aqui_o_id_da_sua_planilha_google
CONTACTS_WORKSHEET=Contatos_Associacoes
MAIN_WORKSHEET=01/12/2026
GOOGLE_CREDENTIALS_PATH=credentials.json
FORMULA_SEP=;
PORTAL_DOMAIN_HINT=
```

- `FORMULA_SEP`: use `;` para Google Sheets em português (`pt-BR`) ou `,` para inglês (`en-US`).
- `PORTAL_DOMAIN_HINT` *(opcional)*: trecho do domínio exibido no rodapé do PDF para sugerir automaticamente o sistema na interface.

### 2. Executar pela linha de comando
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```

### 3. Executar com 1 clique no Windows (sem terminal)
1. Garanta que `.env` e `credentials.json` estejam na mesma pasta (para o modo Google Sheets).
2. Dê duplo clique em **`Iniciar_Conciliador.vbs`**.

### 4. Gerar executável portátil (para PCs sem Python)
1. Execute **`Gerar_Executavel_Portatil.bat`**.
2. O pacote será gerado em `dist\ConciliadorBase\` contendo `ConciliadorBase.exe`.
3. Copie `.env` e `credentials.json` apenas no ambiente local/interno de uso e execute `ConciliadorBase.exe`.

### 5. Testar com o kit de demonstração (`examples/`)
Quem baixar o projeto sem possuir uma planilha pronta pode testar imediatamente no modo **Arquivo Excel Local (Modo Teste)** usando os arquivos sintéticos em `examples/`:

- **`examples/modelo_planilha.xlsx`:** planilha modelo já estruturada com as colunas `A`–`I`, tabela nativa, fórmulas e a aba `Contatos_Associacoes` preenchida com dados fictícios.
- **`examples/exemplo_relatorio.pdf`:** relatório PDF sintético (placas `AAA0A01`–`EEE4E05` e associações fictícias) que exercita novas entradas, saídas, agendamentos, revisão de duplicidades e descarte de serviço não-`REBOQUE`.

---

## Segurança e aviso sobre dados fictícios

- **Todos os nomes de associações, contatos, e-mails, placas, protocolos e demais dados presentes no código (`config.py`) e nos arquivos de exemplo (`examples/`) são 100% fictícios**, com nomes substituídos propositalmente para proteger a privacidade e a integridade das empresas envolvidas. Adapte as regras de `config.py` e a aba `Contatos_Associacoes` ao seu ambiente antes de usar em produção.
- **Nunca** versione ou compartilhe `.env`, `credentials.json`, chaves privadas, PDFs operacionais ou planilhas `.xlsx`/`.csv` reais — o `.gitignore` já bloqueia esses artefatos por padrão.

---

## Observações e limitações conhecidas

- **Proteção de aba na mesma data:** no modo Google Sheets, o aplicativo impede sobrescrever uma aba já existente com a mesma data (`DD/MM/AAAA`). Para reprocessar o mesmo dia, renomeie ou remova a aba anterior primeiro.
- **PDF com accordions recolhidos:** registros que não estiverem expandidos na página no momento do `Ctrl+P` não aparecerão no texto extraído do PDF.
- **Windows SmartScreen:** executáveis gerados localmente via PyInstaller sem certificado digital podem exibir aviso do SmartScreen na primeira abertura em outro computador.

---

## Desenvolvimento assistido por IA

Este projeto foi concebido, validado em fluxo operacional real e evoluído de ponta a ponta em conjunto com o **Google Gemini**:

- **Direção técnica e validação humana:** definição do problema real, levantamento das regras de negócio, construção da planilha e depuração de fórmulas, testes em cenários reais de conciliação, identificação de casos de borda em PDFs e planilhas, revisão, sanitização, organização do histórico de publicação e validação do empacotamento.
- **Colaboração com Gemini (*pair programming*):** estruturação modular em Python/Streamlit, evolução iterativa (`v1` a `v10`), integração com a API do Google Sheets (tabelas nativas, filtros, clonagem `.xlsx`), scripts de empacotamento portátil e organização da documentação.

---

## Histórico de versões

Acompanhe a evolução completa do projeto (`v1.0.0` até `v10.0.0` e a versão portátil `v10.1.0`) no [CHANGELOG.md](CHANGELOG.md) ou na aba [Releases](https://github.com/Caterpiew/conciliador-automatico-veiculos-base/releases).
