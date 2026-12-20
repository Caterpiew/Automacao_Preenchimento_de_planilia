# Changelog

Todas as mudanças relevantes do conciliador de base estão documentadas neste arquivo, em ordem decrescente de versão.

---

## [v10.1.0] — Versão executável portátil (v10)
Empacotamento da v10 para execução direta no navegador com um clique, sem janela de console.

- Adicionado `launcher.py` para iniciar o Streamlit em uma porta local livre (a partir da `8501`) e abrir o navegador automaticamente.
- Adicionado `Iniciar_Conciliador.vbs` para execução sem terminal, com criação automática da `.venv` e instalação de dependências na primeira execução.
- Adicionado `Gerar_Executavel_Portatil.bat` para gerar o pacote portátil (`ConciliadorBase.exe`) via PyInstaller para uso em máquinas Windows sem Python instalado.

---

## [v10.0.0]
Aprimoramento da manipulação de tabelas nativas, fórmulas em novas linhas e regras de reentrada.

- Renomeação e expansão automática da tabela nativa conforme a data da nova aba (`Tabela DD.MM.AA` no Google Sheets e formato compatível no Excel local), com tratamento de nomes únicos e retentativa após duplicação.
- Gravação explícita de fórmulas nas colunas de situação e contatos (`C`, `G`, `H` e `I`) para novas linhas, evitando copiar valores fixos manuais da última linha existente.
- Recálculo de fórmulas em todas as linhas válidas no modo Excel local (`.xlsx`).
- Ajuste do alerta de possível reentrada na base para considerar apenas registros com status `Retirada realizada`.

---

## [v9.0.0]
Correções em tabelas nativas, filtros e controle de sessão na interface.

- Limpeza de `basicFilter` solto antes de expandir o intervalo da tabela nativa no Google Sheets.
- Clonagem e expansão da tabela nativa ao duplicar aba no modo Excel local (`.xlsx`).
- Reset automático de `last_created_tab` ao trocar de arquivo ou data na barra lateral.

---

## [v8.0.0]
Limpeza automática da base entre abas datadas.

- Linhas marcadas como `Retirado da base` na aba anterior deixam de ser copiadas para a nova aba datada.
- Saídas detectadas no dia continuam registradas na nova aba criada com status `Retirado da base`.
- Atualização automática do intervalo da tabela nativa na nova aba gerada.

---

## [v7.0.0]
Transição para histórico por abas datadas.

- Leitura automática da aba datada mais recente (`DD/MM/AAAA`), mantendo-a intacta como backup.
- Criação de uma nova aba com a data atual para receber as alterações do dia.
- Baixa automática de veículos com status `Retirada agendada` que não aparecem mais na base.

---

## [v6.0.0]
Preservação de formatação e correções na exportação `.xlsx`.

- Quebra de texto e ajuste dinâmico de altura na coluna `Situação` (`C`).
- Sincronização da aba de contatos (`Contatos_Associacoes`) na planilha exportada.
- Correção de fórmulas quebradas (`__xludf.DUMMYFUNCTION`) ao baixar o arquivo `.xlsx`.

---

## [v5.0.0]
Melhorias na conferência de duplicidades e na tela de revisão.

- Alerta de duplicidade restrito a repetições em `Veículos na Base` e sobreposições com `Em Andamento` ou `Agendados`.
- Permissão para marcar duas ou mais ocorrências da mesma placa durante a conferência.
- Remoção da coluna `Prestador` da tela de revisão.

---

## [v4.0.0]
Ajustes nas regras de conciliação e suporte a modo local offline.

- Seções `Pendentes` e `Acionados` passam a ser ignoradas na leitura do PDF.
- Normalização de placas e nomes de associações a partir da aba `Contatos_Associacoes`.
- Suporte ao modo local enviando um arquivo `.xlsx` diretamente, sem depender de conexão com o Google Sheets.

---

## [v3.0.0]
Leitura estruturada de PDF por seções e conferência de duplicidades.

- Separação explícita de `Serviços Em Andamento`, `Serviços Agendados` e `Veículos na Base`.
- Filtro estrito para considerar apenas registros cujo serviço seja `REBOQUE`.
- Tela de conferência de duplicidades antes da geração/gravação da planilha final.

---

## [v2.0.0]
Consolidação da aplicação em Python e Streamlit com integração ao Google Sheets.

- Extração de placas, associações e datas a partir do relatório PDF do portal de monitoramento.
- Identificação de novas entradas e saídas comparando o PDF com a aba principal da planilha.
- Preservação de fórmulas existentes e exportação do resumo em Excel.

---

## [v1.0.0]
Protótipo inicial do conciliador de base em Python.

- Leitura básica de placas e nomes de associação a partir do relatório PDF.
- Conferência inicial contra a planilha base antes da separação por seções.
- Geração de saída simplificada para revisão manual.
