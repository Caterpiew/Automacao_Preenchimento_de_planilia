# v9

Correções de tabela, filtros e controle de sessão.

## O que mudou
- Limpeza de `basicFilter` solto antes de expandir o intervalo da tabela nativa no Google Sheets.
- Clonagem e expansão da tabela nativa ao duplicar aba no modo Excel local (`.xlsx`).
- Reset automático de `last_created_tab` ao trocar de arquivo ou data na barra lateral.

## Como rodar
```bash
pip install -r requirements.txt
streamlit run app.py
```
