# v3

Atualização com leitura mais robusta de PDF e separação clara por seções.

## O que mudou
- Leitura separada de Serviços Em Andamento, Serviços Agendados e Veículos na Base.
- Filtro estrito para considerar apenas registros com Serviço = REBOQUE.
- Conferência de duplicidades em tela antes de gerar a planilha final.

## Como rodar
```bash
pip install -r requirements.txt
streamlit run app.py
```
