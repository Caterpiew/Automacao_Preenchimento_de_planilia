from datetime import datetime

import streamlit as st

from pdf_parser import parse_complete_pdf
from reconciler import reconcile
from sheets_sync import (
    apply_changes_to_sheets,
    export_preview_excel,
    load_local_excel_data,
    load_sheet_data,
)

st.set_page_config(page_title="Conciliador de Base", layout="wide")
st.title("Conciliador de Veículos na Base & Agendamentos")
st.caption(
    "Envie o PDF completo do monitoramento (com Serviços Agendados + Veículos na Base expandidos)."
)

with st.sidebar:
    st.header("Configurações")
    fonte_planilha = st.radio(
        "Origem da planilha",
        options=["Google Sheets (Online)", "Arquivo Excel Local (Modo Teste)"],
        index=0,
    )
    sistema = st.selectbox("Sistema do PDF", options=["SAME", "MCK"], index=0)
    include_blank_sistema = st.checkbox(
        "Incluir linhas com 'Sistema' em branco nas saídas",
        value=False,
        help="Considera apenas associações exclusivas do sistema selecionado.",
    )
    situacao_padrao = st.selectbox(
        "Texto padrão da coluna Situação (C) para novas linhas",
        options=["", "Sem ctt"],
        format_func=lambda x: "(em branco)" if x == "" else x,
    )
    create_backup = st.checkbox("Criar aba de backup antes de gravar", value=True)
    if st.button("Recarregar dados do Google Sheets"):
        st.cache_data.clear()

uploaded_xlsx = None
if fonte_planilha == "Arquivo Excel Local (Modo Teste)":
    uploaded_xlsx = st.file_uploader(
        "Planilha local (.xlsx) para simulação", type=["xlsx"], accept_multiple_files=False
    )

uploaded_pdf = st.file_uploader(
    "PDF completo do monitoramento", type=["pdf"], accept_multiple_files=False
)


@st.cache_data(ttl=120)
def _cached_load_sheet():
    return load_sheet_data()


if uploaded_pdf:
    try:
        if fonte_planilha == "Google Sheets (Online)":
            df_sheet, contacts, last_data_row = _cached_load_sheet()
        else:
            if not uploaded_xlsx:
                st.info("Envie também o arquivo .xlsx local para executar a simulação.")
                st.stop()
            df_sheet, contacts, last_data_row = load_local_excel_data(uploaded_xlsx)
    except Exception as e:
        st.error(f"Erro ao carregar a planilha: {e}")
        st.stop()

    report = parse_complete_pdf(uploaded_pdf, known_associations=set(contacts.keys()))

    if report.detected_sistema_hint and report.detected_sistema_hint != sistema:
        st.warning(
            f"O PDF parece ser do portal **{report.detected_sistema_hint}**, "
            f"mas o sistema selecionado na barra lateral é **{sistema}**."
        )

    result = reconcile(
        df_sheet=df_sheet,
        report=report,
        sistema=sistema,
        known_contacts=contacts,
        include_blank_sistema=include_blank_sistema,
    )

    # Métricas principais
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Base no PDF (únicas)", result.stats["pdf_base_unicas"])
    c2.metric("Agendados no PDF", result.stats["pdf_agendados_veiculares"])
    c3.metric("Novas entradas", result.stats["novas_entradas"])
    c4.metric("Retirados da base", result.stats["saidas"])
    c5.metric("Retiradas agendadas", result.stats["agendados_planilha"])

    if result.alertas:
        with st.expander(f"Alertas e conferências ({len(result.alertas)})", expanded=True):
            for alerta in result.alertas:
                st.warning(alerta)

    tab1, tab2, tab3 = st.tabs(
        [
            f"Novas Entradas ({len(result.novas_entradas)})",
            f"Retirados da Base ({len(result.saidas)})",
            f"Retiradas Agendadas ({len(result.agendados_todos)})",
        ]
    )

    with tab1:
        if result.novas_entradas.empty:
            st.info("Nenhuma placa nova encontrada.")
            edited_novas = result.novas_entradas
        else:
            edited_novas = st.data_editor(
                result.novas_entradas, use_container_width=True, hide_index=True
            )

    with tab2:
        if result.saidas.empty:
            st.info("Nenhuma saída detectada.")
            edited_saidas = result.saidas
        else:
            edited_saidas = st.data_editor(
                result.saidas, use_container_width=True, hide_index=True
            )

    with tab3:
        if result.agendados_todos.empty:
            st.info("Nenhuma placa da planilha encontrada nos serviços agendados.")
            edited_agend_exist = result.agendados_existentes
        else:
            st.caption(
                "Placas marcadas como 'Nova entrada' já entram com Status = 'Retirada agendada' na Aba 1."
            )
            st.dataframe(result.agendados_todos, use_container_width=True, hide_index=True)
            if not result.agendados_existentes.empty:
                st.subheader("Linhas existentes a atualizar para 'Retirada agendada'")
                edited_agend_exist = st.data_editor(
                    result.agendados_existentes, use_container_width=True, hide_index=True
                )
            else:
                edited_agend_exist = result.agendados_existentes

    st.divider()

    # Download da prévia em Excel antes de aplicar
    preview_bytes = export_preview_excel(edited_novas, edited_saidas, result.agendados_todos)
    col_dl, col_apply = st.columns([1, 2])
    with col_dl:
        st.download_button(
            label="Baixar prévia (.xlsx)",
            data=preview_bytes,
            file_name=f"previa_conciliacao_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if fonte_planilha == "Google Sheets (Online)":
        allow_write = True
        if result.anomaly_triggered:
            st.error(result.anomaly_reason)
            allow_write = st.checkbox(
                "Revisei os dados e confirmo que desejo aplicar mesmo assim."
            )

        with col_apply:
            if st.button(
                "Aplicar alterações no Google Sheets",
                type="primary",
                disabled=not allow_write,
            ):
                with st.spinner("Gravando alterações no Google Sheets..."):
                    summary = apply_changes_to_sheets(
                        df_novas=edited_novas,
                        df_saidas=edited_saidas,
                        df_agend_exist=edited_agend_exist,
                        last_data_row=last_data_row,
                        create_backup=create_backup,
                        situacao_default_else=situacao_padrao,
                    )
                st.cache_data.clear()
                st.success(
                    f"Concluído! Novas: {summary['novas']} | "
                    f"Retiradas: {summary['saidas']} | "
                    f"Agendadas (linhas existentes): {summary['agendados_existentes']}"
                    + (
                        f" | Backup criado: `{summary['backup_tab']}`"
                        if summary["backup_tab"]
                        else ""
                    )
                )
    else:
        st.info(
            "Modo Teste (Excel Local) ativo: nenhuma alteração é enviada ao Google Sheets. "
            "Use o botão 'Baixar prévia (.xlsx)' para conferir o resultado."
        )
