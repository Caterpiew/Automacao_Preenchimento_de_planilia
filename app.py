from datetime import datetime
import hashlib
from io import BytesIO

import pandas as pd
import streamlit as st

from pdf_parser import parse_complete_pdf
from reconciler import finalize_reconciliation, prepare_reconciliation
from sheets_sync import (
    apply_changes_to_sheets,
    build_updated_local_excel,
    export_summary_excel,
    export_updated_sheets_as_xlsx,
    load_local_excel_data,
    load_sheet_data,
)

st.set_page_config(page_title="Conciliador de Base (v10)", layout="wide")
st.title("Conciliador de Veículos na Base, Em Andamento & Agendamentos (v10)")
st.caption(
    "Lê automaticamente a aba datada mais recente como backup intacto e gera uma nova aba com a data atual (DD/MM/AAAA)."
)

with st.sidebar:
    st.header("Configurações")
    fonte_planilha = st.radio(
        "Origem da planilha",
        options=["Google Sheets (Online)", "Arquivo Excel Local (Modo Teste)"],
        index=0,
    )
    sistema = st.selectbox("Sistema do PDF", options=["SAME", "MCK"], index=0)
    target_tab_date = st.text_input(
        "Nome da nova aba (DD/MM/AAAA)",
        value=datetime.now().strftime("%d/%m/%Y"),
        help="Padrão: data atual. A aba anterior mais recente será mantida intacta como backup.",
    )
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
    if st.button("Recarregar dados do Google Sheets"):
        st.cache_data.clear()
        st.session_state.pop("confirmed_signature", None)
        st.session_state.pop("confirmed_dups", None)
        st.session_state.pop("last_created_tab", None)

uploaded_xlsx = None
if fonte_planilha == "Arquivo Excel Local (Modo Teste)":
    uploaded_xlsx = st.file_uploader(
        "Planilha local (.xlsx)", type=["xlsx"], accept_multiple_files=False
    )

uploaded_pdf = st.file_uploader(
    "PDF completo do monitoramento", type=["pdf"], accept_multiple_files=False
)


@st.cache_data(ttl=120)
def _cached_load_sheet():
    return load_sheet_data()


if not uploaded_pdf:
    st.stop()

pdf_bytes = uploaded_pdf.getvalue()
xlsx_bytes = uploaded_xlsx.getvalue() if uploaded_xlsx else b""

try:
    if fonte_planilha == "Google Sheets (Online)":
        df_sheet, contacts, last_data_row, contact_values, source_tab, dated_tabs = _cached_load_sheet()
        st.info(
            f"Aba mais recente lida (será mantida intacta como backup): **`{source_tab}`** | "
            f"Nova aba a ser criada: **`{target_tab_date.strip()}`**"
            + (f" | Histórico de abas datadas: {', '.join(dated_tabs)}" if dated_tabs else "")
        )
    else:
        if not uploaded_xlsx:
            st.info("Envie também o arquivo .xlsx local para executar a conciliação.")
            st.stop()
        df_sheet, contacts, last_data_row, contact_values, source_tab = load_local_excel_data(xlsx_bytes)
        st.info(
            f"Aba lida no arquivo local: **`{source_tab}`** | "
            f"Nova aba a ser criada no download: **`{target_tab_date.strip()}`**"
        )
except Exception as e:
    st.error(f"Erro ao carregar a planilha: {e}")
    st.stop()

contacts_hash = hashlib.md5(str(sorted(contacts.items())).encode("utf-8")).hexdigest()
sig_raw = (
    hashlib.md5(pdf_bytes).hexdigest()
    + hashlib.md5(xlsx_bytes).hexdigest()
    + f"|v10|{fonte_planilha}|{source_tab}|{sistema}|{include_blank_sistema}|{len(df_sheet)}|{contacts_hash}|{target_tab_date.strip()}"
)

if st.session_state.get("active_context_sig") != sig_raw:
    st.session_state["active_context_sig"] = sig_raw
    st.session_state.pop("last_created_tab", None)

report = parse_complete_pdf(BytesIO(pdf_bytes), known_associations=set(contacts.keys()))

if report.detected_sistema_hint and report.detected_sistema_hint != sistema:
    st.warning(
        f"O PDF parece ser do portal **{report.detected_sistema_hint}**, "
        f"mas o sistema selecionado na barra lateral é **{sistema}**."
    )

prepared = prepare_reconciliation(
    df_sheet=df_sheet,
    report=report,
    sistema=sistema,
    known_contacts=contacts,
    include_blank_sistema=include_blank_sistema,
)

c1, c2, c3, c4, c5, c6, c7, c8 = st.columns(8)
c1.metric("Linhas aba anterior", prepared.stats["planilha_linhas"])
c2.metric("Excluídas (já retiradas)", prepared.stats["retiradas_anteriores_excluidas"])
c3.metric("Base (únicas)", prepared.stats["pdf_base_unicas"])
c4.metric("Em Andamento", prepared.stats["pdf_em_andamento_reboque"])
c5.metric("Agendados", prepared.stats["pdf_agendados_reboque"])
c6.metric("Ignorados (≠Reboque)", prepared.stats["pdf_ignorados_nao_reboque"])
c7.metric("Placas duplicadas", prepared.stats["placas_com_duplicidade"])
c8.metric("Novas saídas", prepared.stats["saidas"])

if prepared.alertas_gerais or not prepared.ignorados_nao_reboque.empty:
    with st.expander(
        f"Auditoria: Serviços ignorados (≠ REBOQUE) e alertas gerais "
        f"({len(prepared.ignorados_nao_reboque)} ignorados | {len(prepared.alertas_gerais)} alertas)",
        expanded=False,
    ):
        for alerta in prepared.alertas_gerais:
            st.info(alerta)
        if not prepared.ignorados_nao_reboque.empty:
            st.caption("Registros ignorados porque o campo 'Serviço' no PDF não é 'REBOQUE':")
            st.dataframe(prepared.ignorados_nao_reboque, use_container_width=True, hide_index=True)

st.divider()

# ==============================================================================
# PASSO 1 — CONFERÊNCIA OBRIGATÓRIA DE DUPLICIDADES
# ==============================================================================
st.subheader("Passo 1 — Conferência de Duplicidades (Serviço = REBOQUE)")

has_dups = not prepared.duplicidades_conferencia.empty

if has_dups:
    st.warning(
        f"**Atenção: {prepared.stats['placas_com_duplicidade']} placa(s) com duplicidade detectada(s)** "
        f"({prepared.stats['ocorrencias_duplicadas']} ocorrências). "
        "Marque abaixo quais ocorrências devem entrar na planilha e clique em **OK**. "
        "Se marcar duas ou mais caixas da mesma placa, **todas** serão registradas."
    )

    with st.expander(
        f"Detalhes dos alertas de duplicidade ({len(prepared.alertas_duplicidade)})",
        expanded=True,
    ):
        for msg in prepared.alertas_duplicidade:
            st.warning(msg)

    with st.form("form_conferencia_duplicidades"):
        edited_dups = st.data_editor(
            prepared.duplicidades_conferencia,
            key=f"dups_editor_{sig_raw}",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Incluir na planilha": st.column_config.CheckboxColumn(
                    "Incluir na planilha",
                    help="Marque para incluir/aplicar esta ocorrência. Marcar 2+ caixas da mesma placa registra todas.",
                    default=False,
                ),
                "Status a aplicar": st.column_config.SelectboxColumn(
                    "Status a aplicar",
                    options=["Está na base", "Retirada agendada", "Retirado da base"],
                    required=True,
                ),
                "Ação": st.column_config.SelectboxColumn(
                    "Ação",
                    options=["Inserir nova linha", "Atualizar linha existente"],
                    required=True,
                ),
            },
            disabled=[
                "Tipo de duplicidade",
                "Seção PDF",
                "Serviço",
                "Protocolo",
                "Placa",
                "Associação",
                "Linha existente",
                "Situação atual na planilha",
                "Data/Hora Serviço",
                "e-mail (prévia)",
            ],
        )

        ok_clicked = st.form_submit_button(
            "OK — Confirmar conferência de duplicidades e gerar planilha",
            type="primary",
        )
        if ok_clicked:
            st.session_state["confirmed_signature"] = sig_raw
            st.session_state["confirmed_dups"] = edited_dups.copy()
else:
    st.success(
        "Nenhuma duplicidade detectada (nem repetida em Veículos na Base, "
        "nem sobreposta entre Em Andamento/Agendados e Veículos na Base)."
    )
    if st.button("OK — Gerar planilha atualizada", type="primary"):
        st.session_state["confirmed_signature"] = sig_raw
        st.session_state["confirmed_dups"] = pd.DataFrame()

if st.session_state.get("confirmed_signature") != sig_raw:
    st.info(
        "Clique no botão **OK** acima após revisar as duplicidades para liberar a planilha gerada e os downloads."
    )
    st.stop()

# ==============================================================================
# PASSO 2 — PLANILHA GERADA APÓS O OK DO USUÁRIO
# ==============================================================================
confirmed_dups_df = st.session_state.get("confirmed_dups", pd.DataFrame())
final = finalize_reconciliation(
    prepared=prepared,
    confirmed_dups=confirmed_dups_df,
    sistema=sistema,
)

st.divider()
st.subheader("Passo 2 — Resultado Consolidado (Pós-Conferência)")

m1, m2, m3 = st.columns(3)
m1.metric("Novas linhas a inserir", len(final.novas_entradas))
m2.metric("Linhas a marcar como 'Retirado da base'", len(final.saidas))
m3.metric("Veículos com 'Retirada agendada'", len(final.agendados_todos))

tab1, tab2, tab3 = st.tabs(
    [
        f"Novas Entradas ({len(final.novas_entradas)})",
        f"Retirados da Base ({len(final.saidas)})",
        f"Retiradas Agendadas / Em Andamento ({len(final.agendados_todos)})",
    ]
)

with tab1:
    if final.novas_entradas.empty:
        st.info("Nenhuma placa nova a inserir.")
        edited_novas = final.novas_entradas
    else:
        edited_novas = st.data_editor(
            final.novas_entradas,
            key=f"novas_editor_{sig_raw}",
            use_container_width=True,
            hide_index=True,
        )

with tab2:
    if final.saidas.empty:
        st.info("Nenhuma saída detectada.")
        edited_saidas = final.saidas
    else:
        edited_saidas = st.data_editor(
            final.saidas,
            key=f"saidas_editor_{sig_raw}",
            use_container_width=True,
            hide_index=True,
        )

with tab3:
    if final.agendados_todos.empty:
        st.info("Nenhuma placa marcada como Retirada agendada.")
    else:
        st.dataframe(final.agendados_todos, use_container_width=True, hide_index=True)

    if not final.agendados_existentes.empty:
        st.caption("Linhas existentes que terão o Status atualizado:")
        edited_agend_exist = st.data_editor(
            final.agendados_existentes,
            key=f"agend_editor_{sig_raw}",
            use_container_width=True,
            hide_index=True,
        )
    else:
        edited_agend_exist = final.agendados_existentes

st.divider()

timestamp = datetime.now().strftime("%Y%m%d_%H%M")
summary_bytes = export_summary_excel(
    df_novas=edited_novas,
    df_saidas=edited_saidas,
    df_agend_todos=final.agendados_todos,
    df_dups=final.duplicidades_decididas,
    df_ign=final.ignorados_nao_reboque,
    alertas=final.alertas_todos,
)

if fonte_planilha == "Arquivo Excel Local (Modo Teste)":
    full_xlsx_bytes = build_updated_local_excel(
        original_xlsx_bytes=xlsx_bytes,
        df_novas=edited_novas,
        df_saidas=edited_saidas,
        df_agend_exist=edited_agend_exist,
        last_data_row=last_data_row,
        situacao_default_else=situacao_padrao,
        updated_contact_values=contact_values,
        target_tab_date=target_tab_date.strip(),
    )
    col_a, col_b = st.columns(2)
    with col_a:
        st.download_button(
            label="Baixar Planilha Completa Atualizada (.xlsx)",
            data=full_xlsx_bytes,
            file_name=f"PlanilhaAtualizada_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    with col_b:
        st.download_button(
            label="Baixar Resumo da Conciliação e Duplicidades (.xlsx)",
            data=summary_bytes,
            file_name=f"Resumo_Conciliacao_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
else:
    allow_write = True
    if prepared.anomaly_triggered:
        st.error(prepared.anomaly_reason)
        allow_write = st.checkbox(
            "Revisei os dados e confirmo que desejo aplicar mesmo assim."
        )

    col_a, col_b = st.columns(2)
    with col_a:
        if st.button(
            f"Criar nova aba '{target_tab_date.strip()}' no Google Sheets",
            type="primary",
            disabled=not allow_write,
        ):
            try:
                with st.spinner(
                    f"Mantendo '{source_tab}' intacta como backup e criando '{target_tab_date.strip()}'..."
                ):
                    summary = apply_changes_to_sheets(
                        df_novas=edited_novas,
                        df_saidas=edited_saidas,
                        df_agend_exist=edited_agend_exist,
                        last_data_row=last_data_row,
                        situacao_default_else=situacao_padrao,
                        target_tab_date=target_tab_date.strip(),
                    )
                st.cache_data.clear()
                st.session_state.pop("confirmed_signature", None)
                st.session_state["last_created_tab"] = summary["new_tab"]
                if summary.get("table_expanded") and summary.get("table_renamed"):
                    tbl_status = f"Tabela '{summary.get('table_name')}' renomeada e expandida até a última linha"
                elif summary.get("table_expanded"):
                    tbl_status = summary.get("table_note") or "Tabela expandida até a última linha"
                else:
                    tbl_status = summary.get("table_note") or "Intervalo revisado"
                st.success(
                    f"Concluído! Aba `{summary['backup_tab']}` mantida intacta como backup | "
                    f"Nova aba criada: `{summary['new_tab']}` | "
                    f"Já retiradas não transportadas: {summary['removed_prev_retired']} | "
                    f"Novas: {summary['novas']} | Novas saídas: {summary['saidas']} | "
                    f"Agendadas (linhas existentes): {summary['agendados_existentes']} | {tbl_status}"
                )
            except Exception as e:
                st.error(f"Erro ao criar aba no Google Sheets: {e}")
    with col_b:
        st.download_button(
            label="Baixar Resumo da Conciliação e Duplicidades (.xlsx)",
            data=summary_bytes,
            file_name=f"Resumo_Conciliacao_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.caption(
        "Para baixar a planilha completa atualizada (com a aba Contatos_Associacoes sincronizada, "
        "fórmulas preservadas e quebra de texto na coluna Situação):"
    )
    if st.button("Preparar download da Planilha Completa Atualizada (.xlsx)"):
        with st.spinner("Gerando .xlsx completo a partir da aba mais recente do Google Sheets..."):
            online_xlsx_bytes = export_updated_sheets_as_xlsx(
                tab_name=st.session_state.get("last_created_tab")
            )
        st.download_button(
            label="Baixar Planilha Completa Atualizada (.xlsx)",
            data=online_xlsx_bytes,
            file_name=f"Controle_de_Base_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
