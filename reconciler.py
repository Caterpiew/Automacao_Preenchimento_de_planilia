from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd

from config import ANOMALY_EXIT_THRESHOLD
from pdf_parser import BaseRecord, ParsedReport, ScheduledRecord, normalize_plate


@dataclass
class PreparedReconciliation:
    """Resultado da Fase 1 (antes da confirmação de duplicidades pelo usuário)."""

    duplicidades_conferencia: pd.DataFrame
    novas_sem_duplicidade: pd.DataFrame
    saidas: pd.DataFrame
    agendados_existentes_sem_dup: pd.DataFrame
    alertas_duplicidade: list[str] = field(default_factory=list)
    alertas_gerais: list[str] = field(default_factory=list)
    anomaly_triggered: bool = False
    anomaly_reason: str = ""
    stats: dict[str, int] = field(default_factory=dict)


@dataclass
class FinalReconciliation:
    """Resultado consolidado da Fase 2 (após o OK do usuário na conferência de duplicidades)."""

    novas_entradas: pd.DataFrame
    saidas: pd.DataFrame
    agendados_existentes: pd.DataFrame
    agendados_todos: pd.DataFrame
    duplicidades_decididas: pd.DataFrame
    alertas_todos: list[str] = field(default_factory=list)


def _parse_br_date(date_str: str) -> datetime:
    try:
        return datetime.strptime(str(date_str).strip(), "%d/%m/%Y")
    except ValueError:
        return datetime.max


def _parse_br_datetime(dt_str: str) -> datetime:
    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(dt_str).strip(), fmt)
        except ValueError:
            continue
    return datetime.max


def _ensure_sheet_columns(df_sheet: pd.DataFrame) -> pd.DataFrame:
    required = ["Placa", "Associação", "Situação", "Status", "Sistema", "Data envio base", "excel_row"]
    if df_sheet is None or df_sheet.empty:
        return pd.DataFrame(columns=required)
    df = df_sheet.copy()
    for col in required:
        if col not in df.columns:
            df[col] = ""
    return df


def prepare_reconciliation(
    df_sheet: pd.DataFrame,
    report: ParsedReport,
    sistema: str,
    known_contacts: dict[str, str],
    include_blank_sistema: bool = False,
) -> PreparedReconciliation:
    """
    Fase 1: Analisa o PDF completo contra a planilha atual, separa todas as placas com
    duplicidade (mesma aba OU Serviços Agendados + Veículos na Base) para conferência manual
    e calcula as demais entradas/saídas.
    """
    alertas_duplicidade: list[str] = []
    alertas_gerais: list[str] = []

    if report.unparsed_blocks:
        alertas_gerais.append(
            f"{len(report.unparsed_blocks)} bloco(s) do PDF não puderam ser lidos completamente: "
            + ", ".join(report.unparsed_blocks[:10])
        )

    # 1. Normaliza planilha atual (suporta planilha 100% vazia)
    df = _ensure_sheet_columns(df_sheet)
    df["placa_norm"] = df["Placa"].fillna("").astype(str).map(normalize_plate)
    df["assoc_norm"] = df["Associação"].fillna("").astype(str).str.strip().str.upper()
    df["status_norm"] = df["Status"].fillna("").astype(str).str.strip()
    df["sistema_norm"] = df["Sistema"].fillna("").astype(str).str.strip().str.upper()

    sheet_rows_by_plate: dict[str, list[dict]] = defaultdict(list)
    for _, row in df.iterrows():
        p = row["placa_norm"]
        if p:
            sheet_rows_by_plate[p].append(row.to_dict())

    existing_plates = set(sheet_rows_by_plate.keys())

    # Alerta informativo se a própria planilha já contém placas duplicadas
    for p, rows_list in sheet_rows_by_plate.items():
        if len(rows_list) > 1:
            linhas = ", ".join(str(int(r["excel_row"])) for r in rows_list)
            alertas_gerais.append(
                f"Placa `{p}` já aparece duplicada na planilha original (linhas {linhas})."
            )

    other_sistema = "MCK" if sistema == "SAME" else "SAME"
    other_sistema_assocs = set(df.loc[df["sistema_norm"] == other_sistema, "assoc_norm"])

    # 2. Agrupa todas as ocorrências do PDF por placa (sem descartar duplicidades!)
    base_by_plate: dict[str, list[BaseRecord]] = defaultdict(list)
    for rec in sorted(report.base_records, key=lambda r: _parse_br_date(r.data_envio)):
        base_by_plate[rec.placa].append(rec)

    sched_by_plate: dict[str, list[ScheduledRecord]] = defaultdict(list)
    for srec in sorted(report.scheduled_records, key=lambda r: _parse_br_datetime(r.agendado_para)):
        sched_by_plate[srec.placa].append(srec)

    all_pdf_plates = sorted(set(base_by_plate.keys()) | set(sched_by_plate.keys()))

    # 3. Identifica TODOS os cenários de duplicidade exigidos:
    #    Cenário 1A: >= 2 ocorrências em "Veículos na Base"
    #    Cenário 1B: >= 2 ocorrências em "Serviços Agendados"
    #    Cenário 2 : >= 1 em "Serviços Agendados" E >= 1 em "Veículos na Base"
    duplicate_plates: set[str] = set()
    dup_rows: list[dict] = []

    for placa in all_pdf_plates:
        b_list = base_by_plate.get(placa, [])
        s_list = sched_by_plate.get(placa, [])

        dup_in_base = len(b_list) > 1
        dup_in_sched = len(s_list) > 1
        overlap_both = len(b_list) >= 1 and len(s_list) >= 1

        if not (dup_in_base or dup_in_sched or overlap_both):
            continue

        duplicate_plates.add(placa)

        # Monta rótulo e mensagem de alerta claros
        tipos = []
        if dup_in_base:
            tipos.append("Mesma aba (Veículos na Base)")
        if dup_in_sched:
            tipos.append("Mesma aba (Serviços Agendados)")
        if overlap_both:
            tipos.append("Serviços Agendados + Veículos na Base")
        tipo_label = " | ".join(tipos)

        protos_b = ", ".join(r.protocolo for r in b_list)
        protos_s = ", ".join(r.protocolo for r in s_list)
        if overlap_both and (dup_in_base or dup_in_sched):
            alertas_duplicidade.append(
                f"Placa `{placa}` — **{tipo_label}** "
                f"(Base [{len(b_list)}x]: {protos_b} | Agendados [{len(s_list)}x]: {protos_s})."
            )
        elif overlap_both:
            alertas_duplicidade.append(
                f"Placa `{placa}` presente em **Serviços Agendados e Veículos na Base** "
                f"(Agendamento: {protos_s} | Base: {protos_b})."
            )
        elif dup_in_base:
            alertas_duplicidade.append(
                f"Placa `{placa}` duplicada na aba **Veículos na Base** "
                f"({len(b_list)} ocorrências: {protos_b})."
            )
        elif dup_in_sched:
            alertas_duplicidade.append(
                f"Placa `{placa}` duplicada na aba **Serviços Agendados** "
                f"({len(s_list)} ocorrências: {protos_s})."
            )

        # Verifica situação atual dessa placa na planilha
        existing_rows = sheet_rows_by_plate.get(placa, [])
        active_existing = [
            r for r in existing_rows if str(r.get("status_norm", "")).strip() == "Está na base"
        ]
        if existing_rows:
            resumo_sheet = "; ".join(
                f"Linha {int(r['excel_row'])} ({r['Status']})" for r in existing_rows
            )
        else:
            resumo_sheet = "Não está na planilha"

        # Data base de referência (mais antiga em Veículos na Base, se existir)
        ref_base_date = b_list[0].data_envio if b_list else (
            str(existing_rows[0].get("Data envio base", "")) if existing_rows else ""
        )

        # 3.1 Adiciona cada ocorrência de SERVIÇOS AGENDADOS como caixa de marcação
        for idx_s, srec in enumerate(s_list):
            if active_existing and idx_s == 0:
                acao = "Atualizar linha existente"
                linha_alvo = int(active_existing[0]["excel_row"])
                default_checked = True
            elif not existing_rows and overlap_both and idx_s == 0:
                acao = "Inserir nova linha"
                linha_alvo = None
                default_checked = True
            else:
                acao = "Inserir nova linha"
                linha_alvo = None
                default_checked = False

            data_sugerida = ref_base_date or (
                srec.agendado_para.split(" ")[0] if srec.agendado_para else ""
            )

            dup_rows.append(
                {
                    "Incluir na planilha": default_checked,
                    "Tipo de duplicidade": tipo_label,
                    "Seção PDF": "Serviços Agendados",
                    "Protocolo": srec.protocolo,
                    "Placa": placa,
                    "Associação": srec.associacao,
                    "Status a aplicar": "Retirada agendada",
                    "Data envio base": data_sugerida,
                    "Ação": acao,
                    "Linha existente": linha_alvo,
                    "Situação atual na planilha": resumo_sheet,
                    "Prestador": srec.prestador,
                    "Agendado para": srec.agendado_para,
                    "e-mail (prévia)": known_contacts.get(srec.associacao, ""),
                }
            )

        # 3.2 Adiciona cada ocorrência de VEÍCULOS NA BASE como caixa de marcação
        for idx_b, brec in enumerate(b_list):
            # Se NÃO está na planilha e NÃO tem agendamento (ou seja, só duplicidade na Base):
            # marca a 1ª ocorrência (data mais antiga) por padrão e deixa as demais desmarcadas.
            # Se tem agendamento (overlap_both), a ocorrência de Agendados já veio marcada por padrão.
            default_checked = (not existing_rows) and (not overlap_both) and (idx_b == 0)

            if brec.associacao not in known_contacts:
                alertas_gerais.append(
                    f"Associação `{brec.associacao}` (placa `{placa}`) não consta em `Contatos_Associacoes`."
                )

            dup_rows.append(
                {
                    "Incluir na planilha": default_checked,
                    "Tipo de duplicidade": tipo_label,
                    "Seção PDF": "Veículos na Base",
                    "Protocolo": brec.protocolo,
                    "Placa": placa,
                    "Associação": brec.associacao,
                    "Status a aplicar": "Está na base",
                    "Data envio base": brec.data_envio,
                    "Ação": "Inserir nova linha",
                    "Linha existente": None,
                    "Situação atual na planilha": resumo_sheet,
                    "Prestador": "",
                    "Agendado para": "",
                    "e-mail (prévia)": known_contacts.get(brec.associacao, ""),
                }
            )

    df_duplicidades = pd.DataFrame(dup_rows)

    # 4. REGRA A — Novas entradas SEM duplicidade (1x na Base, 0x em Agendados, ausente na planilha)
    novas_sem_dup_rows = []
    for placa, b_list in base_by_plate.items():
        if placa in duplicate_plates or placa in existing_plates:
            continue
        rec = b_list[0]
        if rec.associacao not in known_contacts:
            alertas_gerais.append(
                f"Associação `{rec.associacao}` (placa `{placa}`) não consta em `Contatos_Associacoes`."
            )
        novas_sem_dup_rows.append(
            {
                "Aplicar": True,
                "Placa": placa,
                "Associação": rec.associacao,
                "Status": "Está na base",
                "Sistema": sistema,
                "Data envio base": rec.data_envio,
                "Origem": "Veículos na Base",
                "Protocolo": rec.protocolo,
                "e-mail (prévia)": known_contacts.get(rec.associacao, ""),
            }
        )

    df_novas_sem_dup = pd.DataFrame(novas_sem_dup_rows)

    # 5. REGRA B — Saídas (Status == 'Está na base' na planilha, ausente em Veículos na Base)
    saidas_rows = []
    active_same_count = 0

    for _, row in df.iterrows():
        placa = row["placa_norm"]
        if not placa or row["status_norm"] != "Está na base":
            continue

        belongs_to_sistema = row["sistema_norm"] == sistema
        belongs_blank = (
            include_blank_sistema
            and row["sistema_norm"] == ""
            and row["assoc_norm"] not in other_sistema_assocs
        )

        if belongs_to_sistema or belongs_blank:
            active_same_count += 1
            if placa not in base_by_plate:
                saidas_rows.append(
                    {
                        "Aplicar": True,
                        "Linha": int(row["excel_row"]),
                        "Placa": placa,
                        "Associação": row["Associação"],
                        "Sistema atual": row["Sistema"] or "(em branco)",
                        "Data envio base": row["Data envio base"],
                        "Status atual": row["Status"],
                        "Novo Status": "Retirado da base",
                    }
                )

    df_saidas = pd.DataFrame(saidas_rows)

    # 6. REGRA C (auditoria de mantidos + reentradas) e REGRA D (agendados SEM duplicidade em linhas existentes)
    agend_exist_sem_dup_rows = []
    blank_sistema_mantidos = []

    for _, row in df.iterrows():
        placa = row["placa_norm"]
        if not placa:
            continue

        if placa in base_by_plate:
            pdf_rec = base_by_plate[placa][0]
            if row["sistema_norm"] == "":
                blank_sistema_mantidos.append(f"{placa} (linha {int(row['excel_row'])})")
            if row["assoc_norm"] and row["assoc_norm"] != pdf_rec.associacao:
                alertas_gerais.append(
                    f"Divergência de associação na linha {int(row['excel_row'])} (`{placa}`): "
                    f"planilha=`{row['Associação']}` vs PDF=`{pdf_rec.associacao}`."
                )
            if row["status_norm"].lower() in {"retirado da base", "retirada realizada"}:
                alertas_gerais.append(
                    f"Possível reentrada na base: placa `{placa}` está como `{row['Status']}` "
                    f"(linha {int(row['excel_row'])}), mas voltou a aparecer em Veículos na Base "
                    f"(protocolo {pdf_rec.protocolo}, {pdf_rec.data_envio})."
                )

        # Placas presentes apenas em Serviços Agendados (não duplicadas) que existem na planilha como 'Está na base'
        if (
            placa not in duplicate_plates
            and placa in sched_by_plate
            and row["status_norm"].lower()
            not in {"retirada agendada", "retirado da base", "retirada realizada"}
            and row["status_norm"] == "Está na base"
        ):
            srec = sched_by_plate[placa][0]
            agend_exist_sem_dup_rows.append(
                {
                    "Aplicar": True,
                    "Origem": "Linha existente",
                    "Linha": int(row["excel_row"]),
                    "Placa": placa,
                    "Associação": row["Associação"],
                    "Data envio base": row["Data envio base"],
                    "Protocolo (Agendamento)": srec.protocolo,
                    "Prestador": srec.prestador,
                    "Agendado para": srec.agendado_para,
                    "Novo Status": "Retirada agendada",
                }
            )

    if blank_sistema_mantidos:
        alertas_gerais.append(
            f"{len(blank_sistema_mantidos)} placa(s) mantida(s) na base estão com `Sistema` vazio: "
            + ", ".join(blank_sistema_mantidos[:10])
            + ("..." if len(blank_sistema_mantidos) > 10 else "")
        )

    df_agend_exist_sem_dup = pd.DataFrame(agend_exist_sem_dup_rows)

    # 7. Travas de segurança (Circuit Breakers)
    anomaly_triggered = False
    anomaly_reason = ""

    if len(report.base_records) == 0:
        anomaly_triggered = True
        anomaly_reason = (
            "Nenhum registro foi encontrado na seção 'Veículos na Base' do PDF. "
            "Verifique se o acordeão foi expandido antes de salvar o PDF."
        )
    elif active_same_count > 0:
        exit_ratio = len(df_saidas) / active_same_count
        if exit_ratio > ANOMALY_EXIT_THRESHOLD:
            anomaly_triggered = True
            anomaly_reason = (
                f"Trava de segurança acionada: {len(df_saidas)} de {active_same_count} "
                f"veículos ativos ({exit_ratio:.0%}) seriam marcados como 'Retirado da base'. "
                f"Confirme se o PDF está completo e se o sistema ({sistema}) está correto."
            )

    return PreparedReconciliation(
        duplicidades_conferencia=df_duplicidades,
        novas_sem_duplicidade=df_novas_sem_dup,
        saidas=df_saidas,
        agendados_existentes_sem_dup=df_agend_exist_sem_dup,
        alertas_duplicidade=alertas_duplicidade,
        alertas_gerais=alertas_gerais,
        anomaly_triggered=anomaly_triggered,
        anomaly_reason=anomaly_reason,
        stats={
            "planilha_linhas": len(df),
            "planilha_unicas": len(existing_plates),
            "pdf_blocos_total": report.total_protocol_blocks,
            "pdf_base_total": len(report.base_records),
            "pdf_base_unicas": len(base_by_plate),
            "pdf_agendados_veiculares": len(report.scheduled_records),
            "pdf_agendados_nao_veiculares": report.ignored_non_vehicle_scheduled,
            "placas_com_duplicidade": len(duplicate_plates),
            "ocorrencias_duplicadas": len(df_duplicidades),
            "saidas": len(df_saidas),
        },
    )


def finalize_reconciliation(
    prepared: PreparedReconciliation,
    confirmed_dups: pd.DataFrame,
    sistema: str,
) -> FinalReconciliation:
    """
    Fase 2: Aplica exatamente as escolhas do usuário na conferência de duplicidades.
    Se o usuário marcou 2 (ou mais) caixas com a mesma placa, TODAS as marcadas são incluídas.
    """
    novas_list = prepared.novas_sem_duplicidade.to_dict("records") if not prepared.novas_sem_duplicidade.empty else []
    agend_exist_list = (
        prepared.agendados_existentes_sem_dup.to_dict("records")
        if not prepared.agendados_existentes_sem_dup.empty
        else []
    )
    agend_novas_list = []

    if confirmed_dups is not None and not confirmed_dups.empty:
        selected_dups = confirmed_dups[confirmed_dups["Incluir na planilha"] == True]

        # Se o usuário marcar "Atualizar linha existente" mais de uma vez para a mesma linha,
        # a primeira atualiza a linha existente e as seguintes entram como novas linhas (sem perder nenhuma seleção!).
        updated_existing_lines: set[int] = set()

        for _, drow in selected_dups.iterrows():
            acao = str(drow.get("Ação", "Inserir nova linha")).strip()
            linha_raw = drow.get("Linha existente")
            has_line = pd.notna(linha_raw) and str(linha_raw).strip() != ""
            linha_int = int(float(linha_raw)) if has_line else None
            status_aplicar = str(drow.get("Status a aplicar", "Está na base")).strip() or "Está na base"

            if acao == "Atualizar linha existente" and linha_int is not None and linha_int not in updated_existing_lines:
                updated_existing_lines.add(linha_int)
                agend_exist_list.append(
                    {
                        "Aplicar": True,
                        "Origem": "Linha existente (Duplicidade conferida)",
                        "Linha": linha_int,
                        "Placa": drow["Placa"],
                        "Associação": drow["Associação"],
                        "Data envio base": drow["Data envio base"],
                        "Protocolo (Agendamento)": drow["Protocolo"],
                        "Prestador": drow.get("Prestador", ""),
                        "Agendado para": drow.get("Agendado para", ""),
                        "Novo Status": status_aplicar,
                    }
                )
            else:
                # Inserir nova linha (permite múltiplas linhas da mesma placa se o usuário marcou >= 2 caixas!)
                novas_list.append(
                    {
                        "Aplicar": True,
                        "Placa": drow["Placa"],
                        "Associação": drow["Associação"],
                        "Status": status_aplicar,
                        "Sistema": sistema,
                        "Data envio base": drow["Data envio base"],
                        "Origem": f"Conferência ({drow['Seção PDF']})",
                        "Protocolo": drow["Protocolo"],
                        "e-mail (prévia)": drow.get("e-mail (prévia)", ""),
                    }
                )
                if status_aplicar.lower() == "retirada agendada":
                    agend_novas_list.append(
                        {
                            "Origem": "Nova entrada (Duplicidade conferida)",
                            "Linha": None,
                            "Placa": drow["Placa"],
                            "Associação": drow["Associação"],
                            "Data envio base": drow["Data envio base"],
                            "Protocolo (Agendamento)": drow["Protocolo"],
                            "Prestador": drow.get("Prestador", ""),
                            "Agendado para": drow.get("Agendado para", ""),
                            "Novo Status": status_aplicar,
                        }
                    )

    df_novas = pd.DataFrame(novas_list)
    if not df_novas.empty:
        df_novas["_dt"] = df_novas["Data envio base"].map(_parse_br_date)
        df_novas = (
            df_novas.sort_values(["Associação", "_dt", "Placa", "Status"])
            .drop(columns=["_dt"])
            .reset_index(drop=True)
        )

    df_agend_exist = pd.DataFrame(agend_exist_list)
    df_agend_todos = pd.DataFrame(agend_exist_list + agend_novas_list)

    return FinalReconciliation(
        novas_entradas=df_novas,
        saidas=prepared.saidas.copy(),
        agendados_existentes=df_agend_exist,
        agendados_todos=df_agend_todos,
        duplicidades_decididas=confirmed_dups.copy() if confirmed_dups is not None else pd.DataFrame(),
        alertas_todos=prepared.alertas_duplicidade + prepared.alertas_gerais,
    )
