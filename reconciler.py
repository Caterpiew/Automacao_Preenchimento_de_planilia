from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd

from config import ANOMALY_EXIT_THRESHOLD
from pdf_parser import BaseRecord, ParsedReport, ScheduledRecord, normalize_plate


@dataclass
class ReconciliationResult:
    novas_entradas: pd.DataFrame
    saidas: pd.DataFrame
    agendados_existentes: pd.DataFrame
    agendados_todos: pd.DataFrame
    alertas: list[str] = field(default_factory=list)
    anomaly_triggered: bool = False
    anomaly_reason: str = ""
    stats: dict[str, int] = field(default_factory=dict)


def _parse_br_date(date_str: str) -> datetime:
    try:
        return datetime.strptime(str(date_str).strip(), "%d/%m/%Y")
    except ValueError:
        return datetime.max


def reconcile(
    df_sheet: pd.DataFrame,
    report: ParsedReport,
    sistema: str,
    known_contacts: dict[str, str],
    include_blank_sistema: bool = False,
) -> ReconciliationResult:
    alertas: list[str] = []

    # 1. Normaliza colunas da planilha atual
    df = df_sheet.copy()
    df["placa_norm"] = df["Placa"].fillna("").astype(str).map(normalize_plate)
    df["assoc_norm"] = df["Associação"].fillna("").astype(str).str.strip().str.upper()
    df["status_norm"] = df["Status"].fillna("").astype(str).str.strip()
    df["sistema_norm"] = df["Sistema"].fillna("").astype(str).str.strip().str.upper()

    existing_plates = set(df["placa_norm"]) - {""}

    # Associações presentes no OUTRO sistema (protege linhas sem Sistema preenchido)
    other_sistema = "MCK" if sistema == "SAME" else "SAME"
    other_sistema_assocs = set(df.loc[df["sistema_norm"] == other_sistema, "assoc_norm"])

    # 2. Deduplica veículos da base no PDF (mantém a data mais antiga e gera alerta)
    base_unique: dict[str, BaseRecord] = {}
    for rec in sorted(report.base_records, key=lambda r: _parse_br_date(r.data_envio)):
        if rec.placa in base_unique:
            alertas.append(
                f"Placa `{rec.placa}` duplicada no PDF da base "
                f"({base_unique[rec.placa].protocolo} e {rec.protocolo}). Mantida a data mais antiga."
            )
        else:
            base_unique[rec.placa] = rec

    # Deduplica agendamentos por placa
    sched_unique: dict[str, ScheduledRecord] = {}
    for srec in report.scheduled_records:
        if srec.placa not in sched_unique:
            sched_unique[srec.placa] = srec

    # 3. REGRA A — Novas entradas (presente no PDF da base, ausente na planilha)
    # Já aplica Regra D nas novas entradas se a placa também estiver em Serviços Agendados
    novas_rows = []
    agendados_em_novas = []

    for placa, rec in base_unique.items():
        if placa not in existing_plates:
            is_scheduled = placa in sched_unique
            status_inicial = "Retirada agendada" if is_scheduled else "Está na base"

            if rec.associacao not in known_contacts:
                alertas.append(
                    f"Associação `{rec.associacao}` (placa `{placa}`) não consta em `Contatos_Associacoes`."
                )

            novas_rows.append(
                {
                    "Aplicar": True,
                    "Placa": placa,
                    "Associação": rec.associacao,
                    "Status": status_inicial,
                    "Sistema": sistema,
                    "Data envio base": rec.data_envio,
                    "e-mail (prévia)": known_contacts.get(rec.associacao, ""),
                }
            )

            if is_scheduled:
                srec = sched_unique[placa]
                agendados_em_novas.append(
                    {
                        "Origem": "Nova entrada",
                        "Linha": None,
                        "Placa": placa,
                        "Associação": rec.associacao,
                        "Data envio base": rec.data_envio,
                        "Protocolo (Agendamento)": srec.protocolo,
                        "Prestador": srec.prestador,
                        "Agendado para": srec.agendado_para,
                        "Novo Status": "Retirada agendada",
                    }
                )

    df_novas = pd.DataFrame(novas_rows)
    if not df_novas.empty:
        df_novas["_dt"] = df_novas["Data envio base"].map(_parse_br_date)
        df_novas = (
            df_novas.sort_values(["Associação", "_dt", "Placa"])
            .drop(columns=["_dt"])
            .reset_index(drop=True)
        )

    # 4. REGRA B — Saídas (Status == 'Está na base' na planilha, ausente no PDF da base)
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
            if placa not in base_unique:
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

    # 5. REGRA C (auditoria de mantidos) + REGRA D (agendados em linhas existentes)
    agendados_existentes_rows = []
    blank_sistema_mantidos = []

    for _, row in df.iterrows():
        placa = row["placa_norm"]
        if not placa:
            continue

        if placa in base_unique:
            pdf_rec = base_unique[placa]
            if row["sistema_norm"] == "":
                blank_sistema_mantidos.append(f"{placa} (linha {int(row['excel_row'])})")
            if row["assoc_norm"] and row["assoc_norm"] != pdf_rec.associacao:
                alertas.append(
                    f"Divergência de associação na linha {int(row['excel_row'])} (`{placa}`): "
                    f"planilha=`{row['Associação']}` vs PDF=`{pdf_rec.associacao}`."
                )

        if (
            placa in sched_unique
            and row["status_norm"].lower()
            not in {"retirada agendada", "retirado da base", "retirada realizada"}
            and (placa in base_unique or row["status_norm"] == "Está na base")
        ):
            srec = sched_unique[placa]
            agendados_existentes_rows.append(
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
        alertas.append(
            f"{len(blank_sistema_mantidos)} placa(s) mantida(s) na base estão com `Sistema` vazio: "
            + ", ".join(blank_sistema_mantidos[:10])
            + ("..." if len(blank_sistema_mantidos) > 10 else "")
        )

    df_agend_exist = pd.DataFrame(agendados_existentes_rows)
    df_agend_todos = pd.DataFrame(agendados_existentes_rows + agendados_em_novas)

    # 6. Travas de segurança (Circuit Breakers)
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

    return ReconciliationResult(
        novas_entradas=df_novas,
        saidas=df_saidas,
        agendados_existentes=df_agend_exist,
        agendados_todos=df_agend_todos,
        alertas=alertas,
        anomaly_triggered=anomaly_triggered,
        anomaly_reason=anomaly_reason,
        stats={
            "pdf_base_total": len(report.base_records),
            "pdf_base_unicas": len(base_unique),
            "pdf_agendados_veiculares": len(report.scheduled_records),
            "novas_entradas": len(df_novas),
            "saidas": len(df_saidas),
            "agendados_planilha": len(df_agend_todos),
        },
    )
