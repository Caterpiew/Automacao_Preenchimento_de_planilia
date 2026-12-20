from __future__ import annotations

import re
from dataclasses import dataclass
from typing import BinaryIO

from pypdf import PdfReader

from config import ALLOWED_SERVICE, ASSOCIATION_EXACT_RULES, ASSOCIATION_KEYWORD_RULES, PORTAL_DOMAIN_HINT


@dataclass
class BaseRecord:
    protocolo: str
    placa: str
    associacao: str
    tomador_raw: str
    servico: str
    data_envio: str  # DD/MM/AAAA


@dataclass
class ServiceRecord:
    """Representa registros de 'Serviços Em Andamento' ou 'Serviços Agendados'."""

    secao: str  # "Serviços Em Andamento" | "Serviços Agendados"
    protocolo: str
    placa: str
    associacao: str
    tomador_raw: str
    servico: str
    prestador: str
    data_hora_ref: str  # Agendado para ou Abertura do Serviço


@dataclass
class IgnoredServiceRecord:
    secao: str
    protocolo: str
    placa: str
    servico: str


@dataclass
class ParsedReport:
    base_records: list[BaseRecord]
    in_progress_records: list[ServiceRecord]
    scheduled_records: list[ServiceRecord]
    ignored_non_reboque: list[IgnoredServiceRecord]
    ignored_other_sections: int
    unparsed_blocks: list[str]
    total_protocol_blocks: int
    total_pages: int
    detected_sistema_hint: str | None


def normalize_plate(raw_plate: str) -> str:
    return re.sub(r"[\s\-]+", "", raw_plate).upper()


def normalize_association(
    tomador_raw: str, known_associations: set[str] | None = None
) -> str:
    clean = re.sub(r"\s+", " ", tomador_raw).strip().upper()

    if clean in ASSOCIATION_EXACT_RULES:
        return ASSOCIATION_EXACT_RULES[clean]

    for keyword, target in ASSOCIATION_KEYWORD_RULES:
        if keyword in clean:
            return target

    if known_associations:
        for known in sorted(known_associations, key=len, reverse=True):
            if known and known.upper() in clean:
                return known

    return clean


def _strip_browser_chrome(text: str) -> list[str]:
    cleaned: list[str] = []
    for line in text.splitlines():
        # Remove ícones de fonte web (Private Use Area, ex.: olho/link/setas do acordeão)
        s = re.sub(r"[\ue000-\uf8ff]", "", line).strip()
        if not s:
            continue
        # Remove cabeçalho/rodapé padrão de impressão (Chrome e Edge)
        if re.match(r"^\d{2}/\d{2}/\d{4},?\s*\d{2}:\d{2}\s+.*monitoramento.*$", s, re.I):
            continue
        if re.match(r"^https?://[^\s]+/monitoramento(?:\s+\d+/\d+)?$", s, re.I):
            continue
        if re.match(r"^\d+/\d+$", s):
            continue
        cleaned.append(s)
    return cleaned


def _extract_tomador(block: str) -> str:
    """Extrai Nome Tomador mesmo quando 'Usuário vinculado' quebra no meio entre páginas."""
    m_tom = re.search(
        r"Nome Tomador\s*(.*?)\s*Nome Prestador",
        block,
        re.DOTALL,
    )
    if not m_tom:
        return ""
    tom = m_tom.group(1)
    tom = re.sub(r"Usuário vinculado", "", tom, flags=re.I)
    tom = re.sub(r"\b[A-Z]\d{2}-\d+\b", "", tom)
    tom = re.sub(r"\bNenhum\b", "", tom)
    tom = re.sub(r"\b[a-z0-9_]+\.[a-z0-9_]+\b", "", tom)
    return re.sub(r"\s+", " ", tom).strip()


def _extract_servico(block: str) -> str:
    """Extrai exatamente o valor do campo 'Serviço' (ex.: 'REBOQUE', 'TÁXI', 'CHAVEIRO', etc.)."""
    m_row = re.search(r"Nome Prestador\s*(.*?)\s*Nome Solicitante", block, re.DOTALL | re.I)
    if not m_row:
        return ""
    scope = m_row.group(1)

    # Caso 1: Label "Serviço" em linha própria (evita palavras como "SET SERVIÇO" ou "SERVIÇOS" no nome do prestador)
    m_line = re.search(r"(?:^|\n)Serviço\s*\n\s*([^\n]+(?:\n[^\n]+)?)", scope, re.I)
    if m_line:
        val = m_line.group(1).strip().upper()
        first_line = val.splitlines()[0].strip()
        if first_line == ALLOWED_SERVICE:
            return ALLOWED_SERVICE
        return re.sub(r"\s+", " ", val).strip()

    # Caso 2: Cabeçalho colado "Telefone PrestadorServiço", onde o serviço vem logo após o telefone
    m_after_phone = re.search(r"\(\d{2}\)[\d\s\-]+([A-ZÀ-Ú][^\n]*)", scope, re.I)
    if m_after_phone:
        return re.sub(r"\s+", " ", m_after_phone.group(1)).strip().upper()

    # Caso 3: Cabeçalho colado "Telefone PrestadorServiço" sem prestador/telefone preenchidos (serviço na linha seguinte)
    m_merged_hdr = re.search(r"Telefone Prestador\s*Serviço\s*\n\s*([^\n]+)", scope, re.I)
    if m_merged_hdr:
        return re.sub(r"\s+", " ", m_merged_hdr.group(1)).strip().upper()

    return ""


def _extract_prestador(block: str) -> str:
    m_prest = re.search(
        r"Nome Prestador\s*(?:Telefone Prestador)?\s*(.*?)\s*(?:Telefone Prestador|\bServiço\b|\(\d{2}\))",
        block,
        re.DOTALL,
    )
    if not m_prest:
        return ""
    prest = re.sub(r"Telefone Prestador|Serviço", "", m_prest.group(1), flags=re.I)
    return re.sub(r"\s+", " ", prest).strip()


def _extract_placa(block: str) -> str | None:
    """Extrai placa após 'Placa:', com fallback robusto contra quebras de coluna/página."""
    m_placa = re.search(
        r"Placa:\s*([A-Za-z0-9\- ]+?)(?:\n|Abertura do Serviço|Agendado para|Na base desde:|$)",
        block,
    )
    if m_placa:
        cand = normalize_plate(m_placa.group(1))
        if 6 <= len(cand) <= 8:
            return cand

    m_pos = re.search(r"Placa:", block)
    if m_pos:
        tail = block[m_pos.end() : m_pos.end() + 120]
        m_br = re.search(r"\b([A-Z]{3}\-?[0-9][A-Z0-9][0-9]{2})\b", tail, re.I)
        if m_br:
            return normalize_plate(m_br.group(1))

    return None


def _detect_section_transitions(text_before_block: str, current_section: str | None) -> str | None:
    """Atualiza o acordeão ativo sempre que um cabeçalho de seção aparece no fluxo do PDF."""
    section_pattern = re.compile(
        r"^(Atendimentos Pendentes|Serviços Pendentes|Serviços Acionados|"
        r"Serviços Em Andamento|Serviços Agendados|Veículos na Base)\s*$",
        re.I | re.M,
    )
    sec = current_section
    for m in section_pattern.finditer(text_before_block):
        label = m.group(1).strip().lower()
        if label == "serviços em andamento":
            sec = "Serviços Em Andamento"
        elif label == "serviços agendados":
            sec = "Serviços Agendados"
        elif label == "veículos na base":
            sec = "Veículos na Base"
        else:
            sec = label.title()
    return sec


def parse_complete_pdf(
    pdf_file: BinaryIO, known_associations: set[str] | None = None
) -> ParsedReport:
    """
    Lê um único PDF completo do portal separando:
      - Serviços Em Andamento
      - Serviços Agendados
      - Veículos na Base
    Considera APENAS registros cujo campo 'Serviço' seja 'REBOQUE'.
    """
    reader = PdfReader(pdf_file)
    all_lines: list[str] = []
    detected_hint: str | None = None

    for page in reader.pages:
        raw_text = page.extract_text() or ""
        if PORTAL_DOMAIN_HINT and PORTAL_DOMAIN_HINT in raw_text.lower():
            detected_hint = "SAME"
        all_lines.extend(_strip_browser_chrome(raw_text))

    full_text = "\n".join(all_lines)
    matches = list(re.finditer(r"Protocolo do Serviço", full_text))

    base_records: list[BaseRecord] = []
    in_progress_records: list[ServiceRecord] = []
    scheduled_records: list[ServiceRecord] = []
    ignored_non_reboque: list[IgnoredServiceRecord] = []
    ignored_other_sections = 0
    unparsed_blocks: list[str] = []

    current_section: str | None = None
    prev_end = 0

    for i, match in enumerate(matches):
        between_text = full_text[prev_end : match.start()]
        current_section = _detect_section_transitions(between_text, current_section)

        end = matches[i + 1].start() if i + 1 < len(matches) else len(full_text)
        prev_end = end
        raw_block = full_text[match.start() : end]

        block = re.split(
            r"\n(?:Atendimentos Pendentes|Serviços Pendentes|Serviços Acionados|"
            r"Serviços Em Andamento|Serviços Agendados|Veículos na Base)\b",
            raw_block,
            maxsplit=1,
            flags=re.I,
        )[0]

        m_proto = re.search(r"\b([A-Z]\d{2}-\d+)\b", block)
        protocolo = m_proto.group(1) if m_proto else f"BLOCO-{i+1}"

        if "Na base desde:" in block:
            secao = "Veículos na Base"
        elif "Agendado para" in block:
            secao = "Serviços Agendados"
        elif current_section == "Serviços Em Andamento":
            secao = "Serviços Em Andamento"
        elif current_section in {"Serviços Agendados", "Veículos na Base"}:
            secao = current_section
        elif current_section in {"Atendimentos Pendentes", "Serviços Pendentes", "Serviços Acionados"}:
            ignored_other_sections += 1
            continue
        else:
            unparsed_blocks.append(f"{protocolo} (seção não identificada)")
            continue

        servico = _extract_servico(block)
        placa = _extract_placa(block)

        # Regra 2 & 3: Só considerar registros cujo 'Serviço' seja 'REBOQUE'
        if servico != ALLOWED_SERVICE:
            ignored_non_reboque.append(
                IgnoredServiceRecord(
                    secao=secao,
                    protocolo=protocolo,
                    placa=placa or "(sem placa)",
                    servico=servico or "(não identificado)",
                )
            )
            continue

        if not placa:
            unparsed_blocks.append(f"{protocolo} ({secao} — serviço REBOQUE sem placa identificada)")
            continue

        tomador_raw = _extract_tomador(block)
        associacao = normalize_association(tomador_raw, known_associations)

        if secao == "Veículos na Base":
            m_date = re.search(r"Na base desde:\s*(\d{2}/\d{2}/\d{4})", block) or re.search(
                r"(\d{2}/\d{2}/\d{4}),\s*\d{2}:\d{2}:\d{2}", block
            )
            data_envio = m_date.group(1) if m_date else ""
            base_records.append(
                BaseRecord(
                    protocolo=protocolo,
                    placa=placa,
                    associacao=associacao,
                    tomador_raw=tomador_raw,
                    servico=servico,
                    data_envio=data_envio,
                )
            )
        elif secao == "Serviços Agendados":
            m_ag = re.search(
                r"Agendado para[\s\n]*(\d{2}/\d{2}/\d{4}),?\s*(\d{2}:\d{2})",
                block,
            )
            data_ref = f"{m_ag.group(1)} {m_ag.group(2)}" if m_ag else ""
            scheduled_records.append(
                ServiceRecord(
                    secao="Serviços Agendados",
                    protocolo=protocolo,
                    placa=placa,
                    associacao=associacao,
                    tomador_raw=tomador_raw,
                    servico=servico,
                    prestador=_extract_prestador(block),
                    data_hora_ref=data_ref,
                )
            )
        elif secao == "Serviços Em Andamento":
            m_ab = re.search(
                r"Abertura do Serviço[\s\n]*(\d{2}/\d{2}/\d{4}),?\s*(\d{2}:\d{2})",
                block,
            )
            data_ref = f"{m_ab.group(1)} {m_ab.group(2)}" if m_ab else ""
            in_progress_records.append(
                ServiceRecord(
                    secao="Serviços Em Andamento",
                    protocolo=protocolo,
                    placa=placa,
                    associacao=associacao,
                    tomador_raw=tomador_raw,
                    servico=servico,
                    prestador=_extract_prestador(block),
                    data_hora_ref=data_ref,
                )
            )

    return ParsedReport(
        base_records=base_records,
        in_progress_records=in_progress_records,
        scheduled_records=scheduled_records,
        ignored_non_reboque=ignored_non_reboque,
        ignored_other_sections=ignored_other_sections,
        unparsed_blocks=unparsed_blocks,
        total_protocol_blocks=len(matches),
        total_pages=len(reader.pages),
        detected_sistema_hint=detected_hint,
    )
