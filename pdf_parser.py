from __future__ import annotations

import re
from dataclasses import dataclass
from typing import BinaryIO

from pypdf import PdfReader

from config import ASSOCIATION_EXACT_RULES, ASSOCIATION_KEYWORD_RULES, PORTAL_DOMAIN_HINT


@dataclass
class BaseRecord:
    protocolo: str
    placa: str
    associacao: str
    tomador_raw: str
    data_envio: str  # DD/MM/AAAA


@dataclass
class ScheduledRecord:
    protocolo: str
    placa: str
    associacao: str
    tomador_raw: str
    prestador: str
    agendado_para: str  # DD/MM/AAAA HH:MM


@dataclass
class ParsedReport:
    base_records: list[BaseRecord]
    scheduled_records: list[ScheduledRecord]
    ignored_non_vehicle_scheduled: int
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

    # Caso não esteja no dicionário fixo, tenta casar com nomes da aba Contatos_Associacoes
    if known_associations:
        for known in sorted(known_associations, key=len, reverse=True):
            if known and known.upper() in clean:
                return known

    return clean


def _strip_browser_chrome(text: str) -> list[str]:
    cleaned: list[str] = []
    for line in text.splitlines():
        # Remove ícones de fonte web (Private Use Area, ex.: olho/link do portal)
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


def _extract_prestador(block: str) -> str:
    m_prest = re.search(
        r"Nome Prestador\s*(?:Telefone Prestador)?\s*(.*?)\s*(?:Telefone Prestador|Serviço|\(\d{2}\))",
        block,
        re.DOTALL,
    )
    if not m_prest:
        return ""
    prest = re.sub(r"Telefone Prestador", "", m_prest.group(1), flags=re.I)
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

    # Fallback: busca padrão brasileiro (ABC1234 ou ABC1D23) logo após "Placa:"
    m_pos = re.search(r"Placa:", block)
    if m_pos:
        tail = block[m_pos.end() : m_pos.end() + 120]
        m_br = re.search(r"\b([A-Z]{3}\-?[0-9][A-Z0-9][0-9]{2})\b", tail, re.I)
        if m_br:
            return normalize_plate(m_br.group(1))

    return None


def parse_complete_pdf(
    pdf_file: BinaryIO, known_associations: set[str] | None = None
) -> ParsedReport:
    """Lê um único PDF completo do portal separando Serviços Agendados e Veículos na Base."""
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
    scheduled_records: list[ScheduledRecord] = []
    ignored_non_vehicle = 0
    unparsed_blocks: list[str] = []

    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(full_text)
        block = full_text[match.start() : end]

        # Remove cabeçalhos de acordeão colados no fim do último card de uma seção
        block = re.split(r"\n(?:Veículos na Base|Serviços Agendados)\b", block, maxsplit=1)[0]

        m_proto = re.search(r"\b([A-Z]\d{2}-\d+)\b", block)
        protocolo = m_proto.group(1) if m_proto else f"BLOCO-{i+1}"

        placa = _extract_placa(block)
        tomador_raw = _extract_tomador(block)
        associacao = normalize_association(tomador_raw, known_associations)

        # Classificação automática pela assinatura estrutural do bloco
        if "Na base desde:" in block:
            if not placa:
                unparsed_blocks.append(f"{protocolo} (Veículos na Base sem placa identificada)")
                continue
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
                    data_envio=data_envio,
                )
            )

        elif "Agendado para" in block:
            # Ignora serviços não-veiculares (ex.: assistência residencial sem campo Placa:)
            if "Placa:" not in block and not placa:
                ignored_non_vehicle += 1
                continue
            if not placa:
                unparsed_blocks.append(f"{protocolo} (Serviços Agendados sem placa identificada)")
                continue
            m_ag = re.search(
                r"Agendado para[\s\n]*(\d{2}/\d{2}/\d{4}),?\s*(\d{2}:\d{2})",
                block,
            )
            agendado_para = f"{m_ag.group(1)} {m_ag.group(2)}" if m_ag else ""
            scheduled_records.append(
                ScheduledRecord(
                    protocolo=protocolo,
                    placa=placa,
                    associacao=associacao,
                    tomador_raw=tomador_raw,
                    prestador=_extract_prestador(block),
                    agendado_para=agendado_para,
                )
            )
        else:
            unparsed_blocks.append(
                f"{protocolo} (seção não identificada — nem 'Na base desde:' nem 'Agendado para')"
            )

    return ParsedReport(
        base_records=base_records,
        scheduled_records=scheduled_records,
        ignored_non_vehicle_scheduled=ignored_non_vehicle,
        unparsed_blocks=unparsed_blocks,
        total_protocol_blocks=len(matches),
        total_pages=len(reader.pages),
        detected_sistema_hint=detected_hint,
    )
