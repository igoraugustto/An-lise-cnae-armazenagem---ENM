# -*- coding: utf-8 -*-
"""
Leitura e validacao de notas fiscais de servico em PDF.

Fluxo:
1. Le o texto direto do PDF com PyMuPDF.
2. Se o texto vier pequeno demais, tenta OCR com Tesseract.
3. Extrai codigo do servico e descricao do servico.
4. Valida codigo 1104/11.04 e descricao relacionada a armazenagem.
5. Gera uma planilha Excel com o resultado de cada PDF.
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import shutil
import sys
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from statistics import mean
from typing import Any
import fitz  # PyMuPDF
import pandas as pd
import pytesseract
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image
from pytesseract import Output, TesseractError, TesseractNotFoundError
from rapidfuzz import fuzz


PROJECT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = PROJECT_DIR / "config.json"
LOG_DIR = PROJECT_DIR / "logs"
LOG_FILE = LOG_DIR / "processamento.log"

TARGET_SERVICE_DESCRIPTION = (
    "Armazenamento, deposito, carga, descarga, arrumacao, guarda de bens "
    "e transporte"
)

RELATED_TERM_PATTERNS = {
    "transporte": [r"\btransport\w*", r"\bfrete\w*"],
    "armazenamento": [r"\barmazen\w*", r"\barmazenag\w*", r"\barmazem\b"],
    "deposito": [r"\bdeposit\w*"],
    "carga": [r"\bcargas?\b", r"\bcarreg\w*"],
    "descarga": [r"\bdescargas?\b", r"\bdescarreg\w*"],
    "arrumacao": [r"\barrum\w*"],
    "guarda": [r"\bguarda\w*", r"\bcustod\w*"],
    "bens de qualquer especie": [r"\bbens?\b", r"\bmercadori\w*", r"\bprodutos?\b"],
}

VALID_SERVICE_CODE_DIGITS = {"1104", "1601", "1602"}
VALID_SERVICE_CODE_DISPLAY = {
    "1104": "11.04",
    "1601": "16.01",
    "1602": "16.02",
}

OUTPUT_COLUMNS = [
    "Nome do arquivo",
    "Código do serviço encontrado",
    "Descrição do serviço encontrada",
    "Status da validação",
    "Observações",
    "Similaridade descrição (%)",
    "Método de leitura",
    "Confiança OCR (%)",
]


@dataclass
class ExtractionResult:
    file_name: str
    service_code: str = ""
    service_description: str = ""
    validation_status: str = "Informação não coincidente"
    observations: str = ""
    description_similarity: float = 0.0
    read_method: str = ""
    ocr_confidence: str = ""

    def to_row(self) -> dict[str, Any]:
        return {
            "Nome do arquivo": self.file_name,
            "Código do serviço encontrado": self.service_code,
            "Descrição do serviço encontrada": self.service_description,
            "Status da validação": self.validation_status,
            "Observações": self.observations,
            "Similaridade descrição (%)": round(self.description_similarity, 2),
            "Método de leitura": self.read_method,
            "Confiança OCR (%)": self.ocr_confidence,
        }


def load_config(config_path: Path) -> dict[str, Any]:
    default_config = {
        "pasta_entrada": "entrada",
        "pasta_saida": "saida",
        "nome_arquivo_saida": "analise_notas.xlsx",
        "similaridade_minima": 75,
        "minimo_caracteres_texto_direto": 300,
        "max_paginas_texto_direto": 10,
        "usar_ocr": True,
        "usar_ocr_quando_sem_campos": True,
        "max_paginas_ocr": 3,
        "max_paginas_pdf_para_ocr": 20,
        "idiomas_ocr": "por+eng",
        "tesseract_cmd": "",
        "dpi_ocr": 300,
    }

    if not config_path.exists():
        return default_config

    with config_path.open("r", encoding="utf-8") as config_file:
        user_config = json.load(config_file)

    return {**default_config, **user_config}


def resolve_config_path(value: str | Path, base_dir: Path = PROJECT_DIR) -> Path:
    path = Path(value)
    if path.is_absolute():
        return path
    return base_dir / path


def setup_logging() -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8",
    )


def normalize_text(text: str) -> str:
    text = text.replace("\u00a0", " ")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.lower()
    text = re.sub(r"[^a-z0-9,.;:/%$@+\-\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def compact_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def clean_field(text: str, max_len: int = 600) -> str:
    text = text.replace("\r", " ").replace("\n", " ")
    text = compact_spaces(text)
    return text[:max_len].strip(" -;:")


def normalize_service_code(code: str) -> str:
    code = code.upper()
    translation = str.maketrans({"O": "0", "I": "1", "L": "1", "|": "1"})
    digits = re.sub(r"\D", "", code.translate(translation))
    return digits


def display_service_code(code: str) -> str:
    digits = normalize_service_code(code)
    if is_valid_service_code(code):
        return VALID_SERVICE_CODE_DISPLAY[digits]
    if re.fullmatch(r"\d{4}", digits):
        return f"{digits[:2]}.{digits[2:]}"
    return clean_field(code, 30)


def is_valid_service_code(code: str) -> bool:
    compact_code = re.sub(r"\s+", "", code)
    if "/" in compact_code:
        return False
    return normalize_service_code(code) in VALID_SERVICE_CODE_DIGITS


def find_target_service_code_matches(text: str) -> list[str]:
    label_patterns = [
        r"codigo\s+(?:do|de|da)?\s*servico",
        r"cod\.?\s*(?:lista\s*)?servico",
        r"cod\.?\s*atividade",
        r"codigo\s+(?:da\s+)?atividade",
        r"item\s+(?:da\s+)?lista\s+(?:de\s+)?servicos",
        r"lista\s+(?:de\s+)?servicos",
        r"codigo\s+lc\s*116",
        r"lc\s*116",
        r"subitem(?:\s+da\s+lista\s+de\s+servicos)?",
        r"\batividade\s*:",
        r"\bservico\s*:",
    ]
    code_pattern = re.compile(
        r"(?<![\d/])("
        r"[1il|]\s*[1il|]\s*[\.\-\s]?\s*[o0]\s*4|"
        r"[1il|]\s*6\s*[\.\-\s]?\s*[o0]\s*[12]"
        r")(?![\d/])",
        re.IGNORECASE,
    )

    matches: list[str] = []
    normalized_original = remove_accents_only(text)

    for label_pattern in label_patterns:
        for label_match in re.finditer(label_pattern, normalized_original, re.IGNORECASE):
            window = normalized_original[label_match.start() : label_match.end() + 900]
            for code_match in code_pattern.finditer(window):
                candidate = clean_field(code_match.group(1), 30)
                if is_valid_service_code(candidate):
                    matches.append(display_service_code(candidate))

    # Padrao comum em tabelas: "1602 - R2 - FRETE PESO" ou "11.04 - Armazenamento..."
    pair_pattern = re.compile(
        code_pattern.pattern + r"\s*[-\u2013:]\s*[^\n]{4,220}",
        re.IGNORECASE,
    )
    for match in pair_pattern.finditer(normalized_original):
        candidate = clean_field(match.group(1), 30)
        if is_valid_service_code(candidate):
            matches.append(display_service_code(candidate))

    return dedupe_texts(matches)


def is_plausible_service_code_format(code: str) -> bool:
    """Evita confundir valor em dinheiro/data com codigo de servico."""
    compact_code = re.sub(r"\s+", "", code)
    digits = normalize_service_code(code)

    if digits in VALID_SERVICE_CODE_DIGITS:
        return True
    if re.fullmatch(r"\d{1,2}[\.-]\d{2}", compact_code):
        return True
    if re.fullmatch(r"\d{4}", compact_code) and digits in VALID_SERVICE_CODE_DIGITS:
        return True

    return False


def configure_tesseract(config: dict[str, Any]) -> None:
    configured_cmd = str(config.get("tesseract_cmd") or "").strip()
    candidates = [
        configured_cmd,
        shutil.which("tesseract") or "",
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        str(Path.home() / r"AppData\Local\Programs\Tesseract-OCR\tesseract.exe"),
    ]

    for candidate in candidates:
        if candidate and Path(candidate).exists():
            pytesseract.pytesseract.tesseract_cmd = candidate
            return


def config_int(config: dict[str, Any], key: str, default: int) -> int:
    try:
        value = int(config.get(key) or default)
    except (TypeError, ValueError):
        return default
    return max(value, 1)


def count_pdf_pages(pdf_path: Path) -> int:
    with fitz.open(pdf_path) as document:
        return document.page_count


def extract_text_directly(pdf_path: Path, config: dict[str, Any]) -> tuple[str, int, int]:
    max_pages = config_int(config, "max_paginas_texto_direto", 10)

    with fitz.open(pdf_path) as document:
        page_count = document.page_count
        pages_to_read = min(page_count, max_pages)
        text = "\n".join(document[page_index].get_text("text") for page_index in range(pages_to_read))

    return text, page_count, pages_to_read


def render_page_to_image(page: fitz.Page, dpi: int) -> Image.Image:
    pixmap = page.get_pixmap(dpi=dpi, alpha=False)
    return Image.frombytes("RGB", [pixmap.width, pixmap.height], pixmap.samples)


def ocr_image(image: Image.Image, languages: str) -> tuple[str, list[float]]:
    try:
        data = pytesseract.image_to_data(
            image,
            lang=languages,
            output_type=Output.DICT,
            config="--psm 6",
        )
    except TesseractError as error:
        if "Failed loading language" not in str(error) or languages == "eng":
            raise
        data = pytesseract.image_to_data(
            image,
            lang="eng",
            output_type=Output.DICT,
            config="--psm 6",
        )

    lines: dict[tuple[int, int, int, int], list[str]] = {}
    confidences: list[float] = []

    total_words = len(data.get("text", []))
    for index in range(total_words):
        word = str(data["text"][index]).strip()
        confidence = data["conf"][index]
        word = str(word).strip()
        if not word:
            continue

        line_key = (
            int(data.get("block_num", [0])[index]),
            int(data.get("par_num", [0])[index]),
            int(data.get("line_num", [0])[index]),
            int(data.get("word_num", [0])[index]),
        )
        lines.setdefault(line_key[:3], []).append(word)

        try:
            confidence_value = float(confidence)
        except (TypeError, ValueError):
            continue

        if confidence_value >= 0:
            confidences.append(confidence_value)

    ordered_lines = [" ".join(words) for _, words in sorted(lines.items())]
    return "\n".join(ordered_lines), confidences


def extract_text_with_ocr(pdf_path: Path, config: dict[str, Any]) -> tuple[str, str]:
    languages = str(config.get("idiomas_ocr") or "por+eng")
    dpi = int(config.get("dpi_ocr") or 300)
    max_pages = config_int(config, "max_paginas_ocr", 3)

    all_text: list[str] = []
    all_confidences: list[float] = []

    with fitz.open(pdf_path) as document:
        pages_to_ocr = min(document.page_count, max_pages)
        for page_index in range(pages_to_ocr):
            page = document[page_index]
            image = render_page_to_image(page, dpi=dpi)
            page_text, page_confidences = ocr_image(image, languages)
            all_text.append(page_text)
            all_confidences.extend(page_confidences)

    confidence = ""
    if all_confidences:
        confidence = f"{mean(all_confidences):.2f}"

    return "\n".join(all_text), confidence


def read_pdf_text(pdf_path: Path, config: dict[str, Any]) -> tuple[str, str, str, list[str]]:
    observations: list[str] = []
    minimum_direct_chars = int(config.get("minimo_caracteres_texto_direto") or 300)
    use_ocr = bool(config.get("usar_ocr", True))

    direct_text, page_count, pages_read = extract_text_directly(pdf_path, config)
    direct_chars = len(compact_spaces(direct_text))

    if pages_read < page_count:
        observations.append(
            f"PDF com {page_count} paginas; texto direto limitado as {pages_read} primeiras paginas."
        )

    if direct_chars >= minimum_direct_chars:
        observations.append(f"Texto direto extraido com {direct_chars} caracteres.")
        return direct_text, "Texto direto", "", observations

    observations.append(
        f"Texto direto insuficiente ({direct_chars} caracteres; minimo {minimum_direct_chars})."
    )

    if not use_ocr:
        observations.append("OCR desativado na configuracao.")
        return direct_text, "Texto direto insuficiente", "", observations

    max_pdf_pages_for_ocr = config_int(config, "max_paginas_pdf_para_ocr", 20)
    if page_count > max_pdf_pages_for_ocr:
        observations.append(
            f"OCR nao executado: PDF tem {page_count} paginas, acima do limite de {max_pdf_pages_for_ocr}."
        )
        return direct_text, "Texto direto insuficiente", "", observations

    try:
        ocr_text, ocr_confidence = extract_text_with_ocr(pdf_path, config)
    except TesseractNotFoundError:
        observations.append(
            "OCR nao executado: Tesseract nao encontrado ou nao configurado."
        )
        return direct_text, "OCR indisponivel", "", observations
    except TesseractError as error:
        observations.append(f"OCR falhou: {clean_field(str(error), 250)}")
        return direct_text, "OCR com erro", "", observations

    ocr_chars = len(compact_spaces(ocr_text))
    observations.append(f"OCR executado com {ocr_chars} caracteres extraidos.")

    if ocr_confidence:
        confidence_value = float(ocr_confidence)
        observations.append(f"Confianca media OCR: {ocr_confidence}%.")
        if confidence_value < 65:
            observations.append("Confianca OCR baixa; revisar manualmente.")

    if ocr_chars > direct_chars:
        return ocr_text, "OCR", ocr_confidence, observations

    observations.append("OCR nao melhorou a leitura direta.")
    return direct_text, "Texto direto insuficiente", ocr_confidence, observations


def iter_service_code_description_pairs(text: str) -> list[tuple[str, str]]:
    pairs: list[tuple[str, str]] = []

    # Padrao comum: "11.04 - Armazenamento, deposito, carga..."
    code_with_description_pattern = re.compile(
        r"(?P<code>\b\d{1,2}\s*[\.\-]\s*\d{2}\b|\b\d{4}\b)\s*[-–:]\s*"
        r"(?P<description>.{8,650}?)(?=\n\s*(?:[A-ZÁÉÍÓÚÂÊÔÃÕÇ0-9][^\n]{0,80}:|"
        r"VALOR|BASE|ISS|CNAE|OUTRAS|RETEN|DISCRIMINA|DADOS|$))",
        re.IGNORECASE | re.DOTALL,
    )

    for match in code_with_description_pattern.finditer(text):
        code = clean_field(match.group("code"), 30)
        if not is_plausible_service_code_format(code):
            continue
        pairs.append(
            (
                code,
                clean_field(match.group("description")),
            )
        )

    # Padroes com rotulos. Alguns PDFs colocam o codigo na linha seguinte.
    label_pattern = re.compile(
        r"(?:codigo(?:s)?\s+(?:do\s+)?servico(?:s)?|codigos?\s+dos\s+servicos|"
        r"codigo\s+de\s+servico|cod\.?\s*(?:lista\s*)?servico|codigo\s+lc\s*116|"
        r"lc\s*116|codigo\s+(?:da\s+)?atividade|subitem(?:\s+da\s+lista\s+de\s+servicos)?|"
        r"item\s+(?:da\s+)?lista\s+(?:de\s+)?servicos|lista\s+(?:de\s+)?servicos|"
        r"atividade|enquadramento\s+do\s+servico)"
        r"\s*:?\s*(?P<window>.{0,900})",
        re.IGNORECASE | re.DOTALL,
    )

    normalized_original = remove_accents_only(text)
    for match in label_pattern.finditer(normalized_original):
        window = match.group("window")
        code_match = re.search(
            r"(?<![\d/])(?P<code>\d{1,2}\s*[\.\-]?\s*\d{2}|\d{4})(?![\d/])",
            window,
        )
        if not code_match:
            continue

        code = clean_field(code_match.group("code"), 30)
        if not is_plausible_service_code_format(code):
            continue
        description = ""
        after_code = window[code_match.end() : code_match.end() + 650]
        desc_match = re.search(r"[-–:]\s*(?P<description>.{8,650})", after_code, re.DOTALL)
        if desc_match:
            description = clean_field(desc_match.group("description"))
        pairs.append((code, description))

    return dedupe_pairs(pairs)


def remove_accents_only(text: str) -> str:
    decomposed = unicodedata.normalize("NFKD", text)
    return "".join(char for char in decomposed if not unicodedata.combining(char))


def dedupe_pairs(pairs: list[tuple[str, str]]) -> list[tuple[str, str]]:
    seen: set[tuple[str, str]] = set()
    unique_pairs: list[tuple[str, str]] = []

    for code, description in pairs:
        key = (normalize_service_code(code), normalize_text(description)[:120])
        if key in seen:
            continue
        seen.add(key)
        unique_pairs.append((code, description))

    return unique_pairs


def extract_candidate_blocks(text: str) -> list[str]:
    blocks: list[str] = []
    normalized_for_regex = remove_accents_only(text)

    block_patterns = [
        r"DISCRIMINACAO\s+DO[S]?\s+SERVICO[S]?\s*(?:PRESTADOS?)?\s*(?P<block>.{20,1400}?)(?=\n\s*(?:RETENCOES|CODIGOS?\s+DO[S]?\s+SERVICO[S]?|ENQUADRAMENTO|OUTRAS\s+INFORMACOES|VALOR\s+LIQUIDO|VALOR\s+BRUTO|TOTAL\s+DA\s+NOTA|$))",
        r"DESCRICAO\s+DO[S]?\s+SERVICO[S]?\s*(?:PRESTADOS?)?\s*(?P<block>.{20,1400}?)(?=\n\s*(?:RETENCOES|CODIGO|ENQUADRAMENTO|OUTRAS\s+INFORMACOES|VALOR|TOTAL|$))",
        r"SERVICOS\s+PRESTADOS\s*(?P<block>.{20,1200}?)(?=\n\s*(?:RETENCOES|CODIGO|ENQUADRAMENTO|OUTRAS|VALOR|TOTAL|$))",
        r"DADOS\s+DO\s+SERVICO\s*(?P<block>.{20,1200}?)(?=\n\s*(?:RETENCOES|CODIGO|ENQUADRAMENTO|OUTRAS|VALOR|TOTAL|$))",
        r"ITEM\s+DO\s+SERVICO\s*(?P<block>.{20,900}?)(?=\n\s*(?:RETENCOES|CODIGO|ENQUADRAMENTO|OUTRAS|VALOR|TOTAL|$))",
        r"ENQUADRAMENTO\s+DO\s+SERVICO\s*(?P<block>.{20,900}?)(?=\n\s*(?:VALOR|OUTRAS|RETENCOES|DADOS|$))",
        r"CODIGOS?\s+DO[S]?\s+SERVICO[S]?\s*:?\s*(?P<block>.{20,900}?)(?=\n\s*(?:CNAE|VALOR|OUTRAS|RETENCOES|$))",
        r"CODIGO\s+(?:DO|DE)\s+SERVICO\s*:?\s*(?P<block>.{20,900}?)(?=\n\s*(?:NATUREZA|LOCAL|VALOR|OUTRAS|$))",
        r"ATIVIDADE\s*:?\s*(?P<block>.{20,900}?)(?=\n\s*(?:COMPETENCIA|TOMADOR|DADOS|VALOR|OUTRAS|$))",
        r"SUBITEM(?:\s+DA\s+LISTA\s+DE\s+SERVICOS)?\s*:?\s*(?P<block>.{20,700}?)(?=\n\s*(?:CNAE|VALOR|OUTRAS|RETENCOES|$))",
    ]

    for pattern in block_patterns:
        for match in re.finditer(pattern, normalized_for_regex, re.IGNORECASE | re.DOTALL):
            blocks.append(clean_field(match.group("block")))

    keywords = (
        "armazen",
        "armazenag",
        "deposito",
        "transporte",
        "frete",
        "carga",
        "descarga",
        "arrumacao",
        "guarda",
    )
    ignored_keyword_contexts = ("pagamento", "bancario", "banco", "agencia", "conta")
    for line in normalized_for_regex.splitlines():
        normalized_line = normalize_text(line)
        if any(context in normalized_line for context in ignored_keyword_contexts):
            continue
        if any(keyword in normalized_line for keyword in keywords):
            blocks.append(clean_field(line))

    return dedupe_texts(blocks)


def dedupe_texts(texts: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []

    for text in texts:
        key = normalize_text(text)[:180]
        if not key or key in seen:
            continue
        seen.add(key)
        result.append(text)

    return result


def score_description(candidate: str) -> float:
    candidate_normalized = normalize_text(candidate)
    target_normalized = normalize_text(TARGET_SERVICE_DESCRIPTION)

    if not candidate_normalized:
        return 0.0

    return float(
        max(
            fuzz.token_set_ratio(candidate_normalized, target_normalized),
            fuzz.partial_ratio(candidate_normalized, target_normalized),
        )
    )


def find_related_description_terms(candidate: str) -> list[str]:
    candidate_normalized = normalize_text(candidate)
    found_terms: list[str] = []

    for term, patterns in RELATED_TERM_PATTERNS.items():
        if any(re.search(pattern, candidate_normalized) for pattern in patterns):
            found_terms.append(term)

    return found_terms


def description_relation_score(candidate: str) -> float:
    similarity_score = score_description(candidate)
    related_terms = find_related_description_terms(candidate)

    if not related_terms:
        return similarity_score

    keyword_score = min(100.0, 70.0 + (len(related_terms) * 8.0))
    return max(similarity_score, keyword_score)


def is_description_related(candidate: str, similarity_threshold: float) -> bool:
    if not compact_spaces(candidate):
        return False

    return (
        description_relation_score(candidate) >= similarity_threshold
        or bool(find_related_description_terms(candidate))
    )


def extract_service_info(text: str) -> tuple[str, str, float, list[str]]:
    observations: list[str] = []
    pairs = iter_service_code_description_pairs(text)
    blocks = extract_candidate_blocks(text)

    best_code = ""
    best_description = ""
    best_score = 0.0

    for code, description in pairs:
        score = description_relation_score(description)
        code_is_valid = is_valid_service_code(code)

        if code_is_valid and score >= best_score:
            best_code = display_service_code(code)
            best_description = description
            best_score = score
        elif not best_code and score > best_score:
            best_code = display_service_code(code)
            best_description = description
            best_score = score

    for block in blocks:
        score = description_relation_score(block)
        if score > best_score:
            best_description = block
            best_score = score

    target_code_candidates = find_target_service_code_matches(text)
    if target_code_candidates:
        best_code = target_code_candidates[0]
    elif not best_code:
        code_candidates = find_service_code_candidates(text)
        if code_candidates:
            best_code = display_service_code(code_candidates[0])

    if not best_description and blocks:
        best_description = blocks[0]

    if pairs:
        observations.append(f"{len(pairs)} candidato(s) de codigo/descricao encontrados.")
    else:
        observations.append("Nenhum par claro de codigo/descricao encontrado.")

    related_terms = find_related_description_terms(best_description)
    if related_terms:
        observations.append("Termos relacionados encontrados: " + ", ".join(related_terms) + ".")

    return best_code, best_description, best_score, observations


def find_service_code_candidates(text: str) -> list[str]:
    candidates: list[str] = []
    normalized_original = remove_accents_only(text)
    label_regex = re.compile(
        r"(?:codigo(?:s)?\s+(?:do|de|da)?\s*servico(?:s)?|codigos?\s+dos\s+servicos|"
        r"cod\.?\s*(?:lista\s*)?servico|codigo\s+lc\s*116|lc\s*116|"
        r"codigo\s+(?:da\s+)?atividade|atividade|subitem(?:\s+da\s+lista\s+de\s+servicos)?|"
        r"item\s+(?:da\s+)?lista\s+(?:de\s+)?servicos|lista\s+(?:de\s+)?servicos)"
        r".{0,900}",
        re.IGNORECASE | re.DOTALL,
    )

    for label_match in label_regex.finditer(normalized_original):
        window = label_match.group(0)
        for code_match in re.finditer(
            r"(?<![\d/])(?:\d{1,2}\s*[\.\-]?\s*\d{2}|\d{4})(?![\d/])",
            window,
        ):
            candidate = clean_field(code_match.group(0), 30)
            if is_plausible_service_code_format(candidate):
                candidates.append(candidate)

    unique: list[str] = []
    seen: set[str] = set()
    for candidate in candidates:
        normalized = normalize_service_code(candidate)
        if normalized in seen:
            continue
        seen.add(normalized)
        unique.append(candidate)

    return unique


def validate_result(
    service_code: str,
    service_description: str,
    similarity_threshold: float,
    text: str,
) -> str:
    if not compact_spaces(text):
        return "Erro na leitura"

    if is_valid_service_code(service_code):
        return "Código compatível"

    if is_description_related(service_description, similarity_threshold):
        return "Descrição relacionada, mas código incompatível ou vazio"

    return "Informação não coincidente"


def extraction_rank(
    service_code: str,
    service_description: str,
    similarity: float,
    similarity_threshold: float,
) -> tuple[int, int, int, int, float]:
    return (
        int(is_valid_service_code(service_code)),
        int(is_description_related(service_description, similarity_threshold)),
        int(bool(service_code)),
        int(bool(service_description)),
        similarity,
    )


def should_retry_with_ocr(
    pdf_path: Path,
    read_method: str,
    service_code: str,
    service_description: str,
    similarity_threshold: float,
    config: dict[str, Any],
) -> bool:
    if read_method != "Texto direto":
        return False
    if not bool(config.get("usar_ocr", True)):
        return False
    if not bool(config.get("usar_ocr_quando_sem_campos", True)):
        return False
    max_pdf_pages_for_ocr = config_int(config, "max_paginas_pdf_para_ocr", 20)
    if count_pdf_pages(pdf_path) > max_pdf_pages_for_ocr:
        return False
    if not service_code or not service_description:
        return True
    return not is_valid_service_code(service_code) and not is_description_related(
        service_description,
        similarity_threshold,
    )


def analyze_pdf(pdf_path: Path, config: dict[str, Any]) -> ExtractionResult:
    result = ExtractionResult(file_name=pdf_path.name)
    observations: list[str] = []

    try:
        text, read_method, ocr_confidence, read_observations = read_pdf_text(pdf_path, config)
        observations.extend(read_observations)
        result.read_method = read_method
        result.ocr_confidence = ocr_confidence

        if not compact_spaces(text):
            result.validation_status = "Erro na leitura"
            observations.append("Nao foi possivel extrair texto util do PDF.")
            result.observations = " ".join(observations)
            return result

        service_code, service_description, similarity, service_observations = extract_service_info(text)
        observations.extend(service_observations)
        similarity_threshold = float(config.get("similaridade_minima") or 75)

        retry_ocr = should_retry_with_ocr(
            pdf_path,
            read_method,
            service_code,
            service_description,
            similarity_threshold,
            config,
        )

        if retry_ocr:
            try:
                ocr_text, retry_ocr_confidence = extract_text_with_ocr(pdf_path, config)
                ocr_code, ocr_description, ocr_similarity, ocr_observations = extract_service_info(
                    ocr_text
                )
                current_rank = extraction_rank(
                    service_code,
                    service_description,
                    similarity,
                    similarity_threshold,
                )
                ocr_rank = extraction_rank(
                    ocr_code,
                    ocr_description,
                    ocr_similarity,
                    similarity_threshold,
                )

                observations.append(
                    "OCR complementar executado porque o texto direto nao trouxe os campos com seguranca."
                )
                if retry_ocr_confidence:
                    observations.append(f"Confianca media OCR complementar: {retry_ocr_confidence}%.")

                if ocr_rank > current_rank:
                    text = ocr_text
                    read_method = "OCR complementar"
                    ocr_confidence = retry_ocr_confidence
                    service_code = ocr_code
                    service_description = ocr_description
                    similarity = ocr_similarity
                    observations.extend(ocr_observations)
                    observations.append("OCR complementar melhorou a identificacao dos campos.")
                else:
                    observations.append("OCR complementar nao melhorou a identificacao dos campos.")
            except TesseractNotFoundError:
                observations.append("OCR complementar nao executado: Tesseract nao encontrado.")
            except TesseractError as error:
                observations.append(f"OCR complementar falhou: {clean_field(str(error), 250)}")
        elif (
            read_method == "Texto direto"
            and bool(config.get("usar_ocr", True))
            and bool(config.get("usar_ocr_quando_sem_campos", True))
            and (not service_code or not service_description)
        ):
            page_count = count_pdf_pages(pdf_path)
            max_pdf_pages_for_ocr = config_int(config, "max_paginas_pdf_para_ocr", 20)
            if page_count > max_pdf_pages_for_ocr:
                observations.append(
                    "OCR complementar nao executado: "
                    f"PDF tem {page_count} paginas, acima do limite de {max_pdf_pages_for_ocr}."
                )

        result.read_method = read_method
        result.ocr_confidence = ocr_confidence
        result.service_code = service_code
        result.service_description = service_description
        result.description_similarity = similarity
        result.validation_status = validate_result(
            service_code=service_code,
            service_description=service_description,
            similarity_threshold=similarity_threshold,
            text=text,
        )

        text_is_too_short = len(compact_spaces(text)) < int(
            config.get("minimo_caracteres_texto_direto") or 300
        )
        if text_is_too_short and read_method != "OCR" and not service_code and not service_description:
            result.validation_status = "Erro na leitura"
            observations.append("Texto insuficiente para uma leitura segura.")

        if not service_code:
            observations.append("Codigo do servico nao identificado.")
        if not service_description:
            observations.append("Descricao do servico nao identificada.")

        result.observations = " ".join(observations)
        return result

    except Exception as error:  # noqa: BLE001 - o processo nao pode parar por um PDF ruim.
        logging.exception("Erro ao processar %s", pdf_path)
        result.validation_status = "Erro na leitura"
        result.observations = f"Erro ao ler arquivo: {clean_field(str(error), 300)}"
        return result


def list_pdf_files(input_dir: Path) -> list[Path]:
    return sorted(path for path in input_dir.glob("*.pdf") if path.is_file())


def write_excel_file(dataframe: pd.DataFrame, output_path: Path) -> None:
    dataframe.to_excel(output_path, index=False)

    workbook = load_workbook(output_path)
    worksheet = workbook.active

    status_column = OUTPUT_COLUMNS.index("Status da validação") + 1
    green_fill = PatternFill(fill_type="solid", fgColor="C6EFCE")
    yellow_fill = PatternFill(fill_type="solid", fgColor="FFEB9C")
    red_fill = PatternFill(fill_type="solid", fgColor="FFC7CE")
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    header_font = Font(bold=True)

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row):
        status = str(row[status_column - 1].value or "")
        if status == "Código compatível":
            fill = green_fill
        elif status == "Descrição relacionada, mas código incompatível ou vazio":
            fill = yellow_fill
        else:
            fill = red_fill
        for cell in row:
            cell.fill = fill
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    for column_cells in worksheet.columns:
        header = str(column_cells[0].value or "")
        max_length = max(len(str(cell.value or "")) for cell in column_cells[:80])
        width = min(max(max_length + 2, len(header) + 2), 70)
        worksheet.column_dimensions[column_cells[0].column_letter].width = width

    worksheet.freeze_panes = "A2"
    workbook.save(output_path)


def save_excel(rows: list[dict[str, Any]], output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    dataframe = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)

    try:
        write_excel_file(dataframe, output_path)
        return output_path
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback_path = output_path.with_name(
            f"{output_path.stem}_{timestamp}{output_path.suffix}"
        )
        write_excel_file(dataframe, fallback_path)
        return fallback_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Analisa notas fiscais em PDF e gera uma planilha Excel."
    )
    parser.add_argument(
        "--config",
        default=str(CONFIG_FILE),
        help="Caminho do arquivo config.json.",
    )
    parser.add_argument(
        "--entrada",
        help="Pasta com os PDFs. Se omitido, usa pasta_entrada do config.json.",
    )
    parser.add_argument(
        "--saida",
        help="Arquivo Excel de saida. Se omitido, usa pasta_saida/nome_arquivo_saida.",
    )
    parser.add_argument(
        "--sem-ocr",
        action="store_true",
        help="Desativa OCR nesta execucao.",
    )
    parser.add_argument(
        "--limiar",
        type=float,
        help="Similaridade minima da descricao. Padrao: config.json.",
    )
    return parser.parse_args()


def main() -> int:
    setup_logging()
    args = parse_args()
    config_path = resolve_config_path(args.config)
    config = load_config(config_path)

    if args.entrada:
        config["pasta_entrada"] = args.entrada
    if args.sem_ocr:
        config["usar_ocr"] = False
    if args.limiar is not None:
        config["similaridade_minima"] = args.limiar

    configure_tesseract(config)

    input_dir = resolve_config_path(config["pasta_entrada"])
    if args.saida:
        output_path = resolve_config_path(args.saida)
    else:
        output_path = resolve_config_path(config["pasta_saida"]) / str(
            config["nome_arquivo_saida"]
        )

    if not input_dir.exists():
        print(f"Pasta de entrada nao encontrada: {input_dir}")
        return 1

    pdf_files = list_pdf_files(input_dir)
    if not pdf_files:
        print(f"Nenhum PDF encontrado em: {input_dir}")
        return 1

    print(f"Processando {len(pdf_files)} arquivo(s) em: {input_dir}")
    started_at = datetime.now()

    rows: list[dict[str, Any]] = []
    for index, pdf_path in enumerate(pdf_files, start=1):
        print(f"[{index}/{len(pdf_files)}] {pdf_path.name}")
        result = analyze_pdf(pdf_path, config)
        rows.append(result.to_row())

    saved_path = save_excel(rows, output_path)

    elapsed = datetime.now() - started_at
    if saved_path != output_path:
        print(
            "Arquivo de saida estava bloqueado. "
            f"Planilha gerada em arquivo alternativo: {saved_path}"
        )
    else:
        print(f"Planilha gerada: {saved_path}")
    print(f"Tempo total: {elapsed}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
