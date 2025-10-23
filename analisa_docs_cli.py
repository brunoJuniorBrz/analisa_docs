# analisa_docs_cli.py
# -----------------------------------------------------------------------------
# Requisitos (pip):
#   pip install requests tqdm chardet pandas openpyxl python-docx PyPDF2 reportlab
#
# How-to (uso rápido):
#   1) Coloque os documentos em 'entrada/' (o script cria se não existir).
#   2) Rode: python analisa_docs_cli.py
#      - Opções: --entrada, --saida, --modelo, --temperatura, --timeout,
#                --max-retries, --max-chars, --ollama-url, --dry-run
#   3) Relatórios em PDF serão gerados em 'relatorios_gerados/'.
#   4) Logs detalhados em 'logs/app.log'.
# -----------------------------------------------------------------------------

import argparse
import os
import sys
import json
import time
import re
import logging
import traceback
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Optional, Any, Tuple
from collections import Counter

import requests
from tqdm import tqdm
import chardet
import pandas as pd
from docx import Document
from PyPDF2 import PdfReader

from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    PageBreak,
    ListFlowable,
    ListItem,
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib import colors


# ------------------------------- Utilitários ------------------------------- #


def setup_logging(log_path: str) -> logging.Logger:
    """Configura logging em arquivo e console; cria pastas automaticamente."""
    log_file = Path(log_path)
    log_file.parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger("AnalisaDocsPro")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fh = logging.FileHandler(str(log_file), encoding="utf-8")
    fh.setLevel(logging.INFO)
    fmt_file = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(name)s | %(message)s"
    )
    fh.setFormatter(fmt_file)
    logger.addHandler(fh)

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    fmt_console = logging.Formatter("%(levelname)s: %(message)s")
    ch.setFormatter(fmt_console)
    logger.addHandler(ch)

    return logger


def safe_mkdir(path: str) -> None:
    """Cria diretório (e pais) se não existir."""
    Path(path).mkdir(parents=True, exist_ok=True)


def slugify(text: str) -> str:
    """Converte texto em slug seguro (minúsculo, hífens)."""
    text = text.strip().lower()
    text = re.sub(r"[\s/\\]+", "-", text)
    text = re.sub(r"[^a-z0-9\\-]+", "", text)
    text = re.sub(r"-{2,}", "-", text).strip("-")
    return text or "categoria"


def truncate_text(text: str, limit: int) -> str:
    """Trunca texto respeitando limite de caracteres."""
    if text is None:
        return ""
    if len(text) <= limit:
        return text
    return text[: max(0, limit - 12)] + " […truncado]"


def detect_encoding(path: str) -> str:
    """Detecta encoding com chardet; fallback para utf-8 ou latin-1."""
    try:
        with open(path, "rb") as f:
            raw = f.read(200000)
        res = chardet.detect(raw)
        enc = res.get("encoding") or "utf-8"
        enc = enc.replace("ascii", "utf-8")
        return enc
    except Exception:
        return "utf-8"


def validar_extracao(arquivo: Dict[str, Any]) -> str:
    """Verifica se a extração de texto parece consistente."""
    conteudo = arquivo.get("conteudo") or ""
    comprimento_real = arquivo.get("conteudo_len", len(conteudo))
    if not conteudo.strip():
        return "ALERTA: Texto vazio ou não legível"
    if comprimento_real < 100:
        return "ALERTA: Extração curta (pode ter falhado)"
    if conteudo.count("�") > 10:
        return "ALERTA: Possível problema de encoding"
    return "OK"


DATE_REGEX = re.compile(r"\b\d{2}/\d{2}/\d{4}\b")
CNPJ_REGEX = re.compile(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b")
VALOR_REGEX = re.compile(r"(?:R\$ ?)?\d[\d\.\,]*,\d{2}")


def auto_extract_metadata(doc: Dict[str, Any]) -> Dict[str, Any]:
    """Extrai dados básicos (datas, valores, CNPJs) e gera insights heurísticos."""
    conteudo = doc.get("conteudo") or ""
    datas = sorted(set(DATE_REGEX.findall(conteudo)))
    cnpjs = sorted(set(CNPJ_REGEX.findall(conteudo)))
    valores = sorted(set(VALOR_REGEX.findall(conteudo)))
    insights: List[str] = []
    hoje = datetime.now().date()

    for match in DATE_REGEX.finditer(conteudo):
        contexto = conteudo[max(0, match.start() - 25) : match.end() + 25].lower()
        if "venc" in contexto:
            try:
                data_obj = datetime.strptime(match.group(), "%d/%m/%Y").date()
            except ValueError:
                continue
            diff = (hoje - data_obj).days
            if diff > 0:
                insights.append(
                    f"Possível vencimento em {match.group()} atrasado há {diff} dia(s)."
                )
            elif diff < 0:
                insights.append(
                    f"Possível vencimento em {match.group()} previsto para daqui a {-diff} dia(s)."
                )
            else:
                insights.append("Há um documento com vencimento hoje.")

    if "juros" in conteudo.lower():
        insights.append("Documento menciona juros; avaliar impacto financeiro.")
    if "multa" in conteudo.lower():
        insights.append("Documento menciona multa; revisar condições contratuais.")

    return {
        "datas": datas,
        "cnpjs": cnpjs,
        "valores": valores,
        "insights": insights,
    }


# ------------------------------- Leitura de arquivos ------------------------------- #


def read_pdf(path: str, logger: logging.Logger) -> Tuple[str, int]:
    """Extrai texto de PDF com PyPDF2 e informa quantidade de páginas."""
    reader = PdfReader(path)
    texts: List[str] = []
    for i, page in enumerate(reader.pages):
        try:
            extracted = page.extract_text() or ""
            if extracted:
                texts.append(extracted)
        except Exception as exc:
            logger.warning(f"Falha ao extrair texto da página {i} de '{path}': {exc}")
    full = "\n".join(texts).strip()
    if not full:
        logger.warning(f"PDF sem texto (possível OCR necessário): {path}")
    return full, len(reader.pages)


def read_excel(path: str, logger: logging.Logger) -> str:
    """Lê todas as abas do Excel e concatena como texto tabular."""
    try:
        sheets: Dict[str, pd.DataFrame] = pd.read_excel(
            path, sheet_name=None, engine="openpyxl"
        )
    except Exception:
        logger.info(f"Tentando ler Excel sem engine explícito: {path}")
        sheets = pd.read_excel(path, sheet_name=None)
    parts: List[str] = []
    for sheet_name, df in sheets.items():
        try:
            parts.append(f"--- [ABA: {sheet_name}] ---")
            parts.append(df.to_string(index=False))
        except Exception as exc:
            logger.warning(
                f"Falha ao converter aba '{sheet_name}' de '{path}': {exc}"
            )
    return "\n".join(parts)


def read_word(path: str, logger: logging.Logger) -> str:
    """Lê documento DOCX concatenando parágrafos."""
    doc = Document(path)
    paragraphs = [p.text for p in doc.paragraphs if p.text]
    return "\n".join(paragraphs)


def read_textlike(path: str, logger: logging.Logger) -> str:
    """Lê texto simples detectando encoding."""
    encoding = detect_encoding(path)
    try:
        with open(path, "r", encoding=encoding, errors="replace") as handle:
            return handle.read()
    except UnicodeDecodeError:
        with open(path, "r", encoding="latin-1", errors="replace") as handle:
            return handle.read()


def _classify_extension(ext: str) -> Optional[str]:
    """Classifica extensão do arquivo."""
    ext = ext.lower()
    if ext == ".pdf":
        return "pdf"
    if ext in {".xlsx", ".xls"}:
        return "excel"
    if ext == ".docx":
        return "word"
    if ext in {".txt", ".csv", ".md", ".ini", ".cfg", ".json", ".yml", ".yaml"}:
        return "texto"
    if ext in {".py", ".js", ".ts"}:
        return "codigo"
    return None


def scan_folder(input_dir: str, max_chars: int, logger: logging.Logger) -> List[Dict[str, Any]]:
    """Escaneia pasta recursivamente, lendo arquivos suportados."""
    input_path = Path(input_dir)
    if not input_path.exists():
        return []

    files: List[Path] = []
    for root, _, filenames in os.walk(input_path):
        for fname in filenames:
            path = Path(root) / fname
            if _classify_extension(path.suffix):
                files.append(path)

    documents: List[Dict[str, Any]] = []
    for file_path in tqdm(files, desc="Lendo arquivos", unit="arquivo"):
        relative = file_path.relative_to(input_path).as_posix()
        file_type = _classify_extension(file_path.suffix)
        if not file_type:
            continue
        size_kb = int(round(file_path.stat().st_size / 1024.0)) if file_path.exists() else 0

        try:
            extracted = ""
            page_count: Optional[int] = None
            if file_type == "pdf":
                extracted, page_count = read_pdf(str(file_path), logger)
            elif file_type == "excel":
                extracted = read_excel(str(file_path), logger)
            elif file_type == "word":
                extracted = read_word(str(file_path), logger)
            else:
                extracted = read_textlike(str(file_path), logger)
        except Exception:
            logger.exception(f"Falha ao ler arquivo: {file_path}")
            continue

        full_length = len(extracted or "")
        content = truncate_text(extracted, max_chars)
        documents.append(
            {
                "nome": relative,
                "tipo": file_type,
                "conteudo": content,
                "conteudo_len": full_length,
                "tamanho_kb": size_kb,
                "paginas": page_count,
            }
        )
    documents.sort(key=lambda item: (item.get("tamanho_kb", 0), item.get("nome", "")))
    return documents


def create_batches(docs: List[Dict[str, Any]], max_batch_chars: int) -> List[List[Dict[str, Any]]]:
    """Divide documentos em lotes respeitando um teto de caracteres acumulados."""
    if max_batch_chars <= 0:
        return [docs]

    batches: List[List[Dict[str, Any]]] = []
    current_batch: List[Dict[str, Any]] = []
    current_total = 0

    for doc in docs:
        content = doc.get("conteudo") or ""
        doc_len = len(content)

        if current_batch and current_total + doc_len > max_batch_chars:
            batches.append(current_batch)
            current_batch = []
            current_total = 0

        current_batch.append(doc)
        current_total += doc_len

    if current_batch:
        batches.append(current_batch)

    return batches


# ------------------------------- IA / Prompt ------------------------------- #


EXTRACTION_PROMPT = """Você é um analista de documentos especializado.

REGRAS IMPORTANTES:
1. Cada arquivo deve ter APENAS UMA categoria principal.
2. Se um arquivo tiver múltiplos aspectos, escolha o MAIS RELEVANTE.
3. Se não conseguir identificar, categorize como "Não Classificado".
4. Sempre extraia: datas, valores monetários, nomes, CNPJs.

CATEGORIAS PERMITIDAS:
- Financeiro
- Jurídico
- Literário
- Técnico
- Comercial
- Pessoal
- Não Classificado

FORMATO DE RESPOSTA (APENAS JSON VÁLIDO):
{
"documentos": [
  {
    "arquivo": "nome.ext",
    "categoria_principal": "Nome da Categoria",
    "confianca": "alta|media|baixa",
    "resumo": "descrição em 1-2 linhas",
    "dados_extraidos": {
      "datas": ["..."],
      "valores": ["..."],
      "cnpjs": ["..."],
      "nomes": ["..."]
    }
  }
]
}

REGRAS ADICIONAIS:
- Utilize apenas informações presentes no texto fornecido.
- Se algum campo não existir, retorne lista vazia.
- Use sempre letras minúsculas para confiança: "alta", "media" ou "baixa".
- Finalize a resposta com a string literal `JSON_END`.
"""

HUMANIZED_PROMPT = """Você é um consultor sênior experiente, amigável e curioso. Sua missão é transformar dados estruturados em um relatório útil, humano e acionável.

REGRAS DE OURO:
1. Fale como um amigo inteligente: use "você", "seu", "encontrei".
2. Identifique problemas, urgências e oportunidades – nada de listar dados frios.
3. Sugira ações práticas, priorizadas, com senso de urgência quando necessário.
4. Faça conexões entre documentos; mostre padrões e histórias.
5. Seja honesto: se algo estiver confuso, peça confirmação ao usuário.

ESTRUTURA DO RELATÓRIO (em Markdown):
# [Emoji] [Título Chamativo]
[Parágrafo inicial humanizado explicando o panorama geral]

## 📋 O Que Descobri:
- [Insights relevantes, não apenas dados]

## ⚠️ Pontos de Atenção:
- [Problemas, riscos, inconsistências]

## 💡 Plano de Ação:
1. [Ação prioritária]
2. [Próximo passo]
3. [Seguimento]

## 🔗 Conexões:
- [Relações entre documentos e padrões]

ORIENTAÇÕES ESPECIAIS:
- Financeiro: destaque valores atuais, atrasos, juros, riscos de protesto, impacto.
- Jurídico: detalhe partes envolvidas, obrigações, prazos críticos e riscos.
- Literário: comente narrativa, personagens, consistência e próximos passos criativos.
- Técnico: explique finalidade, componentes, riscos operacionais, recomendações técnicas.
- Comercial: enfoque em propostas, políticas, oportunidades de negócio.
- Quando não tiver certeza, ofereça hipóteses e convide o usuário a confirmar.
- Use emojis contextuais (💰, ⚠️, ✅, 📚, 🔍, 💡, 🎯, etc.) para dar vida ao texto.

SAÍDA ESPERADA:
Retorne APENAS JSON válido:
{
  "relatorio_markdown": "...",
  "alertas": ["..."]  // lista opcional com alertas importantes
}
Use SOMENTE essas duas chaves. Todo o relatório deve estar dentro de `relatorio_markdown`.
NÃO escreva nada fora do JSON. Sem comentários, sem Markdown solto.
Finalize com `JSON_END`.
"""


def build_extraction_prompt(
    docs: List[Dict[str, Any]],
    batch_index: int,
    total_batches: int,
) -> str:
    """Instrui a IA a classificar e extrair dados de um lote de documentos."""
    header = EXTRACTION_PROMPT.strip()
    total_chars = sum(len(doc.get("conteudo") or "") for doc in docs)
    lines: List[str] = [
        header,
        "",
        f"Contexto do lote: {batch_index + 1}/{total_batches}. Total aproximado de caracteres: {total_chars}.",
        "Documentos a analisar:",
    ]

    for doc in docs:
        nome = doc.get("nome", "desconhecido")
        tipo = doc.get("tipo", "texto")
        tamanho = doc.get("tamanho_kb", 0)
        paginas = doc.get("paginas")
        validacao = doc.get("validacao_extracao", "sem validação")
        conteudo = doc.get("conteudo") or ""
        sample = conteudo[:1300] or "[Sem texto legível extraído deste arquivo]"
        lines.append(
            f"\n---\nARQUIVO: {nome}\nTipo: {tipo}\nTamanho (KB): {tamanho}\nPaginas: {paginas if paginas is not None else 'desconhecido'}\n"
            f"Validação da extração: {validacao}\nTrecho (limitado a 1300 caracteres):\n{sample}\n"
        )

    lines.append("Relembre: responda APENAS com o JSON no formato solicitado seguido de `JSON_END`.")
    return "\n".join(lines)


def call_ollama(
    prompt: str,
    url: str,
    model: str,
    temperatura: float,
    timeout: int,
    max_retries: int,
    logger: logging.Logger,
    num_predict: int = 1024,
) -> str:
    """Chama Ollama local, respeitando retries e timeout."""
    endpoint = url.rstrip("/") + "/api/generate"
    payload = {
        "model": model,
        "prompt": prompt,
        "stream": False,
        "options": {
            "temperature": float(temperatura),
            "num_predict": int(num_predict),
        },
    }
    headers = {"Content-Type": "application/json"}
    last_error: Optional[str] = None

    for attempt in range(1, max_retries + 2):
        try:
            response = requests.post(
                endpoint,
                headers=headers,
                data=json.dumps(payload),
                timeout=(timeout, timeout),
            )
            if response.status_code != 200:
                last_error = f"HTTP {response.status_code} - {response.text[:500]}"
                logger.warning(f"Tentativa {attempt}: {last_error}")
                time.sleep(1.0)
                continue
            payload_json = response.json()
            text = payload_json.get("response", "")
            if not text:
                text = payload_json.get("message", "") or json.dumps(
                    payload_json, ensure_ascii=False
                )
            return text
        except requests.Timeout:
            last_error = f"Timeout após {timeout}s (tentativa {attempt})"
            logger.warning(last_error)
            time.sleep(1.0)
        except requests.RequestException as exc:
            last_error = f"Erro de rede: {exc}"
            logger.warning(f"Tentativa {attempt}: {last_error}")
            time.sleep(1.0)
        except Exception:
            last_error = "Exceção inesperada"
            logger.warning(f"Tentativa {attempt}: {traceback.format_exc()}")
            time.sleep(1.0)

    raise RuntimeError(
        f"Falha ao chamar Ollama após múltiplas tentativas. Último erro: {last_error}"
    )


# ------------------------------- JSON robusto ------------------------------- #


def _extract_json_block(raw: str) -> Optional[str]:
    """Extrai bloco JSON cercado por ``` ou entre chaves."""
    if not raw:
        return None
    fenced = re.search(
        r"```json\s*(\{.*?\})\s*```", raw, flags=re.DOTALL | re.IGNORECASE
    )
    if fenced:
        return fenced.group(1).strip()
    generic = re.search(r"```\s*(\{.*?\})\s*```", raw, flags=re.DOTALL)
    if generic:
        return generic.group(1).strip()
    first = raw.find("{")
    last = raw.rfind("}")
    if first != -1 and last != -1 and last > first:
        return raw[first : last + 1].strip()
    return None


def _balance_braces(text: str) -> str:
    """Balanceia chaves para pequenos desvios."""
    if not text:
        return text
    open_count = text.count("{")
    close_count = text.count("}")
    if open_count > close_count:
        text = text + ("}" * (open_count - close_count))
    elif close_count > open_count:
        excess = close_count - open_count
        for _ in range(excess):
            idx = text.rfind("}")
            if idx != -1:
                text = text[:idx] + text[idx + 1 :]
    return text


def parse_json_safely(raw: str, logger: logging.Logger) -> Dict[str, Any]:
    """Tenta carregar JSON usando heurísticas progressivas."""
    if not raw:
        raise ValueError("Resposta vazia da IA.")

    stripped = raw.strip()
    if stripped.endswith("JSON_END"):
        raw = stripped[: -len("JSON_END")].rstrip()

    try:
        return json.loads(raw)
    except Exception:
        pass

    candidate = _extract_json_block(raw)
    if candidate:
        try:
            return json.loads(candidate)
        except Exception:
            balanced = _balance_braces(candidate)
            try:
                return json.loads(balanced)
            except Exception:
                logger.debug("Falha no carregamento do bloco JSON identificado.")

    if candidate is None:
        candidate = raw
    balanced = _balance_braces(candidate)
    try:
        return json.loads(balanced)
    except Exception as exc:
        logger.error("Falha ao interpretar a resposta da IA como JSON.")
        snippet = (raw or "")[:1000]
        try:
            snippet.encode(sys.stdout.encoding or "utf-8")
        except Exception:
            snippet = snippet.encode("ascii", errors="ignore").decode("ascii", errors="ignore")
        logger.error("Resposta bruta (início): %s", snippet)
        raise ValueError("Não foi possível extrair JSON válido da resposta.") from exc


# ------------------------------- Markdown -> PDF ------------------------------- #


def markdown_to_story(title: str, md: str, logger: logging.Logger) -> List[Any]:
    """Converte markdown simples em Flowables."""
    styles = getSampleStyleSheet()
    base = ParagraphStyle(
        "Base",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11,
        leading=14,
    )
    h1 = ParagraphStyle(
        "H1",
        parent=base,
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=20,
        textColor=colors.HexColor("#2c3e50"),
        spaceAfter=10,
        spaceBefore=6,
    )
    h2 = ParagraphStyle(
        "H2",
        parent=base,
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=17,
        spaceAfter=6,
        spaceBefore=6,
    )
    h3 = ParagraphStyle(
        "H3",
        parent=base,
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=16,
        spaceAfter=4,
        spaceBefore=4,
    )
    body = ParagraphStyle(
        "Body",
        parent=base,
        spaceAfter=6,
    )

    story: List[Any] = []

    resolved_title = title.strip() if title else "Relatório"
    lines = (md or "").splitlines()
    if lines and lines[0].lstrip().startswith("# "):
        resolved_title = lines[0].lstrip()[2:].strip()
        lines = lines[1:]

    story.append(Paragraph(resolved_title, h1))
    story.append(Spacer(1, 0.3 * cm))

    i = 0
    bullets: List[str] = []

    def flush_bullets():
        nonlocal bullets
        if bullets:
            items = [
                ListItem(
                    Paragraph(re.sub(r"^-+\s*", "", item).strip(), body),
                    leftIndent=10,
                )
                for item in bullets
            ]
            story.append(
                ListFlowable(items, bulletType="bullet", start="•", leftIndent=12)
            )
            story.append(Spacer(1, 0.15 * cm))
            bullets = []

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped:
            flush_bullets()
            story.append(Spacer(1, 0.1 * cm))
            i += 1
            continue
        if stripped.startswith("### "):
            flush_bullets()
            story.append(Paragraph(stripped[4:].strip(), h3))
            i += 1
            continue
        if stripped.startswith("## "):
            flush_bullets()
            story.append(Paragraph(stripped[3:].strip(), h2))
            i += 1
            continue
        if stripped.startswith("# "):
            flush_bullets()
            story.append(Paragraph(stripped[2:].strip(), h1))
            i += 1
            continue
        if re.match(r"^-{1,}\s+", stripped):
            bullets.append(stripped)
            i += 1
            continue
        flush_bullets()
        story.append(Paragraph(stripped, body))
        i += 1

    flush_bullets()
    return story


def save_pdf_from_markdown(title: str, md: str, output_path: str, logger: logging.Logger) -> None:
    """Salva markdown renderizado em PDF."""
    safe_mkdir(Path(output_path).parent.as_posix())
    story = markdown_to_story(title, md, logger)
    document = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=2 * cm,
        rightMargin=2 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
        title=title or "Relatório",
        author="AnalisaDocs Pro",
    )
    generated_at = datetime.now().strftime("%d/%m/%Y %H:%M")

    def on_page(canvas, doc_obj):
        footer = f"Gerado em: {generated_at}"
        canvas.setFont("Helvetica", 9)
        x_pos = doc_obj.leftMargin
        y_pos = doc_obj.bottomMargin - 0.75 * cm
        canvas.setFillColor(colors.grey)
        canvas.drawString(x_pos, y_pos, footer)
        canvas.setFillColor(colors.black)

    document.build(story, onFirstPage=on_page, onLaterPages=on_page)


def generate_reports(
    final_markdown: str,
    output_dir: str,
    logger: logging.Logger,
) -> List[str]:
    """Gera o PDF consolidado a partir de markdown já preparado."""
    safe_mkdir(output_dir)
    output_path = Path(output_dir) / "relatorio_analisa_docs_consolidado.pdf"
    try:
        save_pdf_from_markdown(
            "Análise Inteligente dos Documentos",
            final_markdown,
            str(output_path),
            logger,
        )
        logger.info("Relatório consolidado salvo em %s.", output_path)
        return [str(output_path)]
    except Exception:
        logger.exception("Falha ao gerar o relatório consolidado em PDF.")
        return []


def build_fallback_classifications(docs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Gera classificação básica quando a IA não responde."""
    fallback: List[Dict[str, Any]] = []
    for doc in docs:
        fallback.append(
            {
                "arquivo": doc.get("nome", "desconhecido"),
                "categoria_principal": "Não Classificado",
                "confianca": "baixa",
                "resumo": "Classificação local: não foi possível obter análise da IA.",
                "dados_extraidos": {
                    "datas": [],
                    "valores": [],
                    "cnpjs": [],
                    "nomes": [],
                },
                "insights_automaticos": [],
            }
        )
    return fallback


def compute_processing_stats(
    documentos: List[Dict[str, Any]],
    analises: Dict[str, Dict[str, Any]],
    total_batches: int,
    inicio: float,
    fim: float,
) -> Dict[str, Any]:
    """Calcula estatísticas gerais do processamento."""
    tempo_total = max(fim - inicio, 0.0)
    total_kb = sum(doc.get("tamanho_kb", 0) for doc in documentos)
    total_mb = total_kb / 1024.0
    total_paginas = sum(doc.get("paginas") or 0 for doc in documentos)
    falhas = sum(1 for doc in documentos if doc.get("validacao_extracao") != "OK")
    categorias = Counter(
        (item.get("categoria_principal") or "Não Classificado")
        for item in analises.values()
    )
    cnpj_counter: Counter[str] = Counter()
    auto_insights: List[str] = []
    for doc in documentos:
        auto_data = doc.get("auto_extracao") or {}
        cnpj_counter.update(auto_data.get("cnpjs", []))
        auto_insights.extend(doc.get("insights_automaticos") or [])
    auto_insights = list(dict.fromkeys(auto_insights))

    stats = {
        "tempo_total_segundos": tempo_total,
        "tempo_total_formatado": f"{tempo_total:.1f} s",
        "total_documentos": len(documentos),
        "total_lotes": total_batches,
        "total_mb": round(total_mb, 2),
        "total_paginas": total_paginas,
        "falhas_extracao": falhas,
        "categorias": dict(categorias),
        "insights_automaticos": auto_insights,
    }
    if cnpj_counter:
        stats["cnpj_counts"] = dict(cnpj_counter)
    return stats


def build_humanized_prompt(
    analises: Dict[str, Dict[str, Any]],
    documentos: List[Dict[str, Any]],
    stats: Dict[str, Any],
) -> str:
    """Monta prompt para geração do relatório humanizado."""
    payload = {
        "documentos": list(analises.values()),
        "stats": stats,
        "validacoes": {
            doc["nome"]: doc.get("validacao_extracao", "sem informação")
            for doc in documentos
        },
        "metadata": [
            {
                "nome": doc["nome"],
                "tipo": doc.get("tipo"),
                "tamanho_kb": doc.get("tamanho_kb"),
                "paginas": doc.get("paginas"),
                "validacao": doc.get("validacao_extracao"),
            }
            for doc in documentos
        ],
    }
    dados_json = json.dumps(payload, ensure_ascii=False, indent=2)
    return (
        HUMANIZED_PROMPT.strip()
        + "\n\nDados estruturados disponíveis:\n```json\n"
        + dados_json
        + "\n```\nRetorne APENAS o JSON indicado e finalize com `JSON_END`."
    )


def fallback_human_markdown(
    analises: Dict[str, Dict[str, Any]],
    stats: Dict[str, Any],
) -> str:
    """Constrói um relatório básico caso a IA humanizada falhe."""
    lines: List[str] = [
        "# 📊 Análise Inteligente (Fallback)",
        "",
        f"- Tempo total: {stats.get('tempo_total_formatado')}",
        f"- Documentos analisados: {stats.get('total_documentos', 0)}",
        f"- Categorias identificadas: {len(stats.get('categorias', {}))}",
        "",
        "## 📋 Resumo das Classificações",
    ]
    for nome, item in analises.items():
        lines.append(
            f"- `{nome}` → {item.get('categoria_principal', 'Não Classificado')} "
            f"(confiança {item.get('confianca', 'desconhecida')})"
        )
    lines.append("")
    lines.append("## ⚠️ Pontos de Atenção")
    lines.append("- Relatório gerado localmente porque a IA não respondeu corretamente.")
    lines.append("")
    lines.append("## 💡 Próximos Passos")
    lines.append("1. Revise os documentos sinalizados com baixa confiança.")
    lines.append("2. Execute novamente após ajustar os arquivos problemáticos.")
    return "\n".join(lines)


def compose_final_markdown(
    human_markdown: str,
    analises: Dict[str, Dict[str, Any]],
    documentos: List[Dict[str, Any]],
    stats: Dict[str, Any],
    alertas: Optional[List[str]],
) -> str:
    """Mescla cabeçalho técnico, alertas e relatório humanizado em Markdown."""
    gerado_em = datetime.now().strftime("%d/%m/%Y %H:%M")
    lines: List[str] = [
        "# 📊 Relatório de Análise Inteligente",
        f"**Gerado em:** {gerado_em}",
        f"**Tempo total:** {stats.get('tempo_total_formatado', 'n/d')}",
        f"**Total de arquivos:** {stats.get('total_documentos', 0)}",
        f"**Categorias identificadas:** {len(stats.get('categorias', {}))}",
        f"**Tamanho total:** {stats.get('total_mb', 0)} MB",
        f"**Páginas processadas:** {stats.get('total_paginas', 0)}",
        f"**Falhas de extração:** {stats.get('falhas_extracao', 0)}",
        "",
    ]

    if alertas:
        lines.append("## 🚨 Alertas Importantes")
        for alerta in alertas:
            lines.append(f"- {alerta}")
        lines.append("")

    if stats.get("cnpj_counts"):
        lines.append("## 🧾 CNPJs Detectados")
        lines.append("| CNPJ | Ocorrências |")
        lines.append("| --- | --- |")
        for cnpj, count in sorted(stats["cnpj_counts"].items(), key=lambda x: (-x[1], x[0])):
            lines.append(f"| {cnpj} | {count} |")
        lines.append("")

    if stats.get("insights_automaticos"):
        lines.append("## 🤖 Insights Automáticos")
        for insight in stats["insights_automaticos"]:
            lines.append(f"- {insight}")
        lines.append("")

    # Status de extração
    lines.append("## 🧪 Status de Extração")
    lines.append("| Arquivo | Categoria | Confiança | Validação |")
    lines.append("| --- | --- | --- | --- |")
    for doc in documentos:
        nome = doc["nome"]
        analise = analises.get(nome, {})
        categoria = analise.get("categoria_principal", "Não Classificado")
        confianca = analise.get("confianca", "desconhecida")
        validacao = doc.get("validacao_extracao", "sem informação")
        lines.append(f"| {nome} | {categoria} | {confianca} | {validacao} |")
    lines.append("")

    # Dados estruturados por arquivo
    lines.append("## 📂 Dados Estruturados por Arquivo")
    for doc in documentos:
        nome = doc["nome"]
        analise = analises.get(nome, {})
        dados = analise.get("dados_extraidos") or {}
        lines.append(f"### 📄 {nome}")
        lines.append(f"- Categoria: {analise.get('categoria_principal', 'Não Classificado')}")
        lines.append(f"- Confiança: {analise.get('confianca', 'desconhecida')}")
        if analise.get("resumo"):
            lines.append(f"- Resumo: {analise['resumo']}")
        if dados:
            lines.append("  - Datas: " + (", ".join(dados.get("datas", [])) or "nenhuma"))
            lines.append("  - Valores: " + (", ".join(dados.get("valores", [])) or "nenhum"))
            lines.append("  - CNPJs: " + (", ".join(dados.get("cnpjs", [])) or "nenhum"))
            lines.append("  - Nomes: " + (", ".join(dados.get("nomes", [])) or "nenhum"))
        preview = analise.get("previsualizacao")
        if preview:
            trecho = preview.replace("\n", " ").strip()
            if len(trecho) > 300:
                trecho = trecho[:300].rstrip() + "..."
            lines.append(f"  - Trecho: {trecho}")
        if analise.get("insights_automaticos"):
            lines.append("  - Insights automáticos: " + "; ".join(analise["insights_automaticos"]))
        lines.append("")

    lines.append("---")
    lines.append("")
    lines.append(human_markdown.strip())
    return "\n".join(lines).strip()


# ------------------------------- CLI principal ------------------------------- #


def main():
    parser = argparse.ArgumentParser(
        description="AnalisaDocs Pro - MVP CLI com IA local via Ollama"
    )
    parser.add_argument("--entrada", default="entrada", help="Pasta de entrada")
    parser.add_argument("--saida", default="relatorios_gerados", help="Pasta de saída")
    parser.add_argument("--modelo", default="llama3.2", help="Modelo Ollama")
    parser.add_argument("--temperatura", type=float, default=0.2, help="Temperatura")
    parser.add_argument("--timeout", type=int, default=60, help="Timeout em segundos")
    parser.add_argument("--max-retries", type=int, default=2, help="Tentativas extras")
    parser.add_argument("--max-chars", type=int, default=10000, help="Limite de caracteres por arquivo")
    parser.add_argument(
        "--max-batch-chars",
        type=int,
        default=20000,
        help="Limite aproximado de caracteres somados por lote enviado à IA",
    )
    parser.add_argument("--ollama-url", default="http://localhost:11434", help="URL do Ollama")
    parser.add_argument("--dry-run", action="store_true", help="Somente inventaria arquivos")
    args = parser.parse_args()

    safe_mkdir(args.entrada)
    safe_mkdir(args.saida)
    safe_mkdir("logs")

    logger = setup_logging("logs/app.log")
    logger.info("Inicializando AnalisaDocs Pro (MVP CLI).")

    documents = scan_folder(args.entrada, args.max_chars, logger)
    print(
        f"Entrada: {Path(args.entrada).resolve().as_posix()} | Saída: {Path(args.saida).resolve().as_posix()}"
    )
    print(f"Arquivos encontrados: {len(documents)}")

    if not documents:
        print("Nenhum arquivo encontrado na pasta de entrada. Encerrando.")
        sys.exit(0)

    if args.dry_run:
        print("\nInventário de arquivos (dry-run):")
        for doc in documents:
            print(f"- {doc['nome']} | tipo={doc['tipo']} | ~{doc['tamanho_kb']} KB")
        print("\nDry-run concluído. Nenhuma chamada à IA foi feita.")
        sys.exit(0)

    # Validação da extração para cada arquivo
    for doc in documents:
        doc["validacao_extracao"] = validar_extracao(doc)
        auto = auto_extract_metadata(doc)
        doc["auto_extracao"] = {
            "datas": auto.get("datas", []),
            "valores": auto.get("valores", []),
            "cnpjs": auto.get("cnpjs", []),
        }
        doc["insights_automaticos"] = auto.get("insights", [])

    start_time = time.time()
    batches = create_batches(documents, args.max_batch_chars)
    total_batches = len(batches)
    print(f"Lotes a processar: {total_batches}")
    logger.info("Total de lotes a processar: %d", total_batches)

    name_exact = {doc["nome"]: doc["nome"] for doc in documents}
    doc_lookup = {doc["nome"]: doc for doc in documents}
    name_lower = {doc["nome"].lower(): doc["nome"] for doc in documents}
    name_basename = {Path(doc["nome"]).name: doc["nome"] for doc in documents}
    analysis_map: Dict[str, Dict[str, Any]] = {}

    def resolve_nome(nome_resp: str) -> Optional[str]:
        if not nome_resp:
            return None
        if nome_resp in name_exact:
            return nome_resp
        if nome_resp.lower() in name_lower:
            return name_lower[nome_resp.lower()]
        base = Path(nome_resp).name
        if base in name_basename:
            return name_basename[base]
        # tentativa adicional: remover espaços extras
        trimmed = nome_resp.strip()
        if trimmed in name_exact:
            return trimmed
        return None

    for idx, batch_docs in enumerate(batches):
        logger.info(
            "Processando lote %d/%d com %d arquivo(s).",
            idx + 1,
            total_batches,
            len(batch_docs),
        )
        print(
            f"\n>> Processando lote {idx + 1}/{total_batches} ({len(batch_docs)} arquivo(s))..."
        )

        try:
            prompt = build_extraction_prompt(batch_docs, idx, total_batches)
            raw_response = call_ollama(
                prompt=prompt,
                url=args.ollama_url,
                model=args.modelo,
                temperatura=args.temperatura,
                timeout=args.timeout,
                max_retries=args.max_retries,
                logger=logger,
                num_predict=768,
            )
            parsed = parse_json_safely(raw_response, logger)
            documentos_classificados = parsed.get("documentos", [])
            if not isinstance(documentos_classificados, list) or not documentos_classificados:
                logger.warning(
                    "Lote %d retornou JSON sem 'documentos'. Aplicando fallback local.",
                    idx + 1,
                )
                documentos_classificados = build_fallback_classifications(batch_docs)
        except Exception:
            logger.exception("Falha na etapa de IA para o lote %d.", idx + 1)
            print(
                f"Aviso: lote {idx + 1} não pôde ser interpretado pela IA. Gerando fallback local."
            )
            documentos_classificados = build_fallback_classifications(batch_docs)

        resolved_now: set[str] = set()

        for item in documentos_classificados:
            nome_resp = item.get("arquivo")
            chave = resolve_nome(nome_resp)
            if not chave:
                logger.warning(
                    "Documento não reconhecido na resposta da IA: %s", nome_resp
                )
                continue
            dados_brutos = item.get("dados_extraidos") or {}

            def _normalizar_lista(chave_dado: str) -> List[str]:
                valor = dados_brutos.get(chave_dado, [])
                if isinstance(valor, list):
                    return [str(v).strip() for v in valor if str(v).strip()]
                if valor in (None, "", []):
                    return []
                return [str(valor).strip()]

            dados_extraidos = {
                "datas": _normalizar_lista("datas"),
                "valores": _normalizar_lista("valores"),
                "cnpjs": _normalizar_lista("cnpjs"),
                "nomes": _normalizar_lista("nomes"),
            }

            analisado = {
                "arquivo": chave,
                "categoria_principal": item.get("categoria_principal", "Não Classificado"),
                "confianca": (item.get("confianca") or "desconhecida").lower(),
                "resumo": item.get("resumo", ""),
                "dados_extraidos": dados_extraidos,
            }
            doc_info = doc_lookup.get(chave, {})
            analisado.update(
                {
                    "tipo": doc_info.get("tipo"),
                    "tamanho_kb": doc_info.get("tamanho_kb"),
                    "paginas": doc_info.get("paginas"),
                    "validacao_extracao": doc_info.get("validacao_extracao"),
                    "previsualizacao": (doc_info.get("conteudo") or "")[:600],
                }
            )
            auto_data = doc_info.get("auto_extracao") or {}
            for chave_lista in ("datas", "valores", "cnpjs"):
                existentes = set(analisado["dados_extraidos"].get(chave_lista, []))
                existentes.update(auto_data.get(chave_lista, []))
                analisado["dados_extraidos"][chave_lista] = sorted(existentes)
            if doc_info.get("insights_automaticos"):
                analisado["insights_automaticos"] = doc_info["insights_automaticos"]
            analysis_map[chave] = analisado
            resolved_now.add(chave)

        for doc in batch_docs:
            if doc["nome"] not in resolved_now and doc["nome"] not in analysis_map:
                fallback_item = build_fallback_classifications([doc])[0]
                fallback_item["arquivo"] = doc["nome"]
                fallback_item.update(
                    {
                        "tipo": doc.get("tipo"),
                        "tamanho_kb": doc.get("tamanho_kb"),
                        "paginas": doc.get("paginas"),
                        "validacao_extracao": doc.get("validacao_extracao"),
                        "previsualizacao": (doc.get("conteudo") or "")[:600],
                        "insights_automaticos": doc.get("insights_automaticos", []),
                    }
                )
                auto_data = doc.get("auto_extracao") or {}
                for chave_lista in ("datas", "valores", "cnpjs"):
                    existentes = set(fallback_item["dados_extraidos"].get(chave_lista, []))
                    existentes.update(auto_data.get(chave_lista, []))
                    fallback_item["dados_extraidos"][chave_lista] = sorted(existentes)
                analysis_map[doc["nome"]] = fallback_item

    # Garante que todos os documentos tenham uma análise
    for doc in documents:
        if doc["nome"] not in analysis_map:
            item = build_fallback_classifications([doc])[0]
            item["arquivo"] = doc["nome"]
            item.update(
                {
                    "tipo": doc.get("tipo"),
                    "tamanho_kb": doc.get("tamanho_kb"),
                    "paginas": doc.get("paginas"),
                    "validacao_extracao": doc.get("validacao_extracao"),
                    "previsualizacao": (doc.get("conteudo") or "")[:600],
                    "insights_automaticos": doc.get("insights_automaticos", []),
                }
            )
            auto_data = doc.get("auto_extracao") or {}
            for chave_lista in ("datas", "valores", "cnpjs"):
                existentes = set(item["dados_extraidos"].get(chave_lista, []))
                existentes.update(auto_data.get(chave_lista, []))
                item["dados_extraidos"][chave_lista] = sorted(existentes)
            analysis_map[doc["nome"]] = item

    end_time = time.time()
    stats = compute_processing_stats(documents, analysis_map, total_batches, start_time, end_time)

    # Geração do relatório humanizado
    try:
        human_prompt = build_humanized_prompt(analysis_map, documents, stats)
        raw_human = call_ollama(
            prompt=human_prompt,
            url=args.ollama_url,
            model=args.modelo,
            temperatura=args.temperatura,
            timeout=args.timeout,
            max_retries=args.max_retries,
            logger=logger,
            num_predict=1536,
        )
        human_parsed = parse_json_safely(raw_human, logger)
        human_markdown = human_parsed.get("relatorio_markdown") or fallback_human_markdown(analysis_map, stats)
        alertas = human_parsed.get("alertas")
        if not isinstance(alertas, list):
            alertas = []
    except Exception:
        logger.exception("Falha na geração humanizada do relatório.")
        human_markdown = fallback_human_markdown(analysis_map, stats)
        alertas = ["Relatório humanizado gerado localmente devido a erro na IA."]

    # Acrescenta alertas derivados das validações de extração
    alertas_validacao = [
        f"{doc['nome']}: {doc.get('validacao_extracao')}"
        for doc in documents
        if doc.get("validacao_extracao") and doc.get("validacao_extracao") != "OK"
    ]
    if alertas_validacao:
        if alertas is None:
            alertas = []
        alertas.extend(alertas_validacao)
    if alertas:
        alertas = list(dict.fromkeys(alertas))

    final_markdown = compose_final_markdown(
        human_markdown,
        analysis_map,
        documents,
        stats,
        alertas,
    )

    out_dir = Path(args.saida)
    for old_pdf in out_dir.glob("relatorio_*.pdf"):
        try:
            old_pdf.unlink()
        except Exception:
            logger.warning(f"Não foi possível remover PDF antigo: {old_pdf}")

    pdfs = generate_reports(final_markdown, args.saida, logger)

    print(f"\nCategorias identificadas: {len(stats.get('categorias', {}))}")
    for categoria, total in sorted(stats.get("categorias", {}).items(), key=lambda x: (-x[1], x[0])):
        print(f"- {categoria}: {total}")

    if alertas:
        print("\nAlertas relevantes:")
        for alerta in alertas:
            print(f"- {alerta}")

    if pdfs:
        print("\nPDF consolidado gerado em:")
        for pdf in pdfs:
            print(f"- {Path(pdf).resolve().as_posix()}")
    else:
        print("Nenhum PDF gerado. Verifique conteúdo retornado pela IA.")

    logger.info("Execução concluída.")
    sys.exit(0)


if __name__ == "__main__":
    main()
