"""
gerar_relatorio.py — v2
=======================
Geração de Relatório Executivo — Análise Operacional e Financeira
Empresa: Clínica Vida Plena Ltda. · João Pessoa – PB
Período: Jan/2023 – Dez/2024

EXECUÇÃO:
    python gerar_relatorio.py

PRÉ-REQUISITO:
    Executar gerar_dados.py antes para criar os CSVs em data/

SAÍDAS:
    exports/relatorio_clinica.pdf   ← Relatório executivo (capa + 7 seções + ABNT)
    exports/relatorio_clinica.xlsx  ← Workbook com 4 abas analíticas

ESTRUTURA DO RELATÓRIO:
    Seção 1 — Contexto e Problema de Negócio
    Seção 2 — Painel Executivo de KPIs
    Seção 3 — Análise de Receita (mensal + por especialidade)
    Seção 4 — Inadimplência por Convênio
    Seção 5 — Eficiência Operacional (ocupação + no-show)
    Seção 6 — Quadrante Estratégico por Especialidade
    Seção 7 — Conclusão e Próximos Passos

NOTAS TÉCNICAS:
    - Figuras geradas em diretório temporário (Path) — evita bug de
      altura "???" do ReportLab com PNGs de fundo escuro via BytesIO
    - Altura das imagens calculada explicitamente via Pillow para
      garantir proporção correta dentro das margens ABNT
    - Margens ABNT NBR 14724:2011: Sup 3cm · Inf 2cm · Esq 3cm · Dir 2cm
"""
from __future__ import annotations

import logging
import os
import shutil
import tempfile
import warnings
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate, Frame, HRFlowable, Image, NextPageTemplate,
    PageBreak, PageTemplate, Paragraph, Spacer, Table, TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


# =============================================================================
# CAMINHOS
# =============================================================================

ROOT       = Path(__file__).parent
DATA_DIR   = ROOT / "data"
EXPORT_DIR = ROOT / "exports"
EXPORT_DIR.mkdir(parents=True, exist_ok=True)

PDF_PATH  = EXPORT_DIR / "relatorio_clinica.pdf"
XLSX_PATH = EXPORT_DIR / "relatorio_clinica.xlsx"


# =============================================================================
# DESIGN SYSTEM
# Paleta idêntica ao notebook — garante consistência visual entre EDA e relatório
# =============================================================================

BG      = "#0f1923"
BG2     = "#162030"
ACCENT  = "#00BFA6"
ACCENT2 = "#F5A623"
ACCENT3 = "#E05A5A"
GRID    = "#1e2d3d"
TEXT    = "#c8d6e5"
MUTED   = "#4a6278"
BLUE    = "#4F8EF7"
PURPLE  = "#A78BFA"

PALETTE = [ACCENT, ACCENT2, ACCENT3, BLUE, PURPLE, "#4ecdc4"]

# Cores ReportLab (PDF)
RL_BG     = colors.HexColor(BG)
RL_ACCENT = colors.HexColor(ACCENT)
RL_TEXT   = colors.HexColor(TEXT)
RL_MUTED  = colors.HexColor(MUTED)
RL_WHITE  = colors.white
RL_ACCENT2 = colors.HexColor(ACCENT2)
RL_ACCENT3 = colors.HexColor(ACCENT3)

# Margens ABNT NBR 14724:2011
MARGEM_SUP = 3 * cm
MARGEM_INF = 2 * cm
MARGEM_ESQ = 3 * cm
MARGEM_DIR = 2 * cm

PAGE_W, PAGE_H = A4

plt.rcParams.update({
    "figure.facecolor":  BG,
    "axes.facecolor":    BG2,
    "axes.edgecolor":    GRID,
    "axes.labelcolor":   TEXT,
    "axes.titlecolor":   TEXT,
    "axes.titlesize":    12,
    "axes.labelsize":    10,
    "axes.grid":         True,
    "grid.color":        GRID,
    "grid.linewidth":    0.6,
    "xtick.color":       MUTED,
    "ytick.color":       MUTED,
    "xtick.labelsize":   8.5,
    "ytick.labelsize":   8.5,
    "legend.facecolor":  BG2,
    "legend.edgecolor":  GRID,
    "legend.labelcolor": TEXT,
    "legend.fontsize":   9,
    "text.color":        TEXT,
    "font.family":       "sans-serif",
})


# =============================================================================
# UTILITÁRIOS DE FORMATAÇÃO
# =============================================================================

def fmt_K(x: float, _: object) -> str:
    """Formata valor em R$ mil para eixos de gráfico."""
    return f"R${x:.0f}k"

def fmt_pct(x: float, _: object) -> str:
    """Formata valor percentual para eixos de gráfico."""
    return f"{x:.1f}%"

def _fig(w: float, h: float) -> plt.Figure:
    """Cria figura com fundo do design system."""
    return plt.figure(figsize=(w, h), facecolor=BG)

def _ax_style(ax: plt.Axes) -> plt.Axes:
    """Aplica fundo e bordas do design system ao eixo."""
    ax.set_facecolor(BG2)
    for sp in ax.spines.values():
        sp.set_edgecolor(GRID)
    return ax

def _salvar_png(fig: plt.Figure, tmp: Path, nome: str) -> Path:
    """
    Salva figura como PNG em diretório temporário e retorna o caminho.

    Usar arquivo em disco (não BytesIO) é necessário para que o ReportLab
    consiga calcular a altura da imagem corretamente via Pillow.
    """
    p = tmp / f"{nome}.png"
    fig.savefig(p, dpi=130, bbox_inches="tight", facecolor=BG)
    plt.close(fig)
    return p


# =============================================================================
# CARREGAMENTO E VALIDAÇÃO
# =============================================================================

_SCHEMAS: dict[str, list[str]] = {
    "atendimentos": ["data", "especialidade", "convenio", "status", "quantidade"],
    "receita":      ["mes_dt", "especialidade", "convenio", "atendimentos",
                     "ticket_medio", "receita_bruta"],
    "inadimplencia":["mes_dt", "especialidade", "convenio", "valor_total",
                     "valor_inadim", "perc_inadim"],
    "agenda":       ["mes_dt", "especialidade", "medico", "turno", "convenio",
                     "slots_total", "slots_ocupados", "taxa_ocupacao"],
}


class DataNotFoundError(FileNotFoundError):
    """Levantado quando um CSV não é encontrado em DATA_DIR."""


class SchemaValidationError(ValueError):
    """Levantado quando um CSV não contém as colunas esperadas."""


def carregar_dados() -> dict[str, pd.DataFrame]:
    """
    Carrega e valida os 4 CSVs operacionais da clínica.

    Raises:
        DataNotFoundError: Se um arquivo CSV não existir.
        SchemaValidationError: Se um CSV não contiver as colunas esperadas.
    """
    logger.info("Carregando datasets...")
    dados: dict[str, pd.DataFrame] = {}

    for nome, colunas in _SCHEMAS.items():
        caminho = DATA_DIR / f"{nome}.csv"

        if not caminho.exists():
            raise DataNotFoundError(
                f"\nArquivo não encontrado: {caminho}\n"
                f"Execute o gerador antes:\n"
                f"  python gerar_dados.py\n"
            )

        col_dt = "data" if nome == "atendimentos" else "mes_dt"
        df = pd.read_csv(caminho, parse_dates=[col_dt])

        faltando = set(colunas) - set(df.columns)
        if faltando:
            raise SchemaValidationError(
                f"Dataset \'{nome}\' com colunas ausentes: {sorted(faltando)}\n"
                f"Regenere os dados: python gerar_dados.py"
            )

        dados[nome] = df
        logger.info("  ✓ %s → %d linhas", nome, len(df))

    return dados


# =============================================================================
# KPIs EXECUTIVOS
# =============================================================================

def calcular_kpis(dados: dict[str, pd.DataFrame]) -> dict:
    """
    Calcula os KPIs executivos que alimentam a capa, o painel e as conclusões.

    Retorna dicionário com métricas de receita, inadimplência, no-show
    e ocupação — centralizando os cálculos em um único lugar para garantir
    consistência entre PDF, Excel e narrativa.
    """
    df_at = dados["atendimentos"]
    df_rc = dados["receita"]
    df_in = dados["inadimplencia"]
    df_ag = dados["agenda"]

    total = df_at["quantidade"].sum()
    real  = df_at[df_at["status"] == "Realizado"]["quantidade"].sum()
    falta = df_at[df_at["status"] == "Falta"]["quantidade"].sum()
    canc  = df_at[df_at["status"] == "Cancelado"]["quantidade"].sum()

    rec_2023  = df_rc[df_rc["mes_dt"].dt.year == 2023]["receita_bruta"].sum()
    rec_2024  = df_rc[df_rc["mes_dt"].dt.year == 2024]["receita_bruta"].sum()
    rec_total = df_rc["receita_bruta"].sum()

    inad_total = df_in["valor_inadim"].sum()
    inad_media = df_in["perc_inadim"].mean()

    ocup_media = df_ag["taxa_ocupacao"].mean()
    ocup_card  = df_ag[df_ag["especialidade"] == "Cardiologia"]["taxa_ocupacao"].mean()

    return {
        "rec_total":    rec_total,
        "rec_2023":     rec_2023,
        "rec_2024":     rec_2024,
        "yoy":          (rec_2024 / rec_2023 - 1) * 100,
        "ticket_medio": df_rc["ticket_medio"].mean(),
        "atend_real":   real,
        "atend_total":  total,
        "taxa_real":    real  / total * 100,
        "taxa_falta":   falta / total * 100,
        "taxa_cancel":  canc  / total * 100,
        "inad_total":   inad_total,
        "inad_media":   inad_media,
        "ocup_media":   ocup_media,
        "ocup_card":    ocup_card,
        "rec_esp":      df_rc.groupby("especialidade")["receita_bruta"].sum().sort_values(ascending=False),
        "rec_conv":     df_rc.groupby("convenio")["receita_bruta"].sum().sort_values(ascending=False),
        "inad_conv":    df_in.groupby("convenio")["perc_inadim"].mean().sort_values(ascending=False),
        "ocup_esp":     df_ag.groupby("especialidade")["taxa_ocupacao"].mean().sort_values(ascending=False),
    }


# =============================================================================
# GRÁFICOS — cada função recebe dados e tmp (Path) e retorna Path do PNG
# Assinatura idêntica ao eda_financeiro do Projeto 1 para reuso potencial
# =============================================================================

def fig_receita_mensal(df_rc: pd.DataFrame, tmp: Path) -> Path:
    """G1 — Receita mensal com média móvel 3M."""
    mensal = df_rc.groupby("mes_dt")["receita_bruta"].sum().reset_index()
    mensal["mm3"] = mensal["receita_bruta"].rolling(3).mean()

    fig, ax = plt.subplots(figsize=(11, 3.2))
    fig.suptitle("Receita Mensal — Jan/2023 a Dez/2024", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    ax.bar(mensal["mes_dt"], mensal["receita_bruta"] / 1e3,
           color=ACCENT, alpha=0.5, width=20, label="Receita (R$ mil)")
    ax.plot(mensal["mes_dt"], mensal["mm3"] / 1e3,
            color=ACCENT2, lw=2, label="Média Móvel 3M")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"R$ {x:.0f}k"))
    ax.legend()
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g1_receita_mensal")


def fig_receita_especialidade(df_rc: pd.DataFrame, tmp: Path) -> Path:
    """G2 — Receita total por especialidade (barras horizontais)."""
    rec = df_rc.groupby("especialidade")["receita_bruta"].sum().sort_values()
    total = rec.sum()

    fig, ax = plt.subplots(figsize=(9, 4))
    fig.suptitle("Receita Total por Especialidade (2023–2024)", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    bars = ax.barh(rec.index, rec.values / 1e3, color=PALETTE[:len(rec)], alpha=0.85)
    for bar, val in zip(bars, rec.values):
        ax.text(bar.get_width() + 5, bar.get_y() + bar.get_height() / 2,
                f"R$ {val/1e3:.0f}k  ({val/total*100:.1f}%)",
                va="center", fontsize=8.5, color=TEXT)
    ax.set_xlabel("Receita (R$ mil)")
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"R$ {x:.0f}k"))
    ax.set_xlim(0, rec.max() / 1e3 * 1.35)
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g2_receita_esp")


def fig_inadimplencia(df_in: pd.DataFrame, tmp: Path) -> Path:
    """G3 — Inadimplência % por convênio."""
    inad = df_in.groupby("convenio")["perc_inadim"].mean().sort_values(ascending=False)

    fig, ax = plt.subplots(figsize=(9, 4))
    fig.suptitle("Inadimplência Média por Convênio (%)", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    cores = [ACCENT3 if v > 10 else ACCENT2 if v > 5 else ACCENT for v in inad.values]
    bars = ax.bar(inad.index, inad.values, color=cores, alpha=0.85)
    ax.axhline(inad.mean(), color=MUTED, lw=1.2, ls="--",
               label=f"Média geral: {inad.mean():.1f}%")
    for bar, val in zip(bars, inad.values):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.3,
                f"{val:.1f}%", ha="center", fontsize=9, color=TEXT)
    ax.set_ylabel("Inadimplência (%)")
    ax.legend()
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g3_inadimplencia")


def fig_ocupacao(df_ag: pd.DataFrame, tmp: Path) -> Path:
    """G4 — Taxa de ocupação por especialidade."""
    ocup = df_ag.groupby("especialidade")["taxa_ocupacao"].mean().sort_values(ascending=False)

    fig, ax = plt.subplots(figsize=(10, 3.2))
    fig.suptitle("Taxa de Ocupação Média por Especialidade (%)", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    cores = [ACCENT if v >= 80 else ACCENT2 if v >= 70 else ACCENT3 for v in ocup.values]
    bars = ax.bar(ocup.index, ocup.values, color=cores, alpha=0.85)
    ax.axhline(ocup.mean(), color=MUTED, lw=1.2, ls="--",
               label=f"Média: {ocup.mean():.1f}%")
    for bar, val in zip(bars, ocup.values):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.5,
                f"{val:.1f}%", ha="center", fontsize=9, color=TEXT)
    ax.set_ylabel("Ocupação (%)")
    ax.set_ylim(0, 105)
    ax.legend()
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g4_ocupacao")


def fig_noshow(df_at: pd.DataFrame, tmp: Path) -> Path:
    """G5 — No-show (falta + cancelamento) por especialidade."""
    status = df_at.groupby(["especialidade", "status"])["quantidade"].sum().unstack(fill_value=0)
    status["total"] = status.sum(axis=1)
    status["pct_falta"]  = status["Falta"] / status["total"] * 100
    status["pct_cancel"] = status["Cancelado"] / status["total"] * 100
    status = status.sort_values("pct_falta", ascending=False)

    fig, ax = plt.subplots(figsize=(11, 3.2))
    fig.suptitle("Taxa de No-Show por Especialidade (%)", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    x = np.arange(len(status))
    w = 0.35
    ax.bar(x - w/2, status["pct_falta"],  width=w, label="Falta",      color=ACCENT3, alpha=0.85)
    ax.bar(x + w/2, status["pct_cancel"], width=w, label="Cancelamento", color=ACCENT2, alpha=0.85)
    ax.set_xticks(x)
    ax.set_xticklabels(status.index, rotation=15, ha="right")
    ax.set_ylabel("% sobre agendados")
    ax.legend()
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g6_quadrante")


def fig_quadrante(df_rc: pd.DataFrame, df_ag: pd.DataFrame, tmp: Path) -> Path:
    """G6 — Quadrante estratégico: receita × ocupação."""
    rec  = df_rc.groupby("especialidade")["receita_bruta"].sum() / 1e3
    ocup = df_ag.groupby("especialidade")["taxa_ocupacao"].mean()
    tick = df_rc.groupby("especialidade")["ticket_medio"].mean()
    df_q = pd.DataFrame({"receita_k": rec, "ocupacao": ocup, "ticket": tick}).reset_index()

    fig, ax = plt.subplots(figsize=(8, 5.5))
    fig.suptitle("Quadrante Estratégico — Receita × Ocupação", fontsize=13,
                 color=TEXT, x=0.02, ha="left")
    med_rec  = df_q["receita_k"].median()
    med_ocup = df_q["ocupacao"].median()
    ax.axvline(med_ocup, color=MUTED, lw=1, ls="--", alpha=0.5)
    ax.axhline(med_rec,  color=MUTED, lw=1, ls="--", alpha=0.5)
    for _, row in df_q.iterrows():
        ax.scatter(row["ocupacao"], row["receita_k"],
                   s=row["ticket"] * 0.7, color=ACCENT, alpha=0.75,
                   edgecolors=BG2, lw=1.5, zorder=3)
        ax.annotate(row["especialidade"],
                    (row["ocupacao"], row["receita_k"]),
                    fontsize=9, color=TEXT, xytext=(8, 5),
                    textcoords="offset points")
    ax.text(med_ocup + 0.3, df_q["receita_k"].max() * 0.97, "🚀 EXPANDIR",  color=ACCENT,  fontsize=8)
    ax.text(df_q["ocupacao"].min(), df_q["receita_k"].max() * 0.97, "📣 PROMOVER", color=ACCENT2, fontsize=8)
    ax.text(med_ocup + 0.3, df_q["receita_k"].min() * 1.03, "✅ MANTER",   color=MUTED,   fontsize=8)
    ax.text(df_q["ocupacao"].min(), df_q["receita_k"].min() * 1.03, "⚠️ REVISAR",  color=ACCENT3, fontsize=8)
    ax.set_xlabel("Taxa de Ocupação Média (%)")
    ax.set_ylabel("Receita Total (R$ mil)")
    ax.text(0.98, 0.02, "(tamanho ∝ ticket médio)",
            transform=ax.transAxes, ha="right", fontsize=7.5, color=MUTED)
    plt.tight_layout()
    return _salvar_png(fig, tmp, "g6_quadrante")


# ─────────────────────────────────────────────────────────────
# GERAÇÃO DO PDF
# ─────────────────────────────────────────────────────────────



# =============================================================================
# PDF — TEMPLATE, ESTILOS E MONTAGEM
# =============================================================================

class _DocTemplate(BaseDocTemplate):
    """Template com numeração de página e cabeçalho."""

    def __init__(self, path, **kw):
        super().__init__(path, **kw)
        self._toc = None

    def afterFlowable(self, flowable):
        if hasattr(flowable, "toc_entry"):
            level, text, pagenum = flowable.toc_entry
            self.notify("TOCEntry", (level, text, self.page))

    def _build_page_templates(self, fn_capa=None):
        # Capa: frame mínimo (conteúdo desenhado via onPage)
        capa_frame = Frame(
            MARGEM_ESQ, MARGEM_INF,
            PAGE_W - MARGEM_ESQ - MARGEM_DIR,
            PAGE_H - MARGEM_SUP - MARGEM_INF,
            id="capa",
        )

        # Corpo: margens ABNT
        corpo_frame = Frame(
            MARGEM_ESQ, MARGEM_INF,
            PAGE_W - MARGEM_ESQ - MARGEM_DIR,
            PAGE_H - MARGEM_SUP - MARGEM_INF,
            id="corpo",
        )

        self.addPageTemplates([
            PageTemplate(id="Capa",  frames=[capa_frame],
                         onPage=fn_capa or (lambda c, d: None)),
            PageTemplate(id="Corpo", frames=[corpo_frame],
                         onPage=_rodape_pagina),
        ])


def _rodape_pagina(canvas, doc):
    """Número de página centralizado no rodapé."""
    canvas.saveState()
    canvas.setFillColor(RL_MUTED)
    canvas.setFont("Helvetica", 8)
    canvas.drawCentredString(PAGE_W / 2, MARGEM_INF * 0.5,
                             f"Clínica Vida Plena Ltda.  ·  Relatório Executivo 2023–2024  ·  {doc.page}")
    canvas.restoreState()


def _estilo_pdf():
    """Retorna dicionário de estilos ReportLab."""
    base = getSampleStyleSheet()
    estilos = {
        "titulo_secao": ParagraphStyle(
            "titulo_secao", parent=base["Heading1"],
            fontSize=14, textColor=RL_ACCENT,
            spaceAfter=6, spaceBefore=18,
            fontName="Helvetica-Bold",
        ),
        "titulo_subsecao": ParagraphStyle(
            "titulo_subsecao", parent=base["Heading2"],
            fontSize=11, textColor=RL_ACCENT2,
            spaceAfter=4, spaceBefore=12,
            fontName="Helvetica-Bold",
        ),
        "corpo": ParagraphStyle(
            "corpo", parent=base["Normal"],
            fontSize=11, textColor=colors.black,
            leading=17, spaceAfter=8,
            alignment=TA_JUSTIFY,
            fontName="Helvetica",
        ),
        "caption": ParagraphStyle(
            "caption", parent=base["Normal"],
            fontSize=9, textColor=colors.HexColor("#555555"),
            leading=13, spaceAfter=12, spaceBefore=4,
            alignment=TA_CENTER, fontName="Helvetica-Oblique",
        ),
        "kpi_label": ParagraphStyle(
            "kpi_label", parent=base["Normal"],
            fontSize=9, textColor=colors.HexColor("#555555"),
            alignment=TA_CENTER, fontName="Helvetica",
        ),
        "kpi_valor": ParagraphStyle(
            "kpi_valor", parent=base["Normal"],
            fontSize=18, textColor=RL_ACCENT,
            alignment=TA_CENTER, fontName="Helvetica-Bold",
        ),
        "toc_entry": ParagraphStyle(
            "toc_entry", parent=base["Normal"],
            fontSize=11, textColor=colors.black,
            leading=18, fontName="Helvetica",
        ),
    }
    return estilos


def _desenhar_capa(kpis: dict):
    """Retorna função onPage que desenha a capa completa no canvas."""
    def _draw(canvas, doc):
        canvas.saveState()
        w, h = PAGE_W, PAGE_H

        canvas.setFillColor(RL_BG)
        canvas.rect(0, 0, w, h, fill=1, stroke=0)

        canvas.setFillColor(RL_ACCENT)
        canvas.rect(0, h * 0.62, w, 4, fill=1, stroke=0)

        canvas.setFillColor(RL_ACCENT)
        canvas.setFont("Helvetica-Bold", 26)
        canvas.drawCentredString(w / 2, h * 0.72, "Relatório Executivo")

        canvas.setFont("Helvetica-Bold", 18)
        canvas.setFillColor(RL_TEXT)
        canvas.drawCentredString(w / 2, h * 0.66, "Análise Operacional e Financeira")

        canvas.setFont("Helvetica", 13)
        canvas.setFillColor(RL_MUTED)
        canvas.drawCentredString(w / 2, h * 0.59,
                                 "Clínica Vida Plena Ltda.  ·  João Pessoa – PB")
        canvas.drawCentredString(w / 2, h * 0.56,
                                 "Janeiro de 2023 – Dezembro de 2024")

        kpi_items = [
            ("Receita Total",   f"R$ {kpis['rec_total']/1e6:.2f}M"),
            ("Crescimento YoY", f"{kpis['yoy']:+.2f}%"),
            ("Ocupação Média",  f"{kpis['ocup_media']:.1f}%"),
            ("Inadimplência",   f"{kpis['inad_media']:.1f}%"),
        ]
        box_w = w / len(kpi_items)
        y_box = h * 0.34
        for i, (label, valor) in enumerate(kpi_items):
            xc = i * box_w + box_w / 2
            canvas.setFillColor(colors.HexColor(BG2))
            canvas.roundRect(i * box_w + 12, y_box - 10,
                             box_w - 24, 70, 6, fill=1, stroke=0)
            canvas.setFillColor(RL_ACCENT)
            canvas.setFont("Helvetica-Bold", 20)
            canvas.drawCentredString(xc, y_box + 32, valor)
            canvas.setFillColor(RL_MUTED)
            canvas.setFont("Helvetica", 9)
            canvas.drawCentredString(xc, y_box + 14, label)

        canvas.setFillColor(RL_MUTED)
        canvas.setFont("Helvetica", 8)
        canvas.drawCentredString(
            w / 2, 1.2 * cm,
            "Dados sintéticos · seed=42 · Projeto de Portfólio · Gary Rainer Chumacero Vanderlei",
        )
        canvas.restoreState()
    return _draw


def _capa(kpis: dict) -> list:
    """Retorna flowables da página de capa (conteúdo desenhado via onPage)."""
    story = []
    story.append(NextPageTemplate("Corpo"))
    story.append(PageBreak())
    return story


def _sumario() -> list:
    """Retorna flowables do sumário."""
    toc = TableOfContents()
    toc.levelStyles = [
        ParagraphStyle("toc0", fontSize=11, fontName="Helvetica-Bold",
                       textColor=colors.black, leading=18, leftIndent=0),
        ParagraphStyle("toc1", fontSize=10, fontName="Helvetica",
                       textColor=colors.HexColor("#333333"), leading=16, leftIndent=20),
    ]
    return [toc]


def _paragrafo_secao(texto: str, estilo, nivel: int = 0) -> Paragraph:
    """Cria parágrafo com marcação de entrada no sumário."""
    p = Paragraph(texto, estilo)
    p.toc_entry = (nivel, texto, 0)
    return p


def _tabela_kpis(kpis: dict, estilos: dict) -> list:
    """Painel de KPIs em tabela 2×4."""
    items = [
        ("Receita 2023",    f"R$ {kpis['rec_2023']/1e6:.3f}M"),
        ("Receita 2024",    f"R$ {kpis['rec_2024']/1e6:.3f}M"),
        ("Crescimento YoY", f"{kpis['yoy']:+.2f}%"),
        ("Ticket Médio",    f"R$ {kpis['ticket_medio']:.2f}"),
        ("Taxa Realização", f"{kpis['taxa_real']:.1f}%"),
        ("Taxa de Falta",   f"{kpis['taxa_falta']:.1f}%"),
        ("Inadimplência",   f"{kpis['inad_media']:.1f}%"),
        ("Ocup. Cardiologia", f"{kpis['ocup_card']:.1f}%"),
    ]

    cor_valor = [
        colors.HexColor(ACCENT), colors.HexColor(ACCENT),
        colors.HexColor(ACCENT2 if kpis["yoy"] > 0 else ACCENT3),
        colors.HexColor(ACCENT),
        colors.HexColor(ACCENT), colors.HexColor(ACCENT3),
        colors.HexColor(ACCENT3), colors.HexColor(ACCENT),
    ]

    n_cols = 4
    rows = []
    for i in range(0, len(items), n_cols):
        row_labels = [Paragraph(items[j][0], estilos["kpi_label"]) for j in range(i, i + n_cols)]
        row_vals   = []
        for j in range(i, i + n_cols):
            st = ParagraphStyle(
                f"kv{j}", parent=estilos["kpi_valor"],
                textColor=cor_valor[j],
            )
            row_vals.append(Paragraph(items[j][1], st))
        rows.append(row_labels)
        rows.append(row_vals)

    largura = (PAGE_W - MARGEM_ESQ - MARGEM_DIR) / n_cols
    tabela = Table(rows, colWidths=[largura] * n_cols, rowHeights=[18, 32, 18, 32])
    tabela.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#f7f9fc")),
        ("BOX",        (0, 0), (-1, -1), 0.5, colors.HexColor("#dddddd")),
        ("INNERGRID",  (0, 0), (-1, -1), 0.3, colors.HexColor("#eeeeee")),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return [tabela]


def _img(path: str, largura_cm: float = 15) -> Image:
    """
    Cria Image ReportLab a partir de arquivo PNG.
    Calcula a altura proporcional explicitamente via PIL —
    evita o bug de altura '???' em certas versões do ReportLab
    com PNGs de fundo escuro.
    """
    from PIL import Image as _PILImage
    with _PILImage.open(path) as _pil:
        w_px, h_px = _pil.size
    ratio     = h_px / w_px
    largura_pt = largura_cm * cm
    altura_pt  = largura_pt * ratio
    img = Image(path, width=largura_pt, height=altura_pt)
    img.hAlign = "CENTER"
    return img




# =============================================================================
# PDF — MONTAGEM DO DOCUMENTO
# =============================================================================

def gerar_pdf(kpis: dict, dados: dict) -> None:
    """Monta e salva o PDF executivo."""
    df_at = dados["atendimentos"]
    df_rc = dados["receita"]
    df_in = dados["inadimplencia"]
    df_ag = dados["agenda"]

    # Gera todas as figuras em diretório temporário antes do build.
    # Usar arquivos PNG em vez de BytesIO evita o bug de altura '???' do
    # ReportLab com PNGs de fundo escuro em certas versões da biblioteca.
    import tempfile
    _tmp_dir = Path(tempfile.mkdtemp(prefix="clinica_pdf_"))
    _bufs = {
        "receita_mensal": fig_receita_mensal(df_rc, _tmp_dir),
        "receita_esp":    fig_receita_especialidade(df_rc, _tmp_dir),
        "inadimplencia":  fig_inadimplencia(df_in, _tmp_dir),
        "ocupacao":       fig_ocupacao(df_ag, _tmp_dir),
        "noshow":         fig_noshow(df_at, _tmp_dir),
        "quadrante":      fig_quadrante(df_rc, df_ag, _tmp_dir),
    }

    estilos = _estilo_pdf()
    doc = _DocTemplate(
        str(PDF_PATH),
        pagesize=A4,
        title="Relatório Executivo — Clínica Vida Plena",
        author="Gary Rainer Chumacero Vanderlei",
    )
    doc._build_page_templates(fn_capa=_desenhar_capa(kpis))

    story = []

    # ── Capa ────────────────────────────────────────────────
    story += _capa(kpis)

    # ── Sumário ─────────────────────────────────────────────
    story.append(_paragrafo_secao("Sumário", estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    story += _sumario()
    story.append(PageBreak())

    # ── Seção 1: Contexto ───────────────────────────────────
    story.append(_paragrafo_secao("1. Contexto e Problema de Negócio",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    story.append(Paragraph(
        "A direção de uma clínica multiespecialidades sabe que a receita cresce, mas não sabe "
        "por que a margem aperta. O fechamento financeiro chega semanas depois do mês encerrado. "
        "Algumas especialidades vivem com agenda lotada enquanto outras terminam o dia com slots "
        "vazios. Convênios com alto volume escondem inadimplência crônica. Pacientes faltam sem "
        "processo de confirmação. As perguntas que importam — qual especialidade compensa, qual "
        "convênio vale manter, onde está a ociosidade — ficam sem resposta porque os dados existem "
        "mas nunca foram organizados para respondê-las.",
        estilos["corpo"],
    ))
    story.append(Paragraph(
        "Este relatório apresenta os principais achados da análise exploratória dos dados "
        "operacionais e financeiros do período de janeiro de 2023 a dezembro de 2024, "
        "organizados em três dimensões: receita e crescimento, inadimplência por convênio "
        "e eficiência operacional (ocupação e no-show).",
        estilos["corpo"],
    ))
    story.append(Spacer(1, 0.3 * cm))

    # ── Seção 2: Painel Executivo ────────────────────────────
    story.append(_paragrafo_secao("2. Painel Executivo de KPIs",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    story += _tabela_kpis(kpis, estilos)
    story.append(Spacer(1, 0.4 * cm))

    # ── Seção 3: Receita ─────────────────────────────────────
    story.append(_paragrafo_secao("3. Análise de Receita",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))

    story.append(_paragrafo_secao("3.1 Evolução Mensal", estilos["titulo_subsecao"], nivel=1))
    story.append(_img(_bufs["receita_mensal"], largura_cm=14))
    story.append(Paragraph(
        f"Figura 1 — Receita mensal bruta (barras) e média móvel de 3 meses (linha). "
        f"Dois eventos pontuais impactaram o período: paralisação operacional em março/2024 "
        f"(queda de 35%) e pico em Cardiologia/Particular em julho/2024 (2,8× a média). "
        f"Excluídos esses eventos, a receita apresenta crescimento orgânico de aproximadamente "
        f"0,66% ao ano — crescimento estável, porém abaixo da inflação do setor.",
        estilos["caption"],
    ))

    story.append(_paragrafo_secao("3.2 Receita por Especialidade", estilos["titulo_subsecao"], nivel=1))
    story.append(_img(_bufs["receita_esp"], largura_cm=13))
    story.append(Paragraph(
        "Figura 2 — Receita total acumulada por especialidade no período 2023–2024. "
        "A distribuição é relativamente uniforme entre as seis especialidades, com Clínica Geral "
        "liderando pelo volume de atendimentos — não pelo ticket. Cardiologia, apesar do maior "
        "ticket médio (R$ 380), ocupa a última posição em receita total por ter apenas um médico "
        "e agenda estruturalmente limitada.",
        estilos["caption"],
    ))
    story.append(PageBreak())

    # ── Seção 4: Inadimplência ───────────────────────────────
    story.append(_paragrafo_secao("4. Inadimplência por Convênio",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    story.append(_img(_bufs["inadimplencia"], largura_cm=13))
    story.append(Paragraph(
        f"Figura 3 — Taxa média de inadimplência por convênio. IPSEP (22,0%) e Particular (19,6%) "
        f"concentram o risco de inadimplência, representando juntos R$ {kpis['inad_total']/1e3:.0f} mil "
        f"em receita não recuperada no período. A linha tracejada indica a média geral de "
        f"{kpis['inad_media']:.1f}%. Unimed, Bradesco Saúde e SulAmérica apresentam taxas abaixo de 6%, "
        f"confirmando-se como os convênios de menor risco operacional.",
        estilos["caption"],
    ))
    story.append(Paragraph(
        "Recomendação: revisar o contrato com IPSEP e implementar política de cobrança proativa "
        "para Particular, com régua de comunicação automatizada a partir do vencimento.",
        estilos["corpo"],
    ))
    story.append(PageBreak())

    # ── Seção 5: Eficiência Operacional ─────────────────────
    story.append(_paragrafo_secao("5. Eficiência Operacional",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))

    story.append(_paragrafo_secao("5.1 Ocupação por Especialidade", estilos["titulo_subsecao"], nivel=1))
    story.append(_img(_bufs["ocupacao"], largura_cm=13))
    story.append(Paragraph(
        f"Figura 4 — Taxa média de ocupação de slots por especialidade. Cardiologia lidera com "
        f"{kpis['ocup_card']:.1f}% de ocupação média — a mais alta dentre todas as especialidades — "
        f"com demanda reprimida confirmada. A ausência de um segundo profissional representa "
        f"receita potencial não capturada.",
        estilos["caption"],
    ))

    story.append(_paragrafo_secao("5.2 No-Show por Especialidade", estilos["titulo_subsecao"], nivel=1))
    story.append(_img(_bufs["noshow"], largura_cm=13))
    story.append(Paragraph(
        f"Figura 5 — Taxa de falta ({kpis['taxa_falta']:.1f}%) e cancelamento ({kpis['taxa_cancel']:.1f}%) "
        f"sobre o total de agendamentos. Cada slot vago representa receita perdida com custo fixo "
        f"já incorrido. A intervenção de menor custo e maior impacto é a confirmação ativa 24h "
        f"antes do atendimento — estimativa de recuperação de 30% a 50% das faltas.",
        estilos["caption"],
    ))
    story.append(PageBreak())

    # ── Seção 6: Quadrante Estratégico ──────────────────────
    story.append(_paragrafo_secao("6. Quadrante Estratégico por Especialidade",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    story.append(_img(_bufs["quadrante"], largura_cm=12))
    story.append(Paragraph(
        "Figura 6 — Posicionamento estratégico das especialidades por receita total × ocupação média. "
        "O tamanho do círculo é proporcional ao ticket médio. Os quadrantes definem ações prioritárias.",
        estilos["caption"],
    ))

    tbl_quad = Table([
        ["Quadrante", "Especialidades", "Ação Recomendada"],
        ["🚀 Expandir\n(alta receita + alta ocupação)", "Clínica Geral", "Avaliar abertura de turno adicional"],
        ["📣 Promover\n(baixa receita + alta ocupação)", "Cardiologia", "Contratar 2º profissional"],
        ["✅ Manter\n(alta receita + baixa ocupação)", "Pediatria, Dermatologia", "Fidelização e agendamento proativo"],
        ["⚠️ Revisar\n(baixa receita + baixa ocupação)", "Ginecologia, Ortopedia", "Investigar causas, revisar mix de convênios"],
    ], colWidths=[4.5 * cm, 4 * cm, 7 * cm])
    tbl_quad.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (-1, 0),  colors.HexColor("#1a2a3a")),
        ("TEXTCOLOR",     (0, 0), (-1, 0),  RL_WHITE),
        ("FONTNAME",      (0, 0), (-1, 0),  "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0), (-1, -1), 9),
        ("BACKGROUND",    (0, 1), (-1, -1), colors.HexColor("#f7f9fc")),
        ("ROWBACKGROUNDS",(0, 1), (-1, -1),
         [colors.HexColor("#f7f9fc"), colors.HexColor("#eef2f7")]),
        ("BOX",           (0, 0), (-1, -1), 0.5, colors.HexColor("#cccccc")),
        ("INNERGRID",     (0, 0), (-1, -1), 0.3, colors.HexColor("#dddddd")),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING",    (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING",   (0, 0), (-1, -1), 6),
    ]))
    story.append(tbl_quad)
    story.append(PageBreak())

    # ── Seção 7: Conclusão ───────────────────────────────────
    story.append(_paragrafo_secao("7. Conclusão e Próximos Passos",
                                  estilos["titulo_secao"], nivel=0))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor(ACCENT), spaceAfter=8))
    conclusoes = [
        ("Crescimento estável, vulnerável a choques",
         f"Receita cresceu {kpis['yoy']:+.2f}% em 2024 vs 2023. Dois eventos isolados "
         f"distorcem a percepção de desempenho. A gestão precisa de métricas ex-outliers "
         f"para planejamento orçamentário realista."),
        ("Inadimplência exige ação imediata",
         f"IPSEP (22,0%) e Particular (19,6%) representam risco concentrado. Revisão "
         f"contratual e régua de cobrança automatizada são as ações de maior impacto "
         f"na margem operacional."),
        ("No-show é receita recuperável",
         f"Taxa de falta de {kpis['taxa_falta']:.1f}% sobre agendamentos representa slots "
         f"vagos com custo fixo já alocado. Confirmação ativa 24h antes é a intervenção "
         f"de menor custo e retorno mais rápido."),
        ("Cardiologia tem demanda reprimida",
         f"Com {kpis['ocup_card']:.1f}% de ocupação e o maior ticket médio da clínica "
         f"(R$ 380), a especialidade opera no limite. Contratar um segundo profissional "
         f"é a alavanca de crescimento de receita com maior certeza de retorno."),
    ]
    for titulo, texto in conclusoes:
        story.append(Paragraph(f"<b>{titulo}.</b> {texto}", estilos["corpo"]))

    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("<b>Próximos Passos Analíticos</b>", estilos["titulo_subsecao"]))
    proximos = [
        "Análise de cohort de pacientes — retenção e recorrência por convênio",
        "Modelo de previsão de receita (SARIMA ou Prophet) com sazonalidade",
        "Análise de rentabilidade líquida por convênio incluindo custos fixos alocados",
        "Dashboard interativo em Streamlit para monitoramento contínuo",
    ]
    for item in proximos:
        story.append(Paragraph(f"• {item}", estilos["corpo"]))

    doc.multiBuild(story)
    logger.info("  ✓ %s gerado → %s", PDF_PATH.name, PDF_PATH)

    # Limpa diretório temporário de figuras
    import shutil
    shutil.rmtree(_tmp_dir, ignore_errors=True)


# ─────────────────────────────────────────────────────────────
# GERAÇÃO DO EXCEL
# ─────────────────────────────────────────────────────────────

def _header_row(ws, row: int, valores: list, cor_fundo: str = "1a2a3a",
                cor_texto: str = "FFFFFF") -> None:
    """Escreve linha de cabeçalho formatada."""
    for col, val in enumerate(valores, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(bold=True, color=cor_texto, size=10)
        c.fill      = PatternFill("solid", fgColor=cor_fundo)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = Border(
            bottom=Side(style="medium", color="00BFA6"),
            top=Side(style="thin", color="cccccc"),
        )


def _auto_width(ws, min_w: int = 10, max_w: int = 40) -> None:
    """Ajusta largura das colunas automaticamente."""
    for col in ws.columns:
        max_len = max(
            (len(str(c.value)) if c.value is not None else 0 for c in col), default=0
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(
            max_w, max(min_w, max_len + 2)
        )




# =============================================================================
# EXCEL — 4 ABAS ANALÍTICAS
# =============================================================================

def aba_resumo(wb: openpyxl.Workbook, kpis: dict) -> None:
    """Aba 1 — Resumo executivo com KPIs."""
    ws = wb.active
    ws.title = "📋 Resumo"
    ws.sheet_view.showGridLines = False

    # Título
    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value     = "Clínica Vida Plena — Resumo Executivo 2023–2024"
    c.font      = Font(bold=True, size=14, color="00BFA6")
    c.fill      = PatternFill("solid", fgColor="0f1923")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    _header_row(ws, 2, ["Indicador", "2023", "2024", "Variação"])

    dados_kpi = [
        ("Receita Total",
         f"R$ {kpis['rec_2023']/1e3:,.1f}k",
         f"R$ {kpis['rec_2024']/1e3:,.1f}k",
         f"{kpis['yoy']:+.2f}%"),
        ("Ticket Médio Geral",
         "—", f"R$ {kpis['ticket_medio']:.2f}", "—"),
        ("Taxa de Realização",
         "—", f"{kpis['taxa_real']:.1f}%", "—"),
        ("Taxa de Falta",
         "—", f"{kpis['taxa_falta']:.1f}%", "—"),
        ("Taxa de Cancelamento",
         "—", f"{kpis['taxa_cancel']:.1f}%", "—"),
        ("Inadimplência Média",
         "—", f"{kpis['inad_media']:.1f}%", "—"),
        ("Inadimplência Total",
         "—", f"R$ {kpis['inad_total']/1e3:,.1f}k", "—"),
        ("Ocupação Média Geral",
         "—", f"{kpis['ocup_media']:.1f}%", "—"),
        ("Ocupação Cardiologia",
         "—", f"{kpis['ocup_card']:.1f}%", "—"),
    ]

    alt_cores = ["f7f9fc", "eef2f7"]
    for i, row_data in enumerate(dados_kpi, 3):
        cor = alt_cores[i % 2]
        for j, val in enumerate(row_data, 1):
            c = ws.cell(row=i, column=j, value=val)
            c.fill      = PatternFill("solid", fgColor=cor)
            c.alignment = Alignment(horizontal="center" if j > 1 else "left",
                                    vertical="center")
            c.font      = Font(size=10)
            c.border    = Border(bottom=Side(style="thin", color="dddddd"))

    _auto_width(ws)
    ws.column_dimensions["A"].width = 28


def aba_receita(wb: openpyxl.Workbook, df_rc: pd.DataFrame) -> None:
    """Aba 2 — Receita mensal por especialidade e convênio."""
    ws = wb.create_sheet("📊 Receita")
    ws.sheet_view.showGridLines = False

    colunas = ["Mês", "Especialidade", "Convênio",
               "Atendimentos", "Ticket Base (R$)", "Desconto Conv.",
               "Ticket Médio (R$)", "Receita Bruta (R$)"]
    _header_row(ws, 1, colunas)

    alt = ["f7f9fc", "eef2f7"]
    for i, (_, row) in enumerate(df_rc.iterrows(), 2):
        cor = alt[i % 2]
        vals = [
            row["mes_dt"].strftime("%Y-%m"),
            row["especialidade"],
            row["convenio"],
            int(row["atendimentos"]),
            float(row["ticket_base"]),
            f"{row['desc_conv']*100:.0f}%",
            round(float(row["ticket_medio"]), 2),
            round(float(row["receita_bruta"]), 2),
        ]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=val)
            c.fill      = PatternFill("solid", fgColor=cor)
            c.alignment = Alignment(horizontal="center" if j > 2 else "left",
                                    vertical="center")
            c.font      = Font(size=9)
            c.border    = Border(bottom=Side(style="thin", color="eeeeee"))
            if j in (5, 7, 8):
                c.number_format = 'R$ #,##0.00'

    # Formatação condicional: escala de cor na Receita Bruta (coluna H)
    ultima = len(df_rc) + 1
    ws.conditional_formatting.add(
        f"H2:H{ultima}",
        ColorScaleRule(
            start_type="min",  start_color="E05A5A",
            mid_type="percentile", mid_value=50, mid_color="F5A623",
            end_type="max",    end_color="00BFA6",
        ),
    )

    # Totalizador com fórmula nativa
    tot_row = ultima + 1
    ws.cell(tot_row, 1, "TOTAL").font = Font(bold=True, size=10)
    ws.cell(tot_row, 4, f"=SUM(D2:D{ultima})").font = Font(bold=True)
    ws.cell(tot_row, 8, f"=SUM(H2:H{ultima})").font = Font(bold=True)
    ws.cell(tot_row, 8).number_format = 'R$ #,##0.00'
    ws.cell(tot_row, 4).number_format = '#,##0'

    _auto_width(ws)


def aba_inadimplencia(wb: openpyxl.Workbook, df_in: pd.DataFrame) -> None:
    """Aba 3 — Inadimplência por especialidade e convênio."""
    ws = wb.create_sheet("💸 Inadimplência")
    ws.sheet_view.showGridLines = False

    colunas = ["Mês", "Especialidade", "Convênio", "Atendimentos",
               "Ticket Médio (R$)", "Valor Total (R$)",
               "Valor Inadim. (R$)", "Vlr Recebido (R$)", "% Inadim."]
    _header_row(ws, 1, colunas)

    alt = ["f7f9fc", "eef2f7"]
    for i, (_, row) in enumerate(df_in.iterrows(), 2):
        cor = alt[i % 2]
        vals = [
            row["mes_dt"].strftime("%Y-%m"),
            row["especialidade"],
            row["convenio"],
            int(row["atendimentos"]),
            round(float(row["ticket_medio_conv"]), 2),
            round(float(row["valor_total"]), 2),
            round(float(row["valor_inadim"]), 2),
            round(float(row["valor_recebido"]), 2),
            round(float(row["perc_inadim"]), 2),
        ]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=val)
            c.fill      = PatternFill("solid", fgColor=cor)
            c.alignment = Alignment(horizontal="center" if j > 2 else "left",
                                    vertical="center")
            c.font      = Font(size=9)
            c.border    = Border(bottom=Side(style="thin", color="eeeeee"))
            if j in (5, 6, 7, 8):
                c.number_format = 'R$ #,##0.00'
            if j == 9:
                c.number_format = '0.00"%"'

    # Flag visual: % inadimplência alta (vermelho se > 15%)
    ultima = len(df_in) + 1
    ws.conditional_formatting.add(
        f"I2:I{ultima}",
        CellIsRule(operator="greaterThan", formula=["15"],
                   fill=PatternFill("solid", fgColor="FFCCCC"),
                   font=Font(bold=True, color="C00000")),
    )
    ws.conditional_formatting.add(
        f"I2:I{ultima}",
        CellIsRule(operator="lessThan", formula=["6"],
                   fill=PatternFill("solid", fgColor="CCFFEE"),
                   font=Font(bold=True, color="006644")),
    )

    # Totalizador
    tot_row = ultima + 1
    ws.cell(tot_row, 1, "TOTAL").font = Font(bold=True)
    for col in (6, 7, 8):
        letra = get_column_letter(col)
        ws.cell(tot_row, col, f"=SUM({letra}2:{letra}{ultima})").font = Font(bold=True)
        ws.cell(tot_row, col).number_format = 'R$ #,##0.00'

    _auto_width(ws)


def aba_agenda(wb: openpyxl.Workbook, df_ag: pd.DataFrame) -> None:
    """Aba 4 — Ocupação de agenda por médico e turno."""
    ws = wb.create_sheet("📅 Agenda")
    ws.sheet_view.showGridLines = False

    colunas = ["Mês", "Especialidade", "Médico", "Turno", "Convênio",
               "Slots Total", "Slots Ocupados", "Ocupação (%)"]
    _header_row(ws, 1, colunas)

    alt = ["f7f9fc", "eef2f7"]
    for i, (_, row) in enumerate(df_ag.iterrows(), 2):
        cor = alt[i % 2]
        vals = [
            row["mes_dt"].strftime("%Y-%m"),
            row["especialidade"],
            row["medico"],
            row["turno"],
            row["convenio"],
            int(row["slots_total"]),
            int(row["slots_ocupados"]),
            round(float(row["taxa_ocupacao"]), 1),
        ]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=val)
            c.fill      = PatternFill("solid", fgColor=cor)
            c.alignment = Alignment(horizontal="center" if j > 3 else "left",
                                    vertical="center")
            c.font      = Font(size=9)
            c.border    = Border(bottom=Side(style="thin", color="eeeeee"))

    # Formatação condicional: escala de cor na ocupação (coluna H)
    ultima = len(df_ag) + 1
    ws.conditional_formatting.add(
        f"H2:H{ultima}",
        ColorScaleRule(
            start_type="min",  start_color="E05A5A",
            mid_type="percentile", mid_value=50, mid_color="F5A623",
            end_type="max",    end_color="00BFA6",
        ),
    )

    _auto_width(ws)


def gerar_excel(kpis: dict, dados: dict) -> None:
    """Monta e salva o workbook Excel com 4 abas."""
    wb = openpyxl.Workbook()

    aba_resumo(wb, kpis)
    aba_receita(wb, dados["receita"])
    aba_inadimplencia(wb, dados["inadimplencia"])
    aba_agenda(wb, dados["agenda"])

    wb.save(XLSX_PATH)
    logger.info("  ✓ %s gerado → %s", XLSX_PATH.name, XLSX_PATH)


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────



# =============================================================================
# PONTO DE ENTRADA
# =============================================================================

def main() -> None:
    """
    Orquestra a geração do relatório executivo em PDF e Excel.

    Execução:
        python gerar_relatorio.py
    """
    print("\n" + "═" * 58)
    print("  Relatório Executivo  ·  Clínica Vida Plena Ltda.")
    print("  Saídas: PDF + Excel")
    print("═" * 58 + "\n")

    dados = carregar_dados()
    kpis  = calcular_kpis(dados)

    logger.info("KPIs calculados:")
    logger.info("  Receita total   : R$ %.3fM", kpis["rec_total"] / 1e6)
    logger.info("  Crescimento YoY : %+.2f%%",  kpis["yoy"])
    logger.info("  Taxa de falta   : %.1f%%",    kpis["taxa_falta"])
    logger.info("  Inadimplência   : %.1f%%",    kpis["inad_media"])
    logger.info("  Ocupação média  : %.1f%%",    kpis["ocup_media"])

    logger.info("Gerando PDF...")
    gerar_pdf(kpis, dados)

    logger.info("Gerando Excel...")
    gerar_excel(kpis, dados)

    print("\n" + "═" * 58)
    print("  ✅  Concluído")
    print(f"  📄  {PDF_PATH}")
    print(f"  📊  {XLSX_PATH}")
    print("═" * 58 + "\n")


if __name__ == "__main__":
    main()
