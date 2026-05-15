"""
gerar_dados.py
Clínica Vida Plena Ltda. — Geração de Dados Sintéticos
Projeto 2 — Análise Exploratória com Storytelling
seed=42 para reprodutibilidade

Correções aplicadas (v2):
  - rng encapsulado em classe (sem estado global contaminante)
  - No-show corrigido: falta e cancelamento como % dos realizados,
    não do volume bruto — taxa real de ~9% falta + ~6% cancelamento
  - Ticket médio real por convênio na inadimplência (fim do R$220 fixo)
  - inadimplencia.csv agora inclui coluna 'especialidade'
  - agenda.csv agora inclui coluna 'convenio' (distribuição proporcional)
  - Validação de schema ao final da geração
  - Exceções customizadas para erros de domínio
  - Funções separadas entre lógica (retorna DataFrame) e I/O (salva CSV)
"""

import os
import numpy as np
import pandas as pd
from datetime import date, timedelta
from pathlib import Path


# ─────────────────────────────────────────────────────────────
# EXCEÇÕES CUSTOMIZADAS
# ─────────────────────────────────────────────────────────────

class SchemaValidationError(ValueError):
    """Schema do dataset gerado não corresponde ao esperado."""


# ─────────────────────────────────────────────────────────────
# PARÂMETROS GLOBAIS (somente constantes — sem estado mutável)
# ─────────────────────────────────────────────────────────────

INICIO = date(2023, 1, 1)
FIM    = date(2024, 12, 31)

ESPECIALIDADES = [
    "Clínica Geral", "Pediatria", "Cardiologia",
    "Ginecologia", "Ortopedia", "Dermatologia",
]

CONVENIOS = ["Unimed", "Bradesco Saúde", "SulAmérica", "Particular", "IPSEP"]

MEDICOS = {
    "Clínica Geral": ["Médico CG-1",  "Médico CG-2"],
    "Pediatria":     ["Médico PED-1", "Médico PED-2"],
    "Cardiologia":   ["Médico CAR-1"],
    "Ginecologia":   ["Médico GIN-1", "Médico GIN-2"],
    "Ortopedia":     ["Médico ORT-1"],
    "Dermatologia":  ["Médico DER-1", "Médico DER-2"],
}

# Volume base de atendimentos/dia por especialidade (dias úteis)
VOL_BASE = {
    "Clínica Geral": 18, "Pediatria": 14, "Cardiologia": 8,
    "Ginecologia": 10,   "Ortopedia": 9,  "Dermatologia": 11,
}

# Ticket base por especialidade (R$)
TICKET_BASE = {
    "Clínica Geral": 180, "Pediatria": 200, "Cardiologia": 380,
    "Ginecologia": 280,   "Ortopedia": 320, "Dermatologia": 260,
}

# Fração do volume diário por convênio
CONV_VOLUME = {
    "Unimed": 0.30, "Bradesco Saúde": 0.22,
    "SulAmérica": 0.18, "Particular": 0.20, "IPSEP": 0.10,
}

# Fator de desconto sobre o ticket base por convênio
CONV_DESCONTO = {
    "Unimed": 0.68, "Bradesco Saúde": 0.72,
    "SulAmérica": 0.70, "Particular": 1.00, "IPSEP": 0.60,
}

# Taxa base de inadimplência por convênio
TAXA_INADIM = {
    "Unimed": 0.03, "Bradesco Saúde": 0.04,
    "SulAmérica": 0.05, "Particular": 0.18, "IPSEP": 0.22,
}

# Schema esperado por dataset — usado na validação final
SCHEMA = {
    "atendimentos": [
        "data", "especialidade", "convenio", "status", "quantidade",
        "mes", "ano", "semana_ano", "dia_semana",
    ],
    "receita": [
        "mes_dt", "especialidade", "convenio", "atendimentos",
        "ticket_base", "desc_conv", "ticket_medio", "receita_bruta",
    ],
    "inadimplencia": [
        "mes_dt", "especialidade", "convenio", "atendimentos",
        "taxa_inadim", "ticket_medio_conv", "valor_total",
        "valor_inadim", "valor_recebido", "perc_inadim",
    ],
    "agenda": [
        "mes_dt", "especialidade", "medico", "turno", "convenio",
        "slots_total", "slots_ocupados", "taxa_ocupacao",
    ],
}


# ─────────────────────────────────────────────────────────────
# CLASSE GERADORA — rng isolado, sem estado global
# ─────────────────────────────────────────────────────────────

class ClinicaDataGenerator:
    """
    Gera os quatro datasets sintéticos da Clínica Vida Plena.
    O gerador de números aleatórios é isolado dentro da instância —
    não afeta nem é afetado por outros módulos que usem numpy.random.
    """

    def __init__(self, seed: int = 42):
        self.rng   = np.random.default_rng(seed)
        self.datas = [
            INICIO + timedelta(d)
            for d in range((FIM - INICIO).days + 1)
        ]

    # ── helpers ──────────────────────────────────────────────

    def _ticket_medio_convenio(self, especialidade: str, convenio: str) -> float:
        """Ticket médio real: ticket_base × desconto_convênio."""
        return TICKET_BASE[especialidade] * CONV_DESCONTO[convenio]

    def _validar_schema(self, df: pd.DataFrame, nome: str) -> None:
        """Valida colunas obrigatórias imediatamente após a geração."""
        esperadas = set(SCHEMA[nome])
        presentes = set(df.columns)
        faltando  = esperadas - presentes
        if faltando:
            raise SchemaValidationError(
                f"Dataset '{nome}' está faltando colunas: {sorted(faltando)}"
            )

    # ── 1. ATENDIMENTOS ──────────────────────────────────────

    def gerar_atendimentos(self) -> pd.DataFrame:
        """
        Atendimentos diários por especialidade e convênio.

        Lógica de no-show corrigida:
          - vol_conv representa os atendimentos REALIZADOS
          - falta e cancelamento são calculados sobre os realizados
            com taxas realistas (~9% falta, ~6% cancelamento)
          - o total agendado = realizado + falta + cancelado
        """
        registros = []
        for data in self.datas:
            if data.weekday() == 6:   # sem atendimento aos domingos
                continue
            mes = (data - INICIO).days / 30
            for esp in ESPECIALIDADES:
                tendencia = 1 + 0.06 * (mes / 24)
                sazon     = 1 + 0.12 * np.sin(2 * np.pi * mes / 12 + 0.5)
                ruido     = self.rng.normal(1.0, 0.08)
                fator_dia = 0.55 if data.weekday() == 5 else 1.0
                # vol_real: atendimentos efetivamente realizados no dia
                vol_real  = max(
                    1,
                    int(VOL_BASE[esp] * tendencia * sazon * ruido * fator_dia)
                )

                for conv, frac in CONV_VOLUME.items():
                    # realizados por convênio
                    n_real = max(0, int(vol_real * frac + self.rng.integers(-1, 2)))
                    if n_real == 0:
                        continue

                    # falta e cancelamento como % dos realizados — taxas realistas
                    # usa rng.binomial para preservar variância mesmo com n_real pequeno
                    taxa_falta  = self.rng.uniform(0.07, 0.12)   # 7–12%
                    taxa_cancel = self.rng.uniform(0.04, 0.08)   # 4–8%
                    n_falta     = int(self.rng.binomial(n_real, taxa_falta))
                    n_cancel    = int(self.rng.binomial(n_real, taxa_cancel))

                    for status, n in [
                        ("Realizado",  n_real),
                        ("Falta",      n_falta),
                        ("Cancelado",  n_cancel),
                    ]:
                        if n == 0:
                            continue
                        registros.append({
                            "data":          data,
                            "especialidade": esp,
                            "convenio":      conv,
                            "status":        status,
                            "quantidade":    n,
                        })

        df = pd.DataFrame(registros)
        df["data"]       = pd.to_datetime(df["data"])
        df["mes"]        = df["data"].dt.to_period("M").astype(str)
        df["ano"]        = df["data"].dt.year
        df["semana_ano"] = df["data"].dt.isocalendar().week.astype(int)
        df["dia_semana"] = df["data"].dt.day_name()
        self._validar_schema(df, "atendimentos")
        return df

    # ── 2. RECEITA ───────────────────────────────────────────

    def gerar_receita(self, df_atend: pd.DataFrame) -> pd.DataFrame:
        """
        Receita mensal por especialidade e convênio.
        Ticket médio = ticket_base × desconto_convênio × ruído leve.
        Dois eventos intencionais embutidos:
          - Jul/2024: pico em Cardiologia/Particular (evento check-up executivo)
          - Mar/2024: queda geral de 35% (paralisação operacional)
        """
        real = df_atend[df_atend["status"] == "Realizado"].copy()
        real["mes_dt"] = real["data"].dt.to_period("M").dt.to_timestamp()

        agg = (
            real.groupby(["mes_dt", "especialidade", "convenio"])["quantidade"]
            .sum()
            .reset_index()
            .rename(columns={"quantidade": "atendimentos"})
        )

        agg["ticket_base"]   = agg["especialidade"].map(TICKET_BASE)
        agg["desc_conv"]     = agg["convenio"].map(CONV_DESCONTO)
        ruido_ticket         = self.rng.normal(1.0, 0.04, len(agg))
        agg["ticket_medio"]  = (agg["ticket_base"] * agg["desc_conv"] * ruido_ticket).round(2)
        agg["receita_bruta"] = (agg["atendimentos"] * agg["ticket_medio"]).round(2)

        # Outlier: pico Cardiologia/Particular em Jul/2024
        mask_pico = (
            (agg["mes_dt"] == "2024-07-01") &
            (agg["especialidade"] == "Cardiologia") &
            (agg["convenio"] == "Particular")
        )
        agg.loc[mask_pico, "receita_bruta"] *= 2.8
        agg.loc[mask_pico, "atendimentos"]   = (
            agg.loc[mask_pico, "atendimentos"] * 2.8
        ).astype(int)

        # Queda: paralisação operacional em Mar/2024 (–35%)
        mask_greve = agg["mes_dt"] == "2024-03-01"
        agg.loc[mask_greve, "receita_bruta"] *= 0.65
        agg.loc[mask_greve, "atendimentos"]   = (
            agg.loc[mask_greve, "atendimentos"] * 0.65
        ).astype(int)

        self._validar_schema(agg, "receita")
        return agg

    # ── 3. INADIMPLÊNCIA ─────────────────────────────────────

    def gerar_inadimplencia(self, df_atend: pd.DataFrame) -> pd.DataFrame:
        """
        Inadimplência mensal por especialidade e convênio.

        Correções aplicadas:
          - Coluna 'especialidade' adicionada — permite cruzamento com receita
          - valor_total calculado com ticket_medio real por especialidade/convênio
            (fim do ticket fixo de R$220 que distorcia até 26% os valores)
          - Piora intencional de inadimplência em Particular/Q1-2024
        """
        real = df_atend[df_atend["status"] == "Realizado"].copy()
        real["mes_dt"] = real["data"].dt.to_period("M").dt.to_timestamp()

        agg = (
            real.groupby(["mes_dt", "especialidade", "convenio"])["quantidade"]
            .sum()
            .reset_index()
            .rename(columns={"quantidade": "atendimentos"})
        )

        # Ticket médio real por especialidade × convênio
        agg["ticket_medio_conv"] = agg.apply(
            lambda r: self._ticket_medio_convenio(r["especialidade"], r["convenio"]),
            axis=1,
        ).round(2)

        agg["taxa_inadim"]    = agg["convenio"].map(TAXA_INADIM)
        ruido_vol             = self.rng.normal(1.0, 0.08, len(agg))
        agg["valor_total"]    = (agg["atendimentos"] * agg["ticket_medio_conv"] * ruido_vol).round(2)

        ruido_inadim          = abs(self.rng.normal(1.0, 0.15, len(agg)))
        agg["valor_inadim"]   = (agg["valor_total"] * agg["taxa_inadim"] * ruido_inadim).round(2)

        # Garante que valor_inadim nunca ultrapassa valor_total
        agg["valor_inadim"]   = agg[["valor_inadim", "valor_total"]].min(axis=1)
        agg["valor_recebido"] = (agg["valor_total"] - agg["valor_inadim"]).round(2)
        agg["perc_inadim"]    = (agg["valor_inadim"] / agg["valor_total"] * 100).round(2)

        # Piora intencional: Particular/Q1-2024
        mask_q1 = (
            (agg["convenio"] == "Particular") &
            (agg["mes_dt"].dt.year == 2024) &
            (agg["mes_dt"].dt.month <= 3)
        )
        agg.loc[mask_q1, "valor_inadim"]   = (
            agg.loc[mask_q1, "valor_inadim"] * 1.6
        ).clip(upper=agg.loc[mask_q1, "valor_total"])
        agg.loc[mask_q1, "valor_recebido"] = (
            agg.loc[mask_q1, "valor_total"] - agg.loc[mask_q1, "valor_inadim"]
        ).round(2)
        agg.loc[mask_q1, "perc_inadim"]    = (
            agg.loc[mask_q1, "valor_inadim"] / agg.loc[mask_q1, "valor_total"] * 100
        ).round(2)

        self._validar_schema(agg, "inadimplencia")
        return agg

    # ── 4. AGENDA ────────────────────────────────────────────

    def gerar_agenda(self) -> pd.DataFrame:
        """
        Ocupação mensal por médico, turno e convênio.

        Correção aplicada:
          - Coluna 'convenio' adicionada, distribuída proporcionalmente
            por CONV_VOLUME — permite cruzar ocupação com receita/inadimplência
        """
        registros = []
        meses     = pd.period_range(start="2023-01", end="2024-12", freq="M")
        turnos    = ["Manhã", "Tarde"]
        dias_uteis = 22

        for mes in meses:
            for esp, medicos in MEDICOS.items():
                for medico in medicos:
                    for turno in turnos:
                        slots_total = dias_uteis * 8
                        if turno == "Tarde":
                            slots_total = int(slots_total * 0.85)

                        taxa_ocup = self.rng.uniform(0.55, 0.92)
                        if esp == "Cardiologia":
                            taxa_ocup = min(0.98, taxa_ocup * 1.18)
                        if str(mes) == "2024-03":
                            taxa_ocup *= 0.65

                        # Distribui slots ocupados por convênio
                        slots_ocup_total = int(slots_total * taxa_ocup)
                        slots_restantes  = slots_ocup_total

                        conv_list = list(CONV_VOLUME.keys())
                        for i, conv in enumerate(conv_list):
                            if i == len(conv_list) - 1:
                                slots_conv = slots_restantes
                            else:
                                frac       = CONV_VOLUME[conv]
                                ruido_frac = self.rng.normal(1.0, 0.05)
                                slots_conv = min(
                                    slots_restantes,
                                    max(0, round(slots_ocup_total * frac * ruido_frac))
                                )
                                slots_restantes -= slots_conv

                            registros.append({
                                "mes_dt":        mes.to_timestamp(),
                                "especialidade": esp,
                                "medico":        medico,
                                "turno":         turno,
                                "convenio":      conv,
                                "slots_total":   round(slots_total * CONV_VOLUME[conv]),
                                "slots_ocupados": slots_conv,
                                "taxa_ocupacao": round(
                                    slots_conv / max(1, round(slots_total * CONV_VOLUME[conv])) * 100, 1
                                ),
                            })

        df = pd.DataFrame(registros)
        self._validar_schema(df, "agenda")
        return df


# ─────────────────────────────────────────────────────────────
# I/O — separado da lógica de geração
# ─────────────────────────────────────────────────────────────

def salvar(df: pd.DataFrame, nome: str, data_dir: Path) -> None:
    """Salva DataFrame como CSV no diretório de dados."""
    caminho = data_dir / f"{nome}.csv"
    df.to_csv(caminho, index=False)
    print(f"[OK] {nome}.csv — {len(df):,} linhas → {caminho}")


# ─────────────────────────────────────────────────────────────
# PONTO DE ENTRADA
# ─────────────────────────────────────────────────────────────

def main() -> None:
    """
    Orquestra a geração dos 4 datasets sintéticos da Clínica Vida Plena.

    Execução:
        python gerar_dados.py
    """
    data_dir = Path(__file__).parent / "data"
    data_dir.mkdir(exist_ok=True)

    print("\n" + "═" * 55)
    print("  Gerando dados — Clínica Vida Plena Ltda.")
    print("  seed=42 | Jan/2023 – Dez/2024")
    print("═" * 55 + "\n")

    gen = ClinicaDataGenerator(seed=42)

    df_atend = gen.gerar_atendimentos()
    salvar(df_atend, "atendimentos", data_dir)

    df_rec = gen.gerar_receita(df_atend)
    salvar(df_rec, "receita", data_dir)

    df_inad = gen.gerar_inadimplencia(df_atend)
    salvar(df_inad, "inadimplencia", data_dir)

    df_ag = gen.gerar_agenda()
    salvar(df_ag, "agenda", data_dir)

    # ── Resumo de validação ──────────────────────────────────
    real  = df_atend[df_atend["status"] == "Realizado"]["quantidade"].sum()
    falta = df_atend[df_atend["status"] == "Falta"]["quantidade"].sum()
    canc  = df_atend[df_atend["status"] == "Cancelado"]["quantidade"].sum()
    total = real + falta + canc

    rec_2023 = df_rec[df_rec["mes_dt"].dt.year == 2023]["receita_bruta"].sum()
    rec_2024 = df_rec[df_rec["mes_dt"].dt.year == 2024]["receita_bruta"].sum()

    print("\n" + "═" * 55)
    print("  ✅  Concluído")
    print(f"  📁  {data_dir.resolve()}")
    print("═" * 55)
    print(f"\n  Realizados   : {real:>8,}  ({real/total*100:.1f}%)")
    print(f"  Faltas       : {falta:>8,}  ({falta/total*100:.1f}%)")
    print(f"  Cancelamentos: {canc:>8,}  ({canc/total*100:.1f}%)")
    print(f"\n  Receita 2023 : R$ {rec_2023:>12,.2f}")
    print(f"  Receita 2024 : R$ {rec_2024:>12,.2f}")
    print(f"  YoY          : {(rec_2024/rec_2023 - 1)*100:>+.2f}%")
    print(f"\n  'especialidade' : atendimentos ✓  receita ✓  inadimplencia ✓")
    print(f"  'convenio'      : atendimentos ✓  receita ✓  inadimplencia ✓  agenda ✓\n")


if __name__ == "__main__":
    main()
