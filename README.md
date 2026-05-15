# Análise Exploratória com Storytelling
### Clínica Vida Plena Ltda. · João Pessoa – PB · Jan/2023 – Dez/2024

> Projeto de portfólio de análise exploratória de dados com storytelling em 3 atos,
> dados sintéticos e relatório executivo exportável em PDF e Excel.

Parte do portfólio de **Gary Rainer Chumacero Vanderlei** — Analista de Dados · FP&A · BI Financeiro.

---

## O Problema

A direção de uma clínica multiespecialidades sabe que a receita cresce, mas não sabe por que a margem aperta. O fechamento financeiro chega semanas depois do mês encerrado. Algumas especialidades vivem com agenda lotada enquanto outras terminam o dia com slots vazios. Convênios com alto volume escondem inadimplência crônica. Pacientes faltam sem processo de confirmação. As perguntas que importam — qual especialidade compensa, qual convênio vale manter, onde está a ociosidade — ficam sem resposta porque os dados existem mas nunca foram organizados para respondê-las.

**Este projeto resolve esse problema:** uma análise exploratória end-to-end que transforma quatro datasets operacionais em respostas concretas sobre receita, ocupação, inadimplência e no-show — com visualizações orientadas à decisão, narrativa estruturada em 3 atos e relatório executivo exportável em PDF e Excel.

---

## Visão Geral

Este projeto simula o ambiente analítico de uma clínica médica multiespecialidades, cobrindo desde a geração de dados sintéticos até a entrega de uma análise exploratória com storytelling e um relatório executivo. O objetivo é demonstrar boas práticas de análise de dados aplicadas a um contexto de negócio realista — traduzindo volume de atendimentos, mix de convênios e comportamento de agenda em insights que uma diretoria clínica consegue usar.

**Stack principal:** Python 3.10+ · Pandas · NumPy · Matplotlib · Seaborn · ReportLab · OpenPyXL · Pillow · JupyterLab

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=flat-square&logo=pandas&logoColor=white)
![NumPy](https://img.shields.io/badge/NumPy-013243?style=flat-square&logo=numpy&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Matplotlib-11557C?style=flat-square&logo=python&logoColor=white)
![Seaborn](https://img.shields.io/badge/Seaborn-4C72B0?style=flat-square&logo=python&logoColor=white)
![Jupyter](https://img.shields.io/badge/JupyterLab-F37626?style=flat-square&logo=jupyter&logoColor=white)

---

## Demonstração

A análise segue uma **estrutura narrativa em 3 atos**:

| Ato | Foco | Gráficos |
|---|---|---|
| **1 — Panorama** | Visão geral e tendências | G1 Receita mensal + MM3 · G2 Volume por status · G3 Sazonalidade YoY |
| **2 — Diagnóstico** | Segmentação e anomalias | G4 Receita por especialidade · G5 Heatmap anotado · G6 Receita vs Inadimplência por convênio · G7 No-show · G8 Ocupação |
| **3 — Insights** | Síntese e recomendações | G9 Painel de KPIs · G10 Quadrante estratégico |

O relatório exportado cobre as mesmas dimensões em formato executivo — capa, sumário automático, 7 seções analíticas e tabela de recomendações por quadrante.

---

## Arquitetura do Projeto

```
eda-storytelling/
│
├── gerar_dados.py              ← Geração dos 4 datasets sintéticos (ClinicaDataGenerator)
├── gerar_relatorio.py          ← Relatório executivo em PDF + Excel (independente do notebook)
├── requirements.txt            ← Dependências com versões fixadas
├── README.md                   ← Documentação do projeto
│
├── notebooks/
│   └── eda_storytelling.ipynb  ← Análise exploratória com storytelling em 3 atos
│
├── data/                       ← CSVs gerados (ignorados pelo Git)
│   ├── atendimentos.csv        ← Diário / especialidade / convênio / status
│   ├── receita.csv             ← Mensal / especialidade / convênio / ticket médio
│   ├── inadimplencia.csv       ← Mensal / especialidade / convênio / inadimplência
│   └── agenda.csv              ← Mensal / médico / turno / convênio / ocupação
│
├── exports/                    ← Relatórios gerados (ignorados pelo Git)
│   ├── relatorio_clinica.pdf
│   └── relatorio_clinica.xlsx
│
└── imagens/                    ← PNGs exportados pelo notebook (ignorados pelo Git)
    ├── 01_receita_mensal.png
    ├── 02_volume_atendimentos.png
    ├── 03_sazonalidade.png
    ├── 04_receita_especialidade.png
    ├── 05_heatmap_receita.png
    ├── 06_convenios.png
    ├── 07_noshow.png
    ├── 08_ocupacao.png
    ├── 09_kpi_painel.png
    └── 10_quadrante.png
```

---

## Instalação e Execução

### 1. Clone o repositório

```bash
git clone https://github.com/Gary-Rainer-Chumacero-Vanderlei/eda-storytelling.git
cd eda-storytelling
```

### 2. Crie e ative o ambiente virtual

```bash
python -m venv .venv

# Linux / macOS
source .venv/bin/activate

# Windows
.venv\Scripts\activate
```

### 3. Instale as dependências

```bash
# Produção — gerar_dados.py e gerar_relatorio.py
pip install -r requirements.txt

# Desenvolvimento — inclui JupyterLab, pytest e mypy
pip install -r requirements-dev.txt
```

### 4. Gere os datasets sintéticos

```bash
python gerar_dados.py
```

Cria os quatro CSVs em `data/`:
- `atendimentos.csv` — ~19.200 linhas (diário · especialidade · convênio · status)
- `receita.csv` — 720 linhas (mensal · especialidade · convênio)
- `inadimplencia.csv` — 720 linhas (mensal · especialidade · convênio)
- `agenda.csv` — 2.400 linhas (mensal · médico · turno · convênio)

> Os CSVs são ignorados pelo Git (`.gitignore`). Qualquer pessoa que clone o repositório
> recria os mesmos dados executando este comando — `seed=42` garante reprodutibilidade.

### 5. Gere o relatório executivo

```bash
python gerar_relatorio.py
```

Cria dois arquivos em `exports/`:
- `relatorio_clinica.pdf` — Relatório executivo completo (capa + 7 seções + ABNT NBR 14724:2011)
- `relatorio_clinica.xlsx` — Workbook com 4 abas analíticas e formatação condicional

### 6. Execute a análise exploratória (notebook)

```bash
# Execute sempre a partir da raiz do projeto
jupyter lab --no-browser
```

O terminal exibirá uma URL no formato `http://localhost:8888/lab?token=...` — copie e cole manualmente no navegador.

> **Windows:** usar `jupyter lab` sem a flag `--no-browser` pode gerar o erro `ERR_ACCESS_DENIED`
> ao tentar abrir o arquivo HTML de runtime. A flag evita esse comportamento.

Navegue até `notebooks/` → abra `eda_storytelling.ipynb` → execute as células em sequência com `Shift + Enter`.

Os 10 gráficos são salvos automaticamente em `imagens/`.

> **Atenção:** inicie o JupyterLab sempre a partir da raiz do projeto (`eda-storytelling/`),
> não de dentro da pasta `notebooks/`. A célula de setup resolve o caminho automaticamente,
> mas o servidor precisa enxergar `data/` e `imagens/` a partir da raiz.

---

## Relatório Executivo

### PDF

Gerado com **ReportLab**, seguindo as margens da ABNT NBR 14724:2011 (Superior 3 cm · Inferior 2 cm · Esquerda 3 cm · Direita 2 cm). Corpo em Helvetica 11 pt com entrelinha 1,5; captions em 9 pt. Capa com fundo escuro e KPIs em destaque; corpo em fundo branco para máxima legibilidade e impressão.

| Seção | Conteúdo |
|---|---|
| 1 — Contexto | Problema de negócio e escopo da análise |
| 2 — Painel de KPIs | 8 indicadores com formatação por performance |
| 3 — Receita | Evolução mensal + receita por especialidade |
| 4 — Inadimplência | Taxa por convênio com recomendação acionável |
| 5 — Eficiência Operacional | Ocupação e no-show por especialidade |
| 6 — Quadrante Estratégico | Posicionamento + tabela de ações por quadrante |
| 7 — Conclusão | 4 achados principais e próximos passos |

### Workbook Excel

Gerado com **OpenPyXL** e organizado em 4 abas com formatação condicional e totalizadores com fórmulas nativas:

| Aba | Conteúdo |
|---|---|
| 📋 Resumo | KPIs consolidados do período com formatação por performance |
| 📊 Receita | Receita mensal com escala de cor e totalizadores |
| 💸 Inadimplência | Flag vermelho (> 15%) e verde (< 6%) automático |
| 📅 Agenda | Ocupação com escala de cor por slot |

---

## Datasets Sintéticos

Os dados são gerados por `ClinicaDataGenerator` com `seed=42` — isolado em classe para não contaminar outros módulos que usem `numpy.random`.

### Atendimentos

| Parâmetro | Valor |
|---|---|
| Período | Jan/2023 – Dez/2024 (sem domingos) |
| Especialidades | Clínica Geral · Pediatria · Cardiologia · Ginecologia · Ortopedia · Dermatologia |
| Convênios | Unimed · Bradesco Saúde · SulAmérica · Particular · IPSEP |
| Taxa de falta | 7% – 12% dos realizados (distribuição binomial) |
| Taxa de cancelamento | 4% – 8% dos realizados |
| Sábado | Volume reduzido a 55% do dia útil |

### Receita

| Parâmetro | Valor |
|---|---|
| Ticket base | Clínica Geral R$180 · Pediatria R$200 · Cardiologia R$380 · Ginecologia R$280 · Ortopedia R$320 · Dermatologia R$260 |
| Desconto por convênio | Particular 100% · Bradesco 72% · SulAmérica 70% · Unimed 68% · IPSEP 60% |
| Crescimento 2024 | Tendência leve embutida na sazonalidade |
| Outlier Jul/2024 | Cardiologia/Particular × 2,8 (evento check-up executivo) |
| Queda Mar/2024 | –35% geral (paralisação operacional) |

### Inadimplência

| Parâmetro | Valor |
|---|---|
| Granularidade | Mensal · especialidade · convênio (ticket real — não fixo) |
| Taxa base IPSEP | 22% |
| Taxa base Particular | 18% |
| Taxa base Unimed | 3% |
| Evento intencional | Particular/Q1-2024 × 1,6 (piora de inadimplência) |
| Regra de negócio | `valor_inadim` nunca ultrapassa `valor_total` |

### Agenda

| Parâmetro | Valor |
|---|---|
| Médicos | 11 profissionais distribuídos entre as 6 especialidades |
| Slots por turno | 8 slots/dia × 22 dias úteis (tarde: 85%) |
| Ocupação base | 55% – 92% por médico/turno |
| Cardiologia | Fator × 1,18 — saturação confirmada |
| Mar/2024 | × 0,65 — impacto da paralisação |

---

## Principais Achados

1. **Crescimento estável, vulnerável a choques** — receita cresceu **+0,66%** em 2024 vs 2023; dois eventos pontuais distorcem a percepção de desempenho
2. **Sazonalidade real aponta setembro** — mês mais fraco (-12,2% abaixo da média); março/2024 foi anomalia da paralisação, não sazonalidade estrutural
3. **Inadimplência concentrada** — IPSEP (22,0%) e Particular (19,6%) exigem revisão contratual e régua de cobrança proativa
4. **No-show é receita recuperável** — 8,2% de faltas sobre agendados; confirmação ativa 24h antes estima recuperação de 30%–50%
5. **Cardiologia tem demanda reprimida** — 84,4% de ocupação com 1 médico e maior ticket da clínica (R$380); maior alavanca de crescimento com retorno imediato

---

## Boas Práticas Aplicadas

### Gerador encapsulado em classe
`ClinicaDataGenerator` isola o `rng` dentro da instância — não afeta nem é afetado por outros módulos que usem `numpy.random`. Reprodutibilidade garantida com `seed=42`.

### Separação entre lógica e I/O
As funções `gerar_*` retornam DataFrames puros. A função `salvar()` cuida da escrita em disco separadamente — facilita testes e reuso sem dependência de sistema de arquivos.

### Validação de schema na carga
Tanto o notebook quanto o `gerar_relatorio.py` validam as colunas obrigatórias de cada CSV imediatamente na carga. Erros aparecem com mensagem acionável — não no meio de um cálculo.

### Exceções customizadas
`DataNotFoundError` e `SchemaValidationError` identificam o tipo de problema com precisão, orientando o usuário sobre a ação correta (regenerar os dados vs. verificar o arquivo).

### Relatório independente do notebook
`gerar_relatorio.py` não importa nem depende do notebook — pode ser executado diretamente em qualquer ambiente com os CSVs disponíveis. O design system de cores é compartilhado entre os dois para garantir consistência visual.

### Reprodutibilidade end-to-end
Qualquer pessoa que clone o repositório e execute `python gerar_dados.py` obtém exatamente os mesmos CSVs, os mesmos gráficos e os mesmos números no relatório.

---

## Tecnologias e Versões

| Biblioteca | Versão | Uso |
|---|---|---|
| Python | 3.10+ | Linguagem principal |
| Pandas | 3.0.2 | Manipulação e agregação de dados |
| NumPy | 2.4.4 | Geração de dados e vetorização |
| Matplotlib | 3.10.8 | Gráficos estáticos (EDA e relatório) |
| Seaborn | 0.13.2 | Heatmap e estilos na EDA |
| ReportLab | 4.4.10 | Geração do relatório em PDF (ABNT) |
| OpenPyXL | 3.1.5 | Geração do workbook Excel |
| Pillow | 12.1.1 | Cálculo de proporção de imagens no PDF |
| JupyterLab | 4.5.0 | Ambiente do notebook *(dev)* |
| pytest | 8.3.5 | Testes automatizados *(dev)* |
| mypy | 1.11.2 | Verificação estática de tipos *(dev)* |

---

## Autor

**Gary Rainer Chumacero Vanderlei**
Contador (CRC ativo) · Analista de Dados · Master Black Belt Lean Six Sigma

- LinkedIn: [linkedin.com/in/garyrainercv](https://www.linkedin.com/in/garyrainercv)
- GitHub: [github.com/gary-rainer-chumacero-vanderlei](https://github.com/gary-rainer-chumacero-vanderlei)
- Email: garyvanderlei@gmail.com
- João Pessoa – PB
