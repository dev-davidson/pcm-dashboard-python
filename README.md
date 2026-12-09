# Dashboard de PCM com Python

Dashboard executivo de **PCM (Planejamento e Controle da Manutenção)** em Python: lê uma base de ordens de manutenção (OMs) em Excel, calcula os principais indicadores e gera um arquivo `PCM_Dashboard.xlsx` com KPIs, tabelas e gráficos.

## Indicadores calculados

| Indicador | Fórmula |
|---|---|
| **MTBF** | Tempo total de operação ÷ número de falhas (corretivas) |
| **MTTR** | Tempo total de reparo ÷ número de reparos |
| **Disponibilidade física** | MTBF ÷ (MTBF + MTTR) |
| **Disponibilidade operacional** | (720 − HH de OMs com máquina parada) ÷ 720 |
| **Backlog** | OMs abertas (não finalizadas) e HH pendente, em semanas |
| **Eficiência** | HH previsto ÷ HH realizado |
| **Cumprimento da programação** | HH realizado ÷ HH previsto |
| **Aderência** | OMs iniciadas no prazo ÷ OMs válidas |
| **Preventiva x Corretiva** | HH e quantidade de OMs por tipo de manutenção |

Também são gerados: status das OMs, HH previsto x realizado, HH por plano, por tipo e por equipe, top 15 OMs atrasadas, top 20 desvios de HH, top serviços, parado x funcionando e boletim executivo.

> **Observação:** o MTBF e a disponibilidade usam 720 horas como período de referência (30 dias). A capacidade semanal usada no cálculo do backlog é de 200 HH (`CAPACIDADE_SEMANAL`, no início do script).

## Como rodar

```bash
# 1. Instale as dependências
pip install -r requirements.txt

# 2. Rode com a base de exemplo (fictícia)
python pcm_dashboard.py

# 3. O dashboard é gerado como PCM_Dashboard.xlsx
```

## Como usar com a sua base real

1. Exporte a sua base de OMs para um arquivo Excel chamado `Pasta2.xlsx`, com uma aba chamada **`HH`** e as seguintes colunas:

   | Coluna | Exemplo |
   |---|---|
   | O.M | 1001 |
   | Status O.M | Finalizada |
   | HXH Total Prev. | 12,5 |
   | HXH Total Real | 14,0 |
   | Dt Manut. | 02/11/2026 |
   | Primeiro Reporte | 02/11/2026 08:00 |
   | Ultimo Reporte | 02/11/2026 18:00 |
   | Desc. Manutenção | Reparo de redutor com falha |
   | Plano | PL-101 Laminação |
   | Desc. Tipo Manut. | Manutenção Corretiva |
   | Equipe | Equipe A - Mecânica |
   | Desc. Planejador | Ana Silva |
   | Intervenção | PARADO |

2. Rode informando o arquivo:

   ```bash
   python pcm_dashboard.py Pasta2.xlsx
   ```

> A sua base real (`Pasta2.xlsx`) e o dashboard gerado (`PCM_Dashboard.xlsx`) estão no `.gitignore` e **não** devem ser enviados ao repositório.

## Base de exemplo

O arquivo `exemplo_base_oms.xlsx` contém 24 OMs **fictícias** (aba `HH`), só para testar o script e ver o dashboard funcionando. Nenhum dado real de empresa foi usado.

Com a base de exemplo, o resultado é:

- Total de OMs: 24 · Backlog: 10 OMs (1,07 semana)
- HH previsto: 528,5 · HH realizado: 530,2
- Eficiência: 99,68% · Cumprimento: 100,32%
- MTBF: 120 h · MTTR: 10,54 h · Disponibilidade física: 91,92%

## Estrutura

```
pcm-dashboard-python/
├── pcm_dashboard.py          # Script principal
├── exemplo_base_oms.xlsx     # Base fictícia de exemplo (aba "HH")
├── requirements.txt          # pandas e openpyxl
├── .gitignore
└── README.md
```

## Requisitos

- Python 3.9+
- pandas e openpyxl (ver `requirements.txt`)

## Autor

**Davidson Oliveira** — Analista de PCM II, MBA em Engenharia de Manutenção 4.0 (UTFPR)

- Site: https://davidev.tec.br/
- LinkedIn: https://www.linkedin.com/in/davidson-desenvolvedor
- GitHub: https://github.com/dev-davidson
