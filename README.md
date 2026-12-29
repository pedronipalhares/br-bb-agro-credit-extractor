# Brazil · BB agro credit

Break down Banco do Brasil’s agricultural lending by use of funds. A change in the mix of borrowers can affect credit quality.

**Macro and credit** · Python 3.11 · [Portfolio index](https://github.com/pedronipalhares/equity-research-data)

> **Download verified** · The live run produced 9 local file(s) and passed the runner’s output checks. This confirms retrieval at test time. It does not establish that every historical period is complete.

## Data and method

**Source** — `ri.bb.com.br`

1. [br_bb_agro_credit](extractors/br_bb_agro_credit.py) → `BR_BB_AGRO_BY_DESTINATION.csv`, `BR_BB_AGRO_BY_ITEM.csv`, `BR_BB_AGRO_BY_LINE.csv` and additional files.

**Implementation guide** — [`parse_date_header()`](extractors/br_bb_agro_credit.py#L61) · [`clean_col_name()`](extractors/br_bb_agro_credit.py#L96) · [`_download_spreadsheet()`](extractors/br_bb_agro_credit.py#L258) · [`_read_raw_sheet()`](extractors/br_bb_agro_credit.py#L290) · [`_build_col_map()`](extractors/br_bb_agro_credit.py#L308) · [`save_data()`](extractors/br_bb_agro_credit.py#L686) · [`run()`](extractors/br_bb_agro_credit.py#L692)

## Installation

Use an isolated environment. The commands below use macOS or Linux.

```sh
git clone https://github.com/pedronipalhares/br-bb-agro-credit-extractor.git
cd br-bb-agro-credit-extractor
python3.11 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m playwright install chromium
```

## Access and configuration

The code does not require an API key. Access remains subject to the source provider’s terms and availability.

## Run and verify

```sh
python -m unittest -v
python run.py --check
python run.py
```

The tests load the source modules with outbound connections disabled and check local file writes, empty results, path containment and log redaction. The second command prints the [execution plan](source.json) without downloading data. The final command runs the pipeline.

## Outputs

Look under `datasets/`. The runner checks for populated files and reports how many were written during this run. A prior file can remain available when the source has no update. Check observation dates before using it.

| File or pattern | Fields and units |
| --- | --- |
| `BR_BB_AGRO_BY_DESTINATION.csv` | `DATE`, `Agroindustrial`, `Carteira_de_Credito`, `Cedula_de_Produto_Rural_e_Garantias`, `Certificados_de_Direitos_Creditorios_do_Agronegocio`, `Comercializacao`, `Custeio`, `Demais`, `Industrializacao`, `Investimento`, `Renegociacao_de_Dividas_Rurais` |
| `BR_BB_AGRO_BY_ITEM.csv` | `DATE`, `Agroindustrial`, `Algodao`, `Armazenagem`, `Arroz`, `Avicultura`, `BB_Regulariza_Agro_MP_1_314_25`, `Cafe`, `Caminhoes_veiculos`, `Cana`, `Carne`, `Carteira_de_Credito`, `Cedula_do_Produtor_Rural_e_Garantias`, `Certificados_de_Direitos_Creditorios_do_Agronegocio` and 10 more |
| `BR_BB_AGRO_BY_LINE.csv` | `DATE`, `BB_Regulariza_Agro_MP_1314`, `BNDES_Finame_Rural`, `Baixo_Carbono`, `Carteira_de_Credito`, `Cedula_de_Produto_Rural_e_Garantias`, `Certificados_de_Direitos_Creditorios_do_Agronegocio`, `Comercializacao_Agropecuaria`, `Credito_Agroindustrial`, `Custeio_Agropecuario`, `Demais`, `FCO_Rural`, `Industrializacao`, `Investimento_Agropecuario` and 2 more |
| `BR_BB_AGRO_BY_SIZE.csv` | `DATE`, `Carteira_de_Credito`, `Cedula_de_Produto_Rural_e_Garantias`, `Certificados_de_Direitos_Creditorios_do_Agronegocio`, `Cooperativas`, `Empresas`, `Medio_e_Grande`, `Pequeno` |
| `BR_BB_AGRO_BY_SOURCE.csv` | `DATE`, `BNDES_Finame`, `Carteira_de_Credito`, `Demais`, `Depositos_a_Vista`, `FAT`, `FCO`, `LCA`, `Poupanca` |
| `BR_BB_AGRO_COVERAGE.csv` | `DATE`, `Carteira_Agro`, `Indice_Cobertura`, `Op_Vencidas_30d`, `Op_Vencidas_30d_Pct`, `Op_Vencidas_90d`, `Op_Vencidas_90d_Pct`, `Perda_Esperada` |
| `BR_BB_AGRO_DELINQUENCY.csv` | `DATE`, `NaoProrrog_Baixa_para_Prejuizo`, `NaoProrrog_Carteira`, `NaoProrrog_Op_Vencidas_90d`, `NaoProrrog_Op_Vencidas_90d_Pct`, `NaoProrrog_Provisao`, `NaoProrrog_Provisao_Carteira_Pct`, `Prorrog_Baixa_para_Prejuizo`, `Prorrog_Carteira`, `Prorrog_Op_Vencidas_90d`, `Prorrog_Op_Vencidas_90d_Pct`, `Prorrog_Provisao`, `Prorrog_Provisao_Carteira_Pct`, `Total_Baixa_para_Prejuizo` and 5 more |
| `BR_BB_AGRO_EQUAL_RESOURCES.csv` | `DATE`, `Carteira_de_Credito`, `Cedula_de_Produto_Rural_e_Garantias`, `Certificados_de_Direitos_Creditorios_do_Agronegocio`, `Equalizaveis_Comercializacao`, `Equalizaveis_Custeio`, `Equalizaveis_Demais`, `Equalizaveis_Investimento`, `Recursos_Equalizaveis`, `Recursos_Nao_Equalizaveis` |
| `BR_BB_AGRO_EQUAL_REVENUE.csv` | `DATE`, `Fator_de_Ponderacao`, `Receitas_de_Equalizacao` |
| `INFO -   BR_BB_AGRO_BY_DESTINATION.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_BY_ITEM.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_BY_LINE.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_BY_SIZE.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_BY_SOURCE.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_COVERAGE.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_DELINQUENCY.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_EQUAL_RESOURCES.csv` | Source-dependent fields. Inspect the output header. |
| `INFO -   BR_BB_AGRO_EQUAL_REVENUE.csv` | Source-dependent fields. Inspect the output header. |

## Inspect a result

Run this from the repository root after a successful refresh.

```python
from pathlib import Path

import pandas as pd

files = sorted(Path("datasets").glob("BR_BB_AGRO_BY_DESTINATION.csv"))
if not files:
    raise FileNotFoundError("Check the download summary and available products.")
frame = pd.read_csv(files[0], low_memory=False)
print(files[0].name, frame.shape)
print(frame.columns.tolist())
print(frame.tail(5).to_string(index=False))
```

## Troubleshooting and reproducibility

- **Access error** — Check the provider’s availability and your access rights. For HTTP 429, wait before retrying. Keep certificate verification enabled.
- **Empty or changed output** — Compare the source release with the expected fields above. Review the parser before filling gaps or treating missing values as zero.
- **Revision history** — Archive dated copies outside Git and record the retrieval date and source release. Re-running the same query can revise prior periods.

The repository tracks code and declared reference files. Credentials, local inputs, downloaded data, logs and virtual environments stay out of Git. Review the original provider’s terms before sharing derived data.
