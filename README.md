# Pipeline Atuarial — Padrões e Perfis de Sinistros no Nordeste (AUTOSEG / SUSEP)

Pipeline reprodutível em Python puro (apenas biblioteca padrão, sem dependências externas) para unificação, saneamento cadastral/geográfico e perfilamento atuarial dos dados do **AUTOSEG (SUSEP)** referentes aos semestres **2019B** e **2020A** nos **9 estados do Nordeste** (BA, SE, PE, PB, RN, AL, CE, PI e MA — Regiões SUSEP 21 a 29).

## Estrutura do Repositório

```text
.
├── processar_nordeste.py            # Script principal do pipeline
├── dados/                           # Recorte Nordeste (Regiões SUSEP 21–29) compactado em .csv.gz
│   ├── ne_casco_2019B.csv.gz        # arq_casco_comp (2019B) filtrado para o Nordeste
│   ├── ne_casco_2020A.csv.gz        # arq_casco_comp (2020A) filtrado para o Nordeste
│   ├── ne_casco3_2019B.csv.gz       # arq_casco3_comp (2019B) filtrado para o Nordeste
│   └── ne_casco3_2020A.csv.gz       # arq_casco3_comp (2020A) filtrado para o Nordeste
├── .gitignore
└── README.md
```

## Requisitos

- **Python 3.8+** (usa exclusivamente bibliotecas padrão: `argparse`, `csv`, `gzip`, `pathlib`, `zipfile`, `xml.sax.saxutils`).

## Como Executar

1. Clone o repositório:
   ```bash
   git clone https://github.com/Roquizito/Padr-es_Perfis_Sinistros_No_Nordeste.git
   cd Padr-es_Perfis_Sinistros_No_Nordeste
   ```

2. Execute o pipeline:
   ```bash
   python3 processar_nordeste.py
   ```

Por padrão, o script lê os arquivos em `./dados` (aceitando `.csv.gz` ou `.csv`) e salva todas as saídas em `./saidas`. Também é possível personalizar os diretórios:

```bash
python3 processar_nordeste.py --input-dir ./dados --output-dir ./saidas
```

## Arquivos Gerados (`./saidas`)

Ao finalizar, o pipeline gera:

- `Planilha_Unificada_Nordeste_Perfis_Rentabilidade_Sinistros.xlsx` — Planilha Excel com 8 abas estruturadas (`Perfis_UF_CapInt_Sexo_Idade`, `Ranking_Mais_Rentaveis`, `Ranking_Maior_Risco_Sinistro`, `Resumo_UF_Capital_Interior`, `Resumo_Demografico_NE`, `Base_Detalhada_Com_Categoria`, `Perfis_Incluindo_PJ` e `Auditoria_Limpeza_Dados`).
- `Nordeste_Perfilamento_Rentabilidade_Sinistros.csv` — Consolidação dos 180 perfis Pessoa Física (Estado × Capital/Interior × Sexo × Faixa Etária).
- `Nordeste_Base_Unificada_Detalhada_Categoria.csv` — Base detalhada incluindo a Categoria Tarifária do veículo.
- `Nordeste_Resumo_Estado_Capital_Interior.csv` — Resumo comparativo Capital/RM vs. Interior por estado.
- `Nordeste_Base_Unificada_Numerica_ReduzLab.csv` — Base puramente numérica (UTF-8, separador `,`) pronta para **ReduzLab / LDA / Machine Learning**, com codificação **One-Hot Encoding** desacoplada para diferenciar Estado e Detalhe da Região sem ordem artificial nem multicolinearidade:
  - `uf_AL` a `uf_SE` (`0/1`): 9 indicadores binários de Estado (substituem `estado_susep_cod` 21–29).
  - `detalhe_AL_Capital` a `detalhe_SE_Capital` (`0/1`): 9 indicadores binários de Capital/RM por UF (`1` = Capital/RM daquela UF; `0` = Interior ou outra UF; substituem `regiao_capital_cod` e `detalhe_regiao_cod`).
  - Demais variáveis numéricas (`sexo_cod`, `faixa_etaria_cod`, `categoria_tarifaria_cod`, 31 métricas atuariais) e a classe alvo `classificacao_perfil_cod` (`1` a `4`) na última coluna.

## Etapas Executadas pelo Pipeline

1. **Mapeamento geográfico (`arq_casco3_comp`)**: saneia CEPs dos 9 estados do Nordeste (recuperando CEPs deslocados em 2019B e descartando inválidos) e calcula pesos proporcionais de exposição entre **Capital/RM** e **Interior**.
2. **Saneamento e unificação (`arq_casco_comp`)**: remove registros com sexo inválido, idade não informada em Pessoa Física, ano-modelo inválido (corrigindo erros de século `2090..2099`), e exposição/prêmio/IS média `<= 0`; separa Pessoa Jurídica (`J`) e unifica chaves repetidas entre 2019B e 2020A.
3. **Cálculo de métricas atuariais e exportação**: calcula frequência por causa (roubo/furto, colisão parcial, perda total, incêndio, assistência), severidade média, prêmio puro, sinistralidade, margem técnica e rankings de rentabilidade e risco.
