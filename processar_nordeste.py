#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pipeline de Unificação, Saneamento e Perfilamento Atuarial - Região Nordeste (AUTOSEG / SUSEP)
Unifica os semestres 2019B e 2020A para os 9 estados do Nordeste (BA, SE, PE, PB, RN, AL, CE, PI, MA),
cruza arq_casco_comp (Sexo, Idade) com arq_casco3_comp (CEP -> Capital vs. Interior) proporcionalmente à exposição,
trata dados sujos e repetições, e gera as tabelas/planilhas finais (.csv e .xlsx).
"""

import argparse
import csv
import gzip
from pathlib import Path
import zipfile
from xml.sax.saxutils import escape

ESTADOS_NE = {
    '21': ('BA', 'Bahia', 'Salvador'),
    '22': ('SE', 'Sergipe', 'Aracaju'),
    '23': ('PE', 'Pernambuco', 'Recife'),
    '24': ('PB', 'Paraíba', 'João Pessoa'),
    '25': ('RN', 'Rio Grande do Norte', 'Natal'),
    '26': ('AL', 'Alagoas', 'Maceió'),
    '27': ('CE', 'Ceará', 'Fortaleza'),
    '28': ('PI', 'Piauí', 'Teresina'),
    '29': ('MA', 'Maranhão', 'São Luís'),
}

UFS_NE_ORDENADAS = sorted(v[0] for v in ESTADOS_NE.values())

SEXO_MAP = {
    'M': 'Masculino',
    'F': 'Feminino',
    'J': 'Pessoa Jurídica',
}

IDADE_MAP = {
    '1': '18 a 25 anos',
    '2': '26 a 35 anos',
    '3': '36 a 45 anos',
    '4': '46 a 55 anos',
    '5': 'Acima de 55 anos',
    '0': 'Não informada / PJ',
}

CAT_MAP = {
    '1': 'Passeio Nacional',
    '2': 'Passeio Importado',
    '3': 'Pick-up (Nac. e Imp.)',
    '4': 'Veículo de Carga',
    '5': 'Motocicleta',
    '6': 'Ônibus',
    '7': 'Utilitários',
    '9': 'Outros',
}

CEP_UF_RANGES = {
    '21': (40000, 48999),
    '22': (49000, 49999),
    '23': (50000, 56999),
    '24': (58000, 58999),
    '25': (59000, 59999),
    '26': (57000, 57999),
    '27': (60000, 63999),
    '28': (64000, 64999),
    '29': (65000, 65999),
}


def parse_float(s):
    if not s:
        return 0.0
    s = s.strip().replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return 0.0


def classify_cep_ne(reg, cep_str):
    if reg not in CEP_UF_RANGES:
        return None, 'uf_fora_ne'
    s = cep_str.strip()
    if not s.isdigit():
        return None, 'cep_nao_numerico'
    cep = int(s)
    lo, hi = CEP_UF_RANGES[reg]
    recovered = False

    if not (lo <= cep <= hi):
        if len(s) == 5 and s.startswith('0') and s != '00000':
            cand = int(s[1:]) * 10
            if lo <= cand <= hi:
                cep = cand
                recovered = True
        if not recovered:
            return None, 'cep_invalido_ou_outra_uf'

    if reg == '21':    # BA: Grande Salvador (40000-43999)
        is_cap = (40000 <= cep <= 43999)
    elif reg == '22':  # SE: Grande Aracaju (49000-49169)
        is_cap = (49000 <= cep <= 49169)
    elif reg == '23':  # PE: Grande Recife (50000-54999)
        is_cap = (50000 <= cep <= 54999)
    elif reg == '24':  # PB: Grande João Pessoa (58000-58109, 58300-58329)
        is_cap = (58000 <= cep <= 58109) or (58300 <= cep <= 58329)
    elif reg == '25':  # RN: Grande Natal (59000-59299)
        is_cap = (59000 <= cep <= 59299)
    elif reg == '26':  # AL: Grande Maceió (57000-57169)
        is_cap = (57000 <= cep <= 57169)
    elif reg == '27':  # CE: Grande Fortaleza (60000-61999)
        is_cap = (60000 <= cep <= 61999)
    elif reg == '28':  # PI: Grande Teresina (64000-64149)
        is_cap = (64000 <= cep <= 64149)
    elif reg == '29':  # MA: Grande São Luís (65000-65139)
        is_cap = (65000 <= cep <= 65139)
    else:
        is_cap = False

    return ('Capital' if is_cap else 'Interior'), ('cep_recuperado' if recovered else 'cep_estrito')


def clean_ano_modelo(ano_str):
    s = ano_str.strip()
    if not s.isdigit():
        return None, 'ano_invalido'
    ano = int(s)
    if 2090 <= ano <= 2099:
        return str(ano - 100), 'ano_corrigido_seculo'
    if 1960 <= ano <= 2021:
        return str(ano), 'ano_valido'
    return None, 'ano_invalido'


def resolve_input_file(input_dir, base_name):
    for ext in ('.csv.gz', '.csv'):
        candidate = input_dir / f'{base_name}{ext}'
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(
        f"Arquivo de entrada não encontrado em '{input_dir}': esperado '{base_name}.csv.gz' ou '{base_name}.csv'."
    )


def open_text_file(path, encoding='latin1'):
    if str(path).endswith('.gz'):
        return gzip.open(path, 'rt', encoding=encoding)
    return open(path, 'r', encoding=encoding)


def parse_args():
    base_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description='Pipeline de Unificação, Saneamento e Perfilamento Atuarial - Região Nordeste (AUTOSEG / SUSEP).'
    )
    parser.add_argument(
        '--input-dir',
        type=Path,
        default=base_dir / 'dados',
        help='Diretório contendo os arquivos ne_casco_*.csv(.gz) e ne_casco3_*.csv(.gz) (padrão: ./dados)',
    )
    parser.add_argument(
        '--output-dir',
        type=Path,
        default=base_dir / 'saidas',
        help='Diretório onde serão salvos os arquivos CSV e XLSX gerados (padrão: ./saidas)',
    )
    return parser.parse_args()


def main():
    args = parse_args()
    input_dir = args.input_dir
    output_dir = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    casco3_files = [
        resolve_input_file(input_dir, 'ne_casco3_2019B'),
        resolve_input_file(input_dir, 'ne_casco3_2020A'),
    ]
    casco_files = [
        resolve_input_file(input_dir, 'ne_casco_2019B'),
        resolve_input_file(input_dir, 'ne_casco_2020A'),
    ]

    print('1. Lendo e saneando arq_casco3_comp (2019B e 2020A) para mapeamento Capital vs. Interior...')
    k5_map = {}  # (cod_tarif, reg, cod_mod, ano_mod, envio) -> [exp_cap, exp_int]
    k4_map = {}  # (cod_tarif, reg, cod_mod, ano_mod) -> [exp_cap, exp_int]
    k3_map = {}  # (reg, cod_mod) -> [exp_cap, exp_int]
    k1_map = {}  # reg -> [exp_cap, exp_int]

    cep_stats = {'total': 0, 'cep_estrito': 0, 'cep_recuperado': 0, 'cep_invalido_ou_outra_uf': 0, 'exp_zero': 0}

    for fn in casco3_files:
        with open_text_file(fn, encoding='latin1') as f:
            for line in f:
                p = line.rstrip('\r\n').split(';')
                if len(p) < 16 or p[0] == 'COD_TARIF':
                    continue
                cep_stats['total'] += 1
                ct, reg, cm, am_raw, cep = p[0].strip(), p[1].strip(), p[2].strip(), p[3].strip(), p[4].strip()
                envio = p[15].strip()
                am, _ = clean_ano_modelo(am_raw)
                if not am:
                    am = am_raw

                loc, st = classify_cep_ne(reg, cep)
                if loc is None:
                    cep_stats['cep_invalido_ou_outra_uf'] += 1
                    continue

                exp = parse_float(p[5])
                prem = parse_float(p[6])
                if exp <= 0 or prem <= 0:
                    cep_stats['exp_zero'] += 1
                    continue

                cep_stats[st] += 1
                offset = 0 if loc == 'Capital' else 1

                for d, key in (
                    (k5_map, (ct, reg, cm, am, envio)),
                    (k4_map, (ct, reg, cm, am)),
                    (k3_map, (reg, cm)),
                    (k1_map, reg),
                ):
                    arr = d.get(key)
                    if arr is None:
                        arr = [0.0, 0.0]
                        d[key] = arr
                    arr[offset] += exp

    print('   Estatísticas arq_casco3_comp:', cep_stats)

    print('2. Lendo, saneando e cruzando arq_casco_comp (2019B e 2020A)...')
    casco_stats = {
        'total_bruto': 0,
        'sexo_invalido_0_ou_vazio': 0,
        'pessoa_juridica_J': 0,
        'pf_idade_invalida_0': 0,
        'ano_modelo_invalido': 0,
        'ano_modelo_corrigido': 0,
        'exposicao_ou_premio_zero': 0,
        'is_media_zero': 0,
        'validos_pf': 0,
        'validos_pj': 0,
        'chaves_repetidas_entre_semestres_pf': 0,
        'match_k5': 0,
        'match_k4': 0,
        'match_k3': 0,
        'match_k1': 0,
    }

    perfis_pf = {}
    perfis_pf_cat = {}
    perfis_todos = {}
    seen_pf_keys = set()

    for fn in casco_files:
        with open_text_file(fn, encoding='latin1') as f:
            for line in f:
                p = line.rstrip('\r\n').split(';')
                if len(p) < 22 or p[0] == 'COD_TARIF':
                    continue
                casco_stats['total_bruto'] += 1
                ct = p[0].strip()
                reg = p[1].strip()
                cm = p[2].strip()
                am_raw = p[3].strip()
                sexo = p[4].strip()
                idade = p[5].strip()
                envio = p[21].strip()

                if reg not in ESTADOS_NE:
                    continue

                if sexo not in ('M', 'F', 'J'):
                    casco_stats['sexo_invalido_0_ou_vazio'] += 1
                    continue

                if sexo in ('M', 'F') and idade not in ('1', '2', '3', '4', '5'):
                    casco_stats['pf_idade_invalida_0'] += 1
                    continue

                am, am_st = clean_ano_modelo(am_raw)
                if am is None:
                    casco_stats['ano_modelo_invalido'] += 1
                    continue
                if am_st == 'ano_corrigido_seculo':
                    casco_stats['ano_modelo_corrigido'] += 1

                exp1 = parse_float(p[6])
                prem1 = parse_float(p[7])
                is_med = parse_float(p[10])
                if exp1 <= 0 or prem1 <= 0:
                    casco_stats['exposicao_ou_premio_zero'] += 1
                    continue
                if is_med <= 0:
                    casco_stats['is_media_zero'] += 1
                    continue

                sin1, ind1 = parse_float(p[11]), parse_float(p[12])
                sin2, ind2 = parse_float(p[13]), parse_float(p[14])
                sin3, ind3 = parse_float(p[15]), parse_float(p[16])
                sin4, ind4 = parse_float(p[17]), parse_float(p[18])
                sin9, ind9 = parse_float(p[19]), parse_float(p[20])

                arr = k5_map.get((ct, reg, cm, am, envio))
                if arr is not None:
                    casco_stats['match_k5'] += 1
                else:
                    arr = k4_map.get((ct, reg, cm, am))
                    if arr is not None:
                        casco_stats['match_k4'] += 1
                    else:
                        arr = k3_map.get((reg, cm))
                        if arr is not None:
                            casco_stats['match_k3'] += 1
                        else:
                            arr = k1_map.get(reg)
                            casco_stats['match_k1'] += 1

                tot_exp_k = arr[0] + arr[1]
                w_cap = (arr[0] / tot_exp_k) if tot_exp_k > 0 else 0.5

                if sexo == 'J':
                    casco_stats['pessoa_juridica_J'] += 1
                    casco_stats['validos_pj'] += 1
                else:
                    casco_stats['validos_pf'] += 1
                    pf_key = (ct, reg, cm, am, sexo, idade)
                    if pf_key in seen_pf_keys:
                        casco_stats['chaves_repetidas_entre_semestres_pf'] += 1
                    else:
                        seen_pf_keys.add(pf_key)

                # Alocação proporcional à exposição (preserva exatamente a razão de sinistralidade e frequência de cada grupamento)
                for loc, w in (('Capital', w_cap), ('Interior', 1.0 - w_cap)):
                    if w <= 1e-9:
                        continue
                    e_val = exp1 * w
                    p_val = prem1 * w
                    is_w_val = is_med * e_val
                    s1_v, i1_v = sin1 * w, ind1 * w
                    s2_v, i2_v = sin2 * w, ind2 * w
                    s3_v, i3_v = sin3 * w, ind3 * w
                    s4_v, i4_v = sin4 * w, ind4 * w
                    s9_v, i9_v = sin9 * w, ind9 * w

                    idade_t = '0' if sexo == 'J' else idade
                    kt = (reg, loc, sexo, idade_t)
                    acc_t = perfis_todos.get(kt)
                    if acc_t is None:
                        acc_t = [0.0] * 14
                        perfis_todos[kt] = acc_t
                    acc_t[0] += w
                    acc_t[1] += e_val
                    acc_t[2] += p_val
                    acc_t[3] += is_w_val
                    acc_t[4] += s1_v
                    acc_t[5] += i1_v
                    acc_t[6] += s2_v
                    acc_t[7] += i2_v
                    acc_t[8] += s3_v
                    acc_t[9] += i3_v
                    acc_t[10] += s4_v
                    acc_t[11] += i4_v
                    acc_t[12] += s9_v
                    acc_t[13] += i9_v

                    if sexo in ('M', 'F'):
                        k_pf = (reg, loc, sexo, idade)
                        acc = perfis_pf.get(k_pf)
                        if acc is None:
                            acc = [0.0] * 14
                            perfis_pf[k_pf] = acc
                        acc[0] += w
                        acc[1] += e_val
                        acc[2] += p_val
                        acc[3] += is_w_val
                        acc[4] += s1_v
                        acc[5] += i1_v
                        acc[6] += s2_v
                        acc[7] += i2_v
                        acc[8] += s3_v
                        acc[9] += i3_v
                        acc[10] += s4_v
                        acc[11] += i4_v
                        acc[12] += s9_v
                        acc[13] += i9_v

                        k_pfc = (reg, loc, sexo, idade, ct)
                        accc = perfis_pf_cat.get(k_pfc)
                        if accc is None:
                            accc = [0.0] * 14
                            perfis_pf_cat[k_pfc] = accc
                        accc[0] += w
                        accc[1] += e_val
                        accc[2] += p_val
                        accc[3] += is_w_val
                        accc[4] += s1_v
                        accc[5] += i1_v
                        accc[6] += s2_v
                        accc[7] += i2_v
                        accc[8] += s3_v
                        accc[9] += i3_v
                        accc[10] += s4_v
                        accc[11] += i4_v
                        accc[12] += s9_v
                        accc[13] += i9_v

    print('   Estatísticas arq_casco_comp:', casco_stats)

    def build_rows(perf_dict, include_cat=False):
        rows = []
        for k, acc in perf_dict.items():
            if include_cat:
                reg, loc, sexo, idade, ct = k
            else:
                reg, loc, sexo, idade = k
                ct = None
            uf_sigla, uf_nome, cap_nome = ESTADOS_NE[reg]
            n_reg, exp, prem, is_w, s1, i1, s2, i2, s3, i3, s4, i4, s9, i9 = acc
            is_media = is_w / exp if exp > 0 else 0.0

            # Cobertura CASCO (Roubo/Furto + Colisão Parcial + Perda Total + Incêndio)
            sin_casco = s1 + s2 + s3 + s4
            ind_casco = i1 + i2 + i3 + i4

            # Total incluindo Assistência 24h / Vidros / Outras (SIN9 / INDENIZ9)
            sin_total = sin_casco + s9
            ind_total = ind_casco + i9

            premio_medio = prem / exp if exp > 0 else 0.0
            taxa_premio_is = (premio_medio / is_media * 100.0) if is_media > 0 else 0.0

            # Frequência por 100 veículos-ano expostos (%)
            freq_roubo_pct = (s1 / exp * 100.0) if exp > 0 else 0.0
            freq_colisao_parcial_pct = (s2 / exp * 100.0) if exp > 0 else 0.0
            freq_perda_total_pct = (s3 / exp * 100.0) if exp > 0 else 0.0
            freq_colisao_total_pct = ((s2 + s3) / exp * 100.0) if exp > 0 else 0.0
            freq_casco_pct = (sin_casco / exp * 100.0) if exp > 0 else 0.0
            freq_total_pct = (sin_total / exp * 100.0) if exp > 0 else 0.0

            # Severidade Média (R$)
            sev_casco = (ind_casco / sin_casco) if sin_casco > 0 else 0.0
            sev_total = (ind_total / sin_total) if sin_total > 0 else 0.0

            # Prêmio Puro Casco (Custo médio de sinistro Casco por veículo-ano exposto)
            premio_puro_casco = (ind_casco / exp) if exp > 0 else 0.0

            # Sinistralidade Casco (INDENIZ_CASCO / PREMIO_CASCO) e Sinistralidade c/ Assistência
            sinistralidade_casco_pct = (ind_casco / prem * 100.0) if prem > 0 else 0.0
            sinistralidade_com_assist_pct = (ind_total / prem * 100.0) if prem > 0 else 0.0

            # Resultado Técnico Bruto Casco (Prêmio Casco - Indenizações Casco)
            resultado_casco = prem - ind_casco
            margem_casco_pct = 100.0 - sinistralidade_casco_pct
            lucro_casco_por_exposto = resultado_casco / exp if exp > 0 else 0.0

            resultado_com_assist = prem - ind_total

            # Classificação de Perfil de Risco e Rentabilidade (baseada na Sinistralidade Casco)
            if sinistralidade_casco_pct < 55.0:
                classif = '1. Muito Rentável / Baixo Risco (Preferencial)'
            elif sinistralidade_casco_pct < 65.0:
                classif = '2. Rentável / Risco Controlado'
            elif sinistralidade_casco_pct < 75.0:
                classif = '3. Moderado / Atenção Tarifária'
            else:
                classif = '4. Alto Risco / Baixa Rentabilidade (Restrição/Agravo)'

            row = {
                'cod_regiao_susep': int(reg),
                'uf_sigla': uf_sigla,
                'estado': uf_nome,
                'regiao_tipo': loc,
                'detalhe_regiao': f'Grande {cap_nome} (Capital/RM)' if loc == 'Capital' else f'Interior ({uf_sigla})',
                'sexo_cod': sexo,
                'sexo': SEXO_MAP.get(sexo, sexo),
                'idade_cod': int(idade),
                'faixa_etaria': IDADE_MAP.get(idade, idade),
            }
            if include_cat:
                row['cod_categoria'] = int(ct)
                row['categoria_tarifaria'] = CAT_MAP.get(ct, f'Código {ct}')

            row.update({
                'exposicao_veiculos_ano': round(exp, 2),
                'is_media_rs': round(is_media, 2),
                'premio_casco_total_rs': round(prem, 2),
                'premio_medio_exposto_rs': round(premio_medio, 2),
                'taxa_premio_sobre_is_pct': round(taxa_premio_is, 2),
                'sinistros_roubo_furto': round(s1, 1),
                'indeniz_roubo_furto_rs': round(i1, 2),
                'sinistros_colisao_parcial': round(s2, 1),
                'indeniz_colisao_parcial_rs': round(i2, 2),
                'sinistros_perda_total': round(s3, 1),
                'indeniz_perda_total_rs': round(i3, 2),
                'sinistros_incendio': round(s4, 1),
                'indeniz_incendio_rs': round(i4, 2),
                'sinistros_casco_total': round(sin_casco, 1),
                'indeniz_casco_total_rs': round(ind_casco, 2),
                'sinistros_outras_assist': round(s9, 1),
                'indeniz_outras_assist_rs': round(i9, 2),
                'freq_roubo_furto_pct': round(freq_roubo_pct, 2),
                'freq_colisao_parcial_pct': round(freq_colisao_parcial_pct, 2),
                'freq_perda_total_pct': round(freq_perda_total_pct, 2),
                'freq_colisao_total_pct': round(freq_colisao_total_pct, 2),
                'freq_sinistro_casco_pct': round(freq_casco_pct, 2),
                'freq_sinistro_com_assist_pct': round(freq_total_pct, 2),
                'severidade_media_casco_rs': round(sev_casco, 2),
                'premio_puro_casco_exposto_rs': round(premio_puro_casco, 2),
                'sinistralidade_casco_pct': round(sinistralidade_casco_pct, 2),
                'margem_tecnica_casco_pct': round(margem_casco_pct, 2),
                'resultado_tecnico_casco_rs': round(resultado_casco, 2),
                'resultado_casco_por_exposto_rs': round(lucro_casco_por_exposto, 2),
                'sinistralidade_com_assist_pct': round(sinistralidade_com_assist_pct, 2),
                'resultado_com_assist_rs': round(resultado_com_assist, 2),
                'classificacao_perfil': classif,
            })
            rows.append(row)
        return rows

    rows_pf = build_rows(perfis_pf, include_cat=False)
    rows_pf_sorted_rent = sorted(rows_pf, key=lambda r: r['sinistralidade_casco_pct'])
    for i, r in enumerate(rows_pf_sorted_rent, 1):
        r['ranking_rentabilidade_casco'] = i

    rows_pf_sorted_risk = sorted(rows_pf, key=lambda r: -r['freq_sinistro_casco_pct'])
    for i, r in enumerate(rows_pf_sorted_risk, 1):
        r['ranking_maior_risco_freq'] = i

    rows_pf.sort(key=lambda r: (r['uf_sigla'], r['regiao_tipo'], r['sexo_cod'], r['idade_cod']))

    rows_pf_cat = build_rows(perfis_pf_cat, include_cat=True)
    rows_pf_cat.sort(key=lambda r: (r['uf_sigla'], r['regiao_tipo'], r['sexo_cod'], r['idade_cod'], r['cod_categoria']))

    rows_todos = build_rows(perfis_todos, include_cat=False)
    rows_todos.sort(key=lambda r: (r['uf_sigla'], r['regiao_tipo'], r['sexo_cod'], r['idade_cod']))

    # Resumo por Estado x Capital/Interior (18 linhas)
    uf_loc_dict = {}
    for k, acc in perfis_pf.items():
        reg, loc, _, _ = k
        uk = (reg, loc)
        uacc = uf_loc_dict.get(uk)
        if uacc is None:
            uacc = [0.0] * 14
            uf_loc_dict[uk] = uacc
        for idx in range(14):
            uacc[idx] += acc[idx]

    rows_uf_loc = []
    for (reg, loc), acc in sorted(uf_loc_dict.items(), key=lambda x: (ESTADOS_NE[x[0][0]][0], x[0][1])):
        uf_sigla, uf_nome, cap_nome = ESTADOS_NE[reg]
        _, exp, prem, is_w, s1, i1, s2, i2, s3, i3, s4, i4, s9, i9 = acc
        sin_casco = s1 + s2 + s3 + s4
        ind_casco = i1 + i2 + i3 + i4
        sinist_casco = (ind_casco / prem * 100.0) if prem > 0 else 0.0
        sinist_tot = ((ind_casco + i9) / prem * 100.0) if prem > 0 else 0.0
        rows_uf_loc.append({
            'uf_sigla': uf_sigla,
            'estado': uf_nome,
            'regiao_tipo': loc,
            'detalhe_regiao': f'Grande {cap_nome} (Capital/RM)' if loc == 'Capital' else f'Interior ({uf_sigla})',
            'exposicao_veiculos_ano': round(exp, 2),
            'is_media_rs': round(is_w / exp, 2) if exp > 0 else 0.0,
            'premio_casco_total_rs': round(prem, 2),
            'premio_medio_exposto_rs': round(prem / exp, 2) if exp > 0 else 0.0,
            'sinistros_roubo_furto': round(s1, 1),
            'sinistros_colisao_total': round(s2 + s3, 1),
            'sinistros_casco_total': round(sin_casco, 1),
            'indeniz_casco_total_rs': round(ind_casco, 2),
            'freq_roubo_furto_pct': round(s1 / exp * 100.0, 2) if exp > 0 else 0.0,
            'freq_colisao_total_pct': round((s2 + s3) / exp * 100.0, 2) if exp > 0 else 0.0,
            'freq_sinistro_casco_pct': round(sin_casco / exp * 100.0, 2) if exp > 0 else 0.0,
            'severidade_media_casco_rs': round(ind_casco / sin_casco, 2) if sin_casco > 0 else 0.0,
            'sinistralidade_casco_pct': round(sinist_casco, 2),
            'margem_tecnica_casco_pct': round(100.0 - sinist_casco, 2),
            'resultado_tecnico_casco_rs': round(prem - ind_casco, 2),
            'resultado_casco_por_exposto_rs': round((prem - ind_casco) / exp, 2) if exp > 0 else 0.0,
            'sinistralidade_com_assist_pct': round(sinist_tot, 2),
        })

    # Resumo Demográfico Geral Nordeste (Capital/Interior x Sexo x Faixa Etária = 20 linhas)
    demo_dict = {}
    for k, acc in perfis_pf.items():
        _, loc, sexo, idade = k
        dk = (loc, sexo, idade)
        dacc = demo_dict.get(dk)
        if dacc is None:
            dacc = [0.0] * 14
            demo_dict[dk] = dacc
        for idx in range(14):
            dacc[idx] += acc[idx]

    rows_demo = []
    for (loc, sexo, idade), acc in sorted(demo_dict.items()):
        _, exp, prem, is_w, s1, i1, s2, i2, s3, i3, s4, i4, s9, i9 = acc
        sin_casco = s1 + s2 + s3 + s4
        ind_casco = i1 + i2 + i3 + i4
        sinist_casco = (ind_casco / prem * 100.0) if prem > 0 else 0.0
        sinist_tot = ((ind_casco + i9) / prem * 100.0) if prem > 0 else 0.0
        rows_demo.append({
            'regiao_tipo': loc,
            'sexo': SEXO_MAP[sexo],
            'faixa_etaria': IDADE_MAP[idade],
            'exposicao_veiculos_ano': round(exp, 2),
            'is_media_rs': round(is_w / exp, 2) if exp > 0 else 0.0,
            'premio_casco_total_rs': round(prem, 2),
            'premio_medio_exposto_rs': round(prem / exp, 2) if exp > 0 else 0.0,
            'freq_roubo_furto_pct': round(s1 / exp * 100.0, 2) if exp > 0 else 0.0,
            'freq_colisao_total_pct': round((s2 + s3) / exp * 100.0, 2) if exp > 0 else 0.0,
            'freq_sinistro_casco_pct': round(sin_casco / exp * 100.0, 2) if exp > 0 else 0.0,
            'severidade_media_casco_rs': round(ind_casco / sin_casco, 2) if sin_casco > 0 else 0.0,
            'sinistralidade_casco_pct': round(sinist_casco, 2),
            'margem_tecnica_casco_pct': round(100.0 - sinist_casco, 2),
            'resultado_tecnico_casco_rs': round(prem - ind_casco, 2),
            'resultado_casco_por_exposto_rs': round((prem - ind_casco) / exp, 2) if exp > 0 else 0.0,
            'sinistralidade_com_assist_pct': round(sinist_tot, 2),
        })

    def build_reduzlab_rows(cat_rows):
        """
        Gera a base puramente numérica para ReduzLab / LDA / ML a partir de rows_pf_cat,
        usando One-Hot Encoding desacoplado para diferenciar Estado (uf_<UF>) e Detalhe
        da Região (detalhe_<UF>_Capital), evitando ordem artificial e multicolinearidade
        entre estado_susep_cod, regiao_capital_cod e detalhe_regiao_cod.
        """
        metric_cols = [
            'exposicao_veiculos_ano',
            'is_media_rs',
            'premio_casco_total_rs',
            'premio_medio_exposto_rs',
            'taxa_premio_sobre_is_pct',
            'sinistros_roubo_furto',
            'indeniz_roubo_furto_rs',
            'sinistros_colisao_parcial',
            'indeniz_colisao_parcial_rs',
            'sinistros_perda_total',
            'indeniz_perda_total_rs',
            'sinistros_incendio',
            'indeniz_incendio_rs',
            'sinistros_casco_total',
            'indeniz_casco_total_rs',
            'sinistros_outras_assist',
            'indeniz_outras_assist_rs',
            'freq_roubo_furto_pct',
            'freq_colisao_parcial_pct',
            'freq_perda_total_pct',
            'freq_colisao_total_pct',
            'freq_sinistro_casco_pct',
            'freq_sinistro_com_assist_pct',
            'severidade_media_casco_rs',
            'premio_puro_casco_exposto_rs',
            'sinistralidade_casco_pct',
            'margem_tecnica_casco_pct',
            'resultado_tecnico_casco_rs',
            'resultado_casco_por_exposto_rs',
            'sinistralidade_com_assist_pct',
            'resultado_com_assist_rs',
        ]
        num_rows = []
        for r in cat_rows:
            uf_atual = r['uf_sigla']
            is_capital = r['regiao_tipo'] == 'Capital'
            num_row = {}
            for uf in UFS_NE_ORDENADAS:
                num_row[f'uf_{uf}'] = 1 if uf_atual == uf else 0
            for uf in UFS_NE_ORDENADAS:
                num_row[f'detalhe_{uf}_Capital'] = 1 if (uf_atual == uf and is_capital) else 0
            num_row['sexo_cod'] = 1 if r['sexo_cod'] == 'M' else 0
            num_row['faixa_etaria_cod'] = r['idade_cod']
            num_row['categoria_tarifaria_cod'] = r['cod_categoria']
            for col in metric_cols:
                num_row[col] = r[col]
            num_row['classificacao_perfil_cod'] = int(r['classificacao_perfil'].split('.', 1)[0])
            num_rows.append(num_row)
        return num_rows

    rows_reduzlab = build_reduzlab_rows(rows_pf_cat)

    def write_csv(filename, data_rows, delimiter=';', encoding='utf-8-sig'):
        if not data_rows:
            return
        fieldnames = list(data_rows[0].keys())
        with open(filename, 'w', encoding=encoding, newline='') as f:
            w = csv.DictWriter(f, fieldnames=fieldnames, delimiter=delimiter)
            w.writeheader()
            for r in data_rows:
                w.writerow(r)
        print(f'   Arquivo CSV gerado: {filename} ({len(data_rows)} linhas)')

    write_csv(output_dir / 'Nordeste_Perfilamento_Rentabilidade_Sinistros.csv', rows_pf)
    write_csv(output_dir / 'Nordeste_Base_Unificada_Detalhada_Categoria.csv', rows_pf_cat)
    write_csv(output_dir / 'Nordeste_Resumo_Estado_Capital_Interior.csv', rows_uf_loc)
    write_csv(
        output_dir / 'Nordeste_Base_Unificada_Numerica_ReduzLab.csv',
        rows_reduzlab,
        delimiter=',',
        encoding='utf-8',
    )

    xlsx_name = output_dir / 'Planilha_Unificada_Nordeste_Perfis_Rentabilidade_Sinistros.xlsx'
    auditoria_rows = [
        {'etapa_saneamento': 'Total bruto arq_casco_comp no Nordeste (2019B + 2020A)', 'quantidade_registros': casco_stats['total_bruto'], 'acao_aplicada': 'Filtro inicial das Regiões SUSEP 21 a 29 (BA, SE, PE, PB, RN, AL, CE, PI, MA)'},
        {'etapa_saneamento': 'Exclusão de colunas inativas (EXPOSICAO2 e PREMIO2)', 'quantidade_registros': casco_stats['total_bruto'], 'acao_aplicada': 'Colunas legadas removidas por estarem 100% zeradas/descontinuadas'},
        {'etapa_saneamento': 'Registros com Sexo inválido ("0" Sem Informação ou vazio)', 'quantidade_registros': casco_stats['sexo_invalido_0_ou_vazio'], 'acao_aplicada': 'Removidos no saneamento demográfico'},
        {'etapa_saneamento': 'Registros Pessoa Física (M/F) com Idade "0" (Não informada)', 'quantidade_registros': casco_stats['pf_idade_invalida_0'], 'acao_aplicada': 'Removidos para garantir integridade do perfil etário'},
        {'etapa_saneamento': 'Registros com Ano do Modelo inválido ("0000" ou < 1960)', 'quantidade_registros': casco_stats['ano_modelo_invalido'], 'acao_aplicada': 'Removidos por inconsistência cadastral'},
        {'etapa_saneamento': 'Registros com Ano do Modelo corrigido (2094..2099 -> 1994..1999)', 'quantidade_registros': casco_stats['ano_modelo_corrigido'], 'acao_aplicada': 'Corrigidos e mantidos na base'},
        {'etapa_saneamento': 'Registros com Exposição <= 0, Prêmio <= 0 ou IS Média <= 0', 'quantidade_registros': casco_stats['exposicao_ou_premio_zero'] + casco_stats['is_media_zero'], 'acao_aplicada': 'Removidos (evita divisão por zero e sinistros órfãos sem exposição ativa)'},
        {'etapa_saneamento': 'Registros de Pessoa Jurídica (Sexo = "J")', 'quantidade_registros': casco_stats['validos_pj'], 'acao_aplicada': 'Separados na aba "Perfis_Incluindo_PJ" para não distorcer Sexo/Idade de Pessoa Física'},
        {'etapa_saneamento': 'Registros válidos de Pessoa Física (M/F, Idades 1 a 5)', 'quantidade_registros': casco_stats['validos_pf'], 'acao_aplicada': 'Consolidados e cruzados com arq_casco3_comp (Capital vs. Interior)'},
        {'etapa_saneamento': 'Chaves de perfil repetidas entre os semestres 2019B e 2020A', 'quantidade_registros': casco_stats['chaves_repetidas_entre_semestres_pf'], 'acao_aplicada': 'Unificadas somando exposição/prêmios/sinistros e ponderando IS Média'},
        {'etapa_saneamento': 'Total bruto arq_casco3_comp (CEP) no Nordeste (2019B + 2020A)', 'quantidade_registros': cep_stats['total'], 'acao_aplicada': 'Base geográfica para classificação Capital/RM vs. Interior'},
        {'etapa_saneamento': 'CEPs com deslocamento à direita em 2019B (ex: 04001 -> 40010)', 'quantidade_registros': cep_stats['cep_recuperado'], 'acao_aplicada': 'Recuperados automaticamente validando prefixo postal da UF'},
        {'etapa_saneamento': 'CEPs inválidos (00000) ou incompatíveis com a UF do Nordeste', 'quantidade_registros': cep_stats['cep_invalido_ou_outra_uf'], 'acao_aplicada': 'Expurgados antes do cálculo dos pesos Capital vs. Interior'},
    ]

    write_xlsx(
        xlsx_name,
        [
            ('Perfis_UF_CapInt_Sexo_Idade', rows_pf),
            ('Ranking_Mais_Rentaveis', rows_pf_sorted_rent),
            ('Ranking_Maior_Risco_Sinistro', rows_pf_sorted_risk),
            ('Resumo_UF_Capital_Interior', rows_uf_loc),
            ('Resumo_Demografico_NE', rows_demo),
            ('Base_Detalhada_Com_Categoria', rows_pf_cat),
            ('Perfis_Incluindo_PJ', rows_todos),
            ('Auditoria_Limpeza_Dados', auditoria_rows),
        ],
    )
    print(f'   Planilha Excel gerada: {xlsx_name}')

    print('\n=== TOP 10 PERFIS MAIS RENTÁVEIS (MENOR SINISTRALIDADE CASCO, EXP >= 1000) ===')
    top_rent = [r for r in rows_pf_sorted_rent if r['exposicao_veiculos_ano'] >= 1000][:10]
    for r in top_rent:
        print(f"  {r['uf_sigla']} | {r['regiao_tipo']:8s} | {r['sexo']:9s} | {r['faixa_etaria']:16s} | Exp: {r['exposicao_veiculos_ano']:9.1f} | Sinist. Casco: {r['sinistralidade_casco_pct']:5.2f}% | Freq Casco: {r['freq_sinistro_casco_pct']:5.2f}% | Margem: {r['margem_tecnica_casco_pct']:5.2f}% | Res. Casco: R$ {r['resultado_tecnico_casco_rs']:12,.2f}")

    print('\n=== TOP 10 PERFIS COM MAIOR TENDÊNCIA A SINISTROS (MAIOR FREQUÊNCIA CASCO, EXP >= 500) ===')
    top_risk = [r for r in rows_pf_sorted_risk if r['exposicao_veiculos_ano'] >= 500][:10]
    for r in top_risk:
        print(f"  {r['uf_sigla']} | {r['regiao_tipo']:8s} | {r['sexo']:9s} | {r['faixa_etaria']:16s} | Exp: {r['exposicao_veiculos_ano']:9.1f} | Freq Casco: {r['freq_sinistro_casco_pct']:5.2f}% (Col: {r['freq_colisao_total_pct']:4.2f}%, Roubo: {r['freq_roubo_furto_pct']:4.2f}%) | Sinist. Casco: {r['sinistralidade_casco_pct']:5.2f}%")

    print('\n=== TOP 10 PERFIS COM PIOR SINISTRALIDADE CASCO (MAIOR LOSS RATIO, EXP >= 1000) ===')
    worst_lr = sorted([r for r in rows_pf if r['exposicao_veiculos_ano'] >= 1000], key=lambda x: -x['sinistralidade_casco_pct'])[:10]
    for r in worst_lr:
        print(f"  {r['uf_sigla']} | {r['regiao_tipo']:8s} | {r['sexo']:9s} | {r['faixa_etaria']:16s} | Exp: {r['exposicao_veiculos_ano']:9.1f} | Sinist. Casco: {r['sinistralidade_casco_pct']:5.2f}% | Freq Casco: {r['freq_sinistro_casco_pct']:5.2f}% | Sev Casco: R$ {r['severidade_media_casco_rs']:9,.2f}")


def col_letter(idx):
    res = ''
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def write_xlsx(filename, sheets):
    with zipfile.ZipFile(filename, 'w', zipfile.ZIP_DEFLATED) as zf:
        ct_parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for i in range(1, len(sheets) + 1):
            ct_parts.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        ct_parts.append('</Types>')
        zf.writestr('[Content_Types].xml', ''.join(ct_parts))

        zf.writestr(
            '_rels/.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>',
        )

        wb_parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            '<sheets>',
        ]
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        ]
        for i, (sname, _) in enumerate(sheets, 1):
            safe_name = escape(sname[:31])
            wb_parts.append(f'<sheet name="{safe_name}" sheetId="{i}" r:id="rId{i}"/>')
            wb_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
        wb_parts.append('</sheets></workbook>')
        wb_rels.append('</Relationships>')
        zf.writestr('xl/workbook.xml', ''.join(wb_parts))
        zf.writestr('xl/_rels/workbook.xml.rels', ''.join(wb_rels))

        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2">'
            '<font><sz val="10"/><name val="Calibri"/></font>'
            '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            '</fonts>'
            '<fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>'
            '</fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
            '</cellXfs>'
            '</styleSheet>'
        )
        zf.writestr('xl/styles.xml', styles_xml)

        for i, (_, rows) in enumerate(sheets, 1):
            ws = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
                '<sheetData>',
            ]
            if rows:
                headers = list(rows[0].keys())
                ws.append('<row r="1">')
                for c_idx, h in enumerate(headers):
                    ref = f'{col_letter(c_idx)}1'
                    ws.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t>{escape(str(h))}</t></is></c>')
                ws.append('</row>')

                for r_idx, row in enumerate(rows, 2):
                    ws.append(f'<row r="{r_idx}">')
                    for c_idx, h in enumerate(headers):
                        ref = f'{col_letter(c_idx)}{r_idx}'
                        val = row.get(h, '')
                        if isinstance(val, (int, float)) and not isinstance(val, bool):
                            ws.append(f'<c r="{ref}"><v>{val}</v></c>')
                        else:
                            ws.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
                    ws.append('</row>')
            ws.append('</sheetData></worksheet>')
            zf.writestr(f'xl/worksheets/sheet{i}.xml', ''.join(ws))


if __name__ == '__main__':
    main()
