#!/usr/bin/env python3
"""Indicadores financeiros FPA: relatório financeiro (OngSys) -> planilha resumida + slides.

Arquivos (todos .xls/.xlsx, como saem do OngSys ou das planilhas da FPA):
  - Relatório(s) financeiro(s) do OngSys (obrigatório). Pode enviar vários meses de uma vez,
    ou um relatório de um período longo: o app separa por mês. Pode ser o arquivo original ou
    a versão editada pela Nubia (sem mudar o layout).
  - Mapeamento de rubricas (obrigatório): uma ou mais planilhas no formato das "Estruturas"
    (Projeto, Rubrica, descrição, Grupo). Com a coluna Projeto, cada projeto usa a sua.
  - Orçamento POT (opcional): projetado do mês, projetado x realizado acumulado, acompanhamento
    mensal e insumos. Pode ter colunas "Realizado out/26" com o realizado de meses anteriores.
  - Movimentação detalhada (opcional): FPA próprio, Quebrada Digital e, se o relatório financeiro
    não trouxer o projeto, a Emenda parlamentar.
  - Orçamento Emenda (opcional): previsto x realizado da Emenda.
  - Planilha resumida de um mês anterior (opcional): continua as séries e os acumulados.

Como rodar:
  Interface web:    streamlit run app_indicadores.py
  Linha de comando: python app_indicadores.py relatorio1.xls [relatorio2.xls ...] --mapa estrutura.xlsx
                    opções (podem se repetir): --mapa  --mapa-orc  --mov  --orcamento  --orc-emenda  --hist
                    --slides capa,pot_mes,...  escolhe os slides do deck (chaves em SLIDES)
"""
import io
import os
import re
import sys
import unicodedata
from datetime import datetime

import numpy as np
import pandas as pd
import xlrd

# ----------------------------------------------------------------------------
# Tabelas de apoio
# ----------------------------------------------------------------------------
AREAS = ["Pessoal", "Materiais", "Administrativas", "Serviços", "Instalações", "Patrimônio"]

# Nomes de grupo das planilhas de mapeamento -> nomes usados nas 6 áreas e nos slides.
# Qualquer outro grupo (ex.: "-", "Pagto provisão") fica fora das 6 áreas.
GRUPO_ALIAS = {
    "pessoal": "Pessoal",
    "material": "Materiais",
    "materiais": "Materiais",
    "administrativo": "Administrativas",
    "administrativas": "Administrativas",
    "servico": "Serviços",
    "servicos": "Serviços",
    "instalacao": "Instalações",
    "instalacoes": "Instalações",
    "patrimonio": "Patrimônio",
    "pagto provisao": "Pagto provisão",
    "pagamento de provisao": "Pagto provisão",
}
FORA = "Não mapeada"

# O grupo de cada rubrica vem da planilha de mapeamento: é ela que decide o que entra
# em cada área (inclusive provisões). Regras fixas do app:
#   - o custo por CF não usa provisões (rubricas 3.x);
#   - rescisões = rubricas com "rescisão" no nome, sem provisões;
#   - as rubricas de PAGTO_PROVISAO ficam sempre no grupo "Pagto provisão" (ver abaixo).
PROV = "Pagto provisão"

# Férias, 13º, rescisões e processos trabalhistas do POT são pagos na conta corrente com dinheiro
# que sai da conta de provisão (poupança). Por isso não entram no anexo da conta corrente nem no
# acompanhamento mensal: ficam fora das 6 áreas, qualquer que seja o grupo na planilha de
# mapeamento (a Estrutura do orçamento põe essas rubricas em Pessoal), e têm slide próprio.
# Continuam no custo por CF. Rubrica -> categoria no slide da conta de provisão.
PAGTO_PROVISAO = {
    "2.1.01.01.020": "Férias", "2.1.01.01.021": "Férias", "2.1.01.01.028": "Férias",
    "2.1.01.01.022": "13º salário", "2.1.01.01.023": "13º salário", "2.1.01.01.029": "13º salário",
    "2.1.01.01.024": "Rescisões", "2.1.01.01.025": "Rescisões", "2.1.01.01.026": "Rescisões",
    "2.1.01.01.027": "Rescisões", "2.1.01.01.030": "Rescisões",
    "2.1.01.01.032": "Processos trabalhistas", "2.1.01.01.035": "Processos trabalhistas",
    "2.1.01.01.031": "Outros",
}
CATEGORIAS_PROVISAO = ["Rescisões", "Férias", "13º salário", "Processos trabalhistas"]

# rubricas de insumos por curso (ordem do slide)
CURSOS = {
    "2.1.01.04.013": "Gastronomia",
    "2.1.01.04.014": "Manut. e reparo",
    "2.1.01.04.015": "Economia criativa",
    "2.1.01.04.016": "Jardinagem",
    "2.1.01.04.017": "Hig. e limpeza",
    "2.1.01.04.023": "Cabeleireiro",
    "2.1.01.04.018": "Corte e costura",
    "2.1.01.04.019": "Lavanderia",
}
# o comparativo de insumos projetado x realizado também mostra o EPI
INSUMOS = {**CURSOS, "2.1.01.04.011": "EPI"}

# número do CF no OngSys -> nome no slide
CF_NOMES = {
    "3": "Bom Retiro I", "8": "Bom Retiro II", "4": "Brasilândia", "2": "Campo Belo",
    "6": "Ermelino", "7": "Glicério", "5": "Heliópolis", "9": "Penha", "11": "Sede",
    "1": "Geral", "10": "Geraldo Spínola",
}
ORDEM_CF = ["Bom Retiro I", "Bom Retiro II", "Brasilândia", "Campo Belo", "Ermelino",
            "Glicério", "Heliópolis", "Penha", "Sede"]

FONTES_FPA = {
    "1.1.01.01.002": "Doações PF",
    "1.1.01.01.007": "Arrecadação Captador",
    "1.1.01.01.009": "NFP",
    "1.1.01.01.010": "Vitrine Social",
    "1.1.01.03.001": "Aluguéis",
}
COD_RENDIMENTO = "1.1.01.02.001"

QD_CATEGORIAS = {"Pessoal": "RH", "Pagto provisão": "RH", "Administrativas": "Administrativo",
                 "Serviços": "Serviços", "Materiais": "Materiais"}

MESES_ABR = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
MESES_EXT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
             "Setembro", "Outubro", "Novembro", "Dezembro"]
MES_NUM = {m.lower(): i + 1 for i, m in enumerate(MESES_ABR)}

# nome interno -> nome da coluna no relatório financeiro do OngSys
COLUNAS_FIN = {
    "lanc": "LANÇAMENTO", "tipo": "TIPO", "ident": "IDENTIFICAÇÃO", "data": "DATA PGTO",
    "cod": "NUM. RUBRICA DE RECEITAS E DESPESAS", "rubrica": "RUBRICA DE RECEITAS E DESPESAS",
    "projeto": "PROJETO", "cf": "Centro de Formação", "curso": "Processo Formativo",
    "valor": "VALOR",
}
OPCIONAIS_FIN = {"num_projeto": "NUM. PROJETO"}
# nome interno -> nome da coluna na movimentação detalhada do OngSys
COLUNAS_MOV = {
    "lanc": "LANÇAMENTO", "tipo": "TIPO", "ident": "IDENTIFICAÇÃO", "data": "DATA PGTO",
    "rub": "Rubrica de Receitas e Despesas", "projeto": "Projeto",
    "cf": "Centro de Formação", "bruto": "VALOR BRUTO", "liq": "VALOR LÍQUIDO",
}

# código (id) de rubrica: ex. "2.1.01.01.001" (13 caracteres)
COD_RUBRICA_RE = re.compile(r"^\d\.\d{1,2}\.\d{2}\.\d{2}\.\d{3}")

# nomes antigos de indicadores no histórico (planilhas geradas por versões anteriores)
HIST_ALIAS = {"Rescisões (POT II)": "POT II - rescisões",
              "Receita FPA próprio": "FPA próprio - receita",
              "Despesa FPA próprio": "FPA próprio - despesa"}


# ----------------------------------------------------------------------------
# Leitura
# ----------------------------------------------------------------------------
def _norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def _num(v):
    x = pd.to_numeric(v, errors="coerce")
    return 0.0 if pd.isna(x) else float(x)


def _to_dt(v, datemode):
    if isinstance(v, datetime):
        return pd.Timestamp(v)
    if isinstance(v, (int, float)) and v > 1:
        return pd.Timestamp(xlrd.xldate_as_datetime(v, datemode))
    s = str(v).strip()
    return pd.to_datetime(s, dayfirst=True, errors="coerce") if s else pd.NaT


def _cod(valor) -> str:
    """Id da rubrica (13 primeiros caracteres). Devolve '' se não for um código válido."""
    s = str(valor).strip()
    if COD_RUBRICA_RE.match(s[:13]):
        return s[:13]
    primeiro = s.split(" - ", 1)[0].strip()
    return primeiro if COD_RUBRICA_RE.match(primeiro) else ""


def _proj(valor) -> str:
    """Número do projeto: '1.2.06 - POT2 - PMPS' -> '1.2.06'."""
    s = str(valor).strip()
    return "" if s.lower() in ("", "nan", "none") else s.split(" - ", 1)[0].strip()


def _rotulo(mes_key: str) -> str:
    """'2026-09' -> 'Set/26'."""
    return f"{MESES_ABR[int(mes_key[5:7]) - 1]}/{mes_key[2:4]}"


def _arquivo_invalido(nome):
    return ValueError(f"Não consegui abrir {nome}: o arquivo está vazio, corrompido ou não é uma planilha "
                      "Excel (.xls ou .xlsx). Confira se ele abre no Excel e envie de novo.")


def _ler_linhas(conteudo: bytes, nome_arquivo: str):
    """Linhas da primeira aba do .xls/.xlsx e o datemode (para datas em número do Excel)."""
    if not conteudo:
        raise _arquivo_invalido(nome_arquivo)
    try:
        if nome_arquivo.lower().endswith(".xls"):
            # o .xls do OngSys vem "corrompido" para o xlrd: abre no modo tolerante
            wb = xlrd.open_workbook(file_contents=conteudo, ignore_workbook_corruption=True)
            sh = wb.sheet_by_index(0)
            return [sh.row_values(i) for i in range(sh.nrows)], wb.datemode
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
        return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)], 0
    except Exception as e:
        raise _arquivo_invalido(nome_arquivo) from e


def _tabela(linhas, colunas: dict, descricao: str, opcionais=None) -> pd.DataFrame:
    """Acha a linha de cabeçalho (entre as 15 primeiras), confere se todas as colunas
    existem e devolve um DataFrame com os nomes internos."""
    opcionais = opcionais or {}
    alvo = {_norm(n) for n in colunas.values()}
    ini = next((i for i, l in enumerate(linhas[:15])
                if alvo <= {_norm(c) for c in l if c is not None}), None)
    if ini is None:
        achadas = {_norm(c) for l in linhas[:15] for c in l if c is not None}
        faltando = [n for n in colunas.values() if _norm(n) not in achadas]
        raise ValueError(f"Não encontrei estas colunas no {descricao}: {', '.join(faltando)}. "
                         "Confira se o arquivo é o certo e se o cabeçalho não foi alterado.")
    cab = [_norm(c) if c is not None else "" for c in linhas[ini]]
    idx = {k: cab.index(_norm(n)) for k, n in colunas.items()}
    idx.update({k: cab.index(_norm(n)) for k, n in opcionais.items() if _norm(n) in cab})
    dados = linhas[ini + 1:]
    df = pd.DataFrame({k: [l[i] if i < len(l) else None for l in dados] for k, i in idx.items()})
    for k in opcionais:
        if k not in df:
            df[k] = ""
    df = df.astype(object).where(df.notna(), "")
    # tira linhas vazias e a linha de total (vêm sem número de lançamento)
    return df[df["lanc"].astype(str).str.strip() != ""].copy()


def _atribuir_mes(df: pd.DataFrame, nome: str) -> pd.DataFrame:
    """Coluna 'mes' (texto AAAA-MM). Se quase todo o arquivo (90%) é de um mês, como num
    relatório filtrado por mês, o arquivo inteiro vai para esse mês. Se não (relatório de um
    período longo), cada linha vai para o mês da data de pagamento."""
    per = df["data"].dt.to_period("M")
    moda = per.mode()
    if not len(moda):
        raise ValueError(f"Não encontrei datas de pagamento em {nome}.")
    moda = moda.iloc[0]
    if (per == moda).mean() >= 0.9:
        df["mes"] = str(moda)
    else:
        df["mes"] = per.astype(str).where(per.notna(), str(moda))
    df["arquivo"] = nome
    return df


def _juntar(partes, descricao):
    """Junta vários arquivos e impede que dois arquivos (ou o mesmo arquivo enviado duas vezes)
    tragam o mesmo mês, o que contaria em dobro. Dentro de um arquivo, cada mês aparece uma vez;
    o mesmo lançamento pode aparecer em meses diferentes (parcelas)."""
    vistos = {}
    for p in partes:
        nome = p["arquivo"].iloc[0]
        for m in p["mes"].unique():
            if m in vistos:
                if vistos[m] == nome:
                    raise ValueError(f"O arquivo {nome} foi enviado duas vezes ({descricao}). "
                                     "Tire uma das cópias.")
                raise ValueError(f"Dois arquivos de {descricao} trazem {_rotulo(m)}: {vistos[m]} e {nome}. "
                                 "Envie cada mês uma vez só.")
            vistos[m] = nome
    return pd.concat(partes, ignore_index=True)


def _aplicar_mapa(proj: pd.Series, cod: pd.Series, mapa: dict) -> pd.Series:
    """Grupo de cada linha. Se o projeto da linha tem planilha de mapeamento própria, usa só
    ela; se não, usa o grupo da rubrica nas planilhas enviadas."""
    com_mapa = {p for p, _ in mapa if p}
    geral = {}
    for (p, c), g in mapa.items():
        if p == "" or c not in geral:
            geral[c] = g
    return pd.Series([mapa.get((p, c), FORA) if p in com_mapa else geral.get(c, FORA)
                      for p, c in zip(proj, cod)], index=cod.index)


def ler_mapa_rubricas(conteudo: bytes, nome: str) -> dict:
    """Lê uma planilha de mapeamento (formato das Estruturas) e devolve {(projeto, rubrica): grupo}.

    Usa as colunas Rubrica e Grupo, e Projeto se existir (descrição é ignorada). Linhas sem
    código de rubrica válido (ex.: títulos de seção) ou sem grupo são ignoradas.
    """
    def texto(v):
        if v is None or (isinstance(v, str) and not v.strip()):
            return None
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v)

    def abrir(header):
        if nome.lower().endswith((".xls", ".xlsx")):
            linhas = [[texto(c) for c in l] for l in _ler_linhas(conteudo, nome)[0]]
            larg = max((len(l) for l in linhas), default=0)
            linhas = [l + [None] * (larg - len(l)) for l in linhas]
            if header is None:
                return pd.DataFrame(linhas)
            cab = [c if c is not None else f"col{i}" for i, c in enumerate(linhas[0])] if linhas else []
            return pd.DataFrame(linhas[1:], columns=cab)
        try:
            return pd.read_csv(io.BytesIO(conteudo), sep=None, engine="python", dtype=str, header=header)
        except Exception as e:
            raise ValueError(f"Não consegui ler {nome}: envie a planilha de mapeamento em .xlsx, .xls ou "
                             ".csv.") from e

    d = abrir(0)
    norm_cols = {_norm(c): c for c in d.columns}
    col_rub = next((norm_cols[k] for k in norm_cols
                    if k in ("rubrica", "codigo", "conta", "num. rubrica de receitas e despesas")), None)
    col_grp = next((norm_cols[k] for k in norm_cols if k in ("grupo", "area", "grupo da despesa")), None)
    col_proj = next((norm_cols[k] for k in norm_cols if k in ("projeto", "num. projeto")), None)
    if col_rub is None or col_grp is None:
        # planilha sem cabeçalho (ex.: Estrutura FPA): descobre as colunas pelo conteúdo
        d = abrir(None).dropna(how="all")
        taxa = {c: d[c].dropna().map(lambda v: bool(_cod(v))).mean() if d[c].notna().any() else 0
                for c in d.columns}
        col_rub = max(taxa, key=taxa.get)
        if taxa[col_rub] < 0.5:
            raise ValueError(f"A planilha de mapeamento {nome} precisa ter as colunas: Rubrica e Grupo.")
        depois = [c for c in d.columns if c > col_rub and d[c].notna().any()]
        if not depois:
            raise ValueError(f"Não encontrei a coluna Grupo na planilha de mapeamento {nome}.")
        col_grp = depois[-1]
        antes = [c for c in d.columns if c < col_rub
                 and d[c].dropna().astype(str).str.match(r"^\d+\.\d+\.\d+$").mean() > 0.5]
        col_proj = antes[0] if antes else None
    projs = d[col_proj] if col_proj is not None else pd.Series([""] * len(d), index=d.index)
    mapa = {}
    for p, cod, grp in zip(projs, d[col_rub], d[col_grp]):
        cod = _cod(cod)
        if not cod or pd.isna(grp) or not str(grp).strip():
            continue
        mapa[(_proj(p) if pd.notna(p) else "", cod)] = GRUPO_ALIAS.get(_norm(grp), str(grp).strip())
    if not mapa:
        raise ValueError(f"Não encontrei nenhuma rubrica válida na planilha de mapeamento {nome}. "
                         "Confira as colunas Rubrica e Grupo.")
    # uma Estrutura de verdade põe quase todas as rubricas nas 6 áreas, em "-" ou em "Pagto provisão";
    # um relatório, movimentação ou orçamento enviado aqui por engano fica perto de 0%
    conhecidos = set(AREAS) | {"-", "Pagto provisão"}
    if sum(g in conhecidos for g in mapa.values()) < 0.5 * len(mapa):
        raise ValueError(f"{nome} não parece ser uma planilha de mapeamento de rubricas: quase nenhum grupo é "
                         f"uma das 6 áreas ({', '.join(AREAS)}), '-' ou 'Pagto provisão'. "
                         "Confira se enviou a Estrutura no campo certo. O realizado de um mês anterior vai em uma "
                         "coluna 'Realizado mês/ano' (ex.: 'Realizado out/26') dentro da planilha Orçamento POT.")
    return mapa


def ler_mapas(arquivos) -> dict:
    """arquivos = lista de (conteúdo, nome). Junta as planilhas de mapeamento."""
    mapa = {}
    for conteudo, nome in arquivos:
        mapa.update(ler_mapa_rubricas(conteudo, nome))
    if not mapa:
        raise ValueError("Envie a planilha de mapeamento de rubricas (colunas: Rubrica, Grupo).")
    return mapa


def ler_relatorio_financeiro(conteudo: bytes, nome_arquivo: str, mapa: dict):
    """Lê um relatório financeiro do OngSys (original ou editado) e devolve (despesas, info).

    Fica só com as despesas: tira receitas (rendimentos, entradas na conta de provisão,
    descontos) e ajustes bancários (TIPO 'D': IOF, IR sobre rendimento). Os valores de
    despesa vêm negativos no OngSys e são convertidos para positivos.
    """
    if not mapa:
        raise ValueError("Envie a planilha de mapeamento de rubricas (colunas: Rubrica, Grupo).")
    linhas, datemode = _ler_linhas(conteudo, nome_arquivo)
    df = _tabela(linhas, COLUNAS_FIN, f"relatório financeiro {nome_arquivo}", OPCIONAIS_FIN)
    for c in ("lanc", "tipo", "ident", "projeto", "cf", "curso", "rubrica"):
        df[c] = df[c].astype(str).str.strip()
    despesa = df["ident"].map(_norm) == "despesa"
    ajuste = df["tipo"].str.upper() == "D"
    info = {"lidas": len(df), "receitas": int((~despesa).sum()), "ajustes": int((despesa & ajuste).sum())}
    df = df[despesa & ~ajuste].copy()
    if df.empty:
        raise ValueError(f"Não encontrei nenhuma despesa no relatório financeiro {nome_arquivo}.")

    df["valor"] = -pd.to_numeric(df["valor"], errors="coerce").fillna(0.0)
    df["data"] = df["data"].map(lambda v: _to_dt(v, datemode))
    cod = df["cod"].map(_cod)
    # linhas de juros vêm do OngSys sem rubrica válida: herdam a do mesmo lançamento e CF
    sem_cod = cod.eq("")
    herdado = cod.where(~sem_cod).groupby([df["lanc"], df["cf"]]).transform("first")
    df["cod"] = cod.where(~sem_cod, herdado.fillna(""))
    info["herdadas"] = int((sem_cod & df["cod"].ne("")).sum())
    sem_nome = df["rubrica"].eq("")
    nome_herdado = df["rubrica"].where(~sem_nome).groupby([df["lanc"], df["cf"]]).transform("first")
    df["rubrica"] = df["rubrica"].where(~sem_nome, nome_herdado.fillna(""))
    df["proj"] = df["num_projeto"].map(_proj)
    df.loc[df["proj"] == "", "proj"] = df.loc[df["proj"] == "", "projeto"].map(_proj)
    df["cf_num"] = df["cf"].str.split(" - ", n=1).str[0].str.strip()
    df["area"] = _aplicar_mapa(df["proj"], df["cod"], mapa)
    df.loc[df["projeto"].str.upper().str.contains("POT") & df["cod"].isin(PAGTO_PROVISAO), "area"] = PROV
    df["provisao"] = df["cod"].str.startswith("3.")
    return _atribuir_mes(df, nome_arquivo).reset_index(drop=True), info


def ler_relatorios(arquivos, mapa: dict):
    """arquivos = lista de (conteúdo, nome). Junta os relatórios financeiros."""
    if not arquivos:
        raise ValueError("Envie pelo menos um relatório financeiro do OngSys.")
    partes, info = [], {}
    for conteudo, nome in arquivos:
        df, i = ler_relatorio_financeiro(conteudo, nome, mapa)
        partes.append(df)
        for k, v in i.items():
            info[k] = info.get(k, 0) + v
    return _juntar(partes, "relatório financeiro"), info


def ler_movimentacao(conteudo: bytes, nome_arquivo: str, mapa: dict) -> pd.DataFrame:
    """Lê uma movimentação detalhada do OngSys (usada em FPA próprio, Quebrada Digital e Emenda)."""
    linhas, datemode = _ler_linhas(conteudo, nome_arquivo)
    df = _tabela(linhas, COLUNAS_MOV, f"arquivo de movimentação detalhada {nome_arquivo}")
    for c in ("lanc", "tipo", "ident", "projeto", "cf", "rub"):
        df[c] = df[c].astype(str).str.strip()
    for c in ("bruto", "liq"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    df["data"] = df["data"].map(lambda v: _to_dt(v, datemode))
    df["cod"] = df["rub"].map(_cod)
    df["rubrica"] = np.where(df["cod"].ne(""), df["rub"].str.slice(13).str.lstrip(" -").str.strip(),
                             df["rub"])
    df["proj"] = df["projeto"].map(_proj)
    df["cf_num"] = df["cf"].str.split(" - ", n=1).str[0].str.strip()
    df["area"] = _aplicar_mapa(df["proj"], df["cod"], mapa)
    return _atribuir_mes(df, nome_arquivo).reset_index(drop=True)


def ler_movimentacoes(arquivos, mapa: dict):
    if not arquivos:
        return None
    return _juntar([ler_movimentacao(c, n, mapa) for c, n in arquivos], "arquivo de movimentação")


def ler_orcamento(conteudo: bytes, nome: str) -> dict:
    """Lê uma planilha de orçamento (Orçamento POT ou Orçamento Emenda).

    Procura o cabeçalho com "Orçamento TOTAL"; as colunas "Orçamento de out/25" etc. viram meses.
    Colunas "Realizado out/26" são o realizado daquele mês, não orçamento. Se o "Orçamento TOTAL" tiver
    somado essas colunas, o valor delas é descontado do total.
    Cada linha com código de rubrica vira uma linha do orçamento (o "TOTAL DAS DESPESAS" é ignorado).
    """
    linhas, _ = _ler_linhas(conteudo, nome)
    ini = next((i for i, l in enumerate(linhas[:20])
                if any(_norm(c) == "orcamento total" for c in l if c is not None)), None)
    if ini is None:
        raise ValueError(f"Não encontrei a coluna 'Orçamento TOTAL' em {nome}. Confira se é a planilha de orçamento.")
    cab = linhas[ini]
    i_tot = next(j for j, c in enumerate(cab) if c is not None and _norm(c) == "orcamento total")
    meses, realizado, ignoradas, avisos = {}, {}, [], []
    for j, c in enumerate(cab):
        m = re.search(r"([a-z]{3})\s*/\s*(\d{2,4})", _norm(c)) if j > i_tot and c is not None else None
        if m and m.group(1) in MES_NUM:
            ano = int(m.group(2))
            chave = str(pd.Period(year=ano + 2000 if ano < 100 else ano, month=MES_NUM[m.group(1)], freq="M"))
            titulo = _norm(c)
            if "realizad" in titulo:
                destino = realizado
            elif titulo == m.group(0) or re.search(r"orcament|orcad|previst|projetad", titulo):
                destino = meses
            else:
                ignoradas.append(str(c).strip())
                continue
            if chave in destino.values():
                raise ValueError(f"A planilha {nome} tem duas colunas de "
                                 f"{'realizado' if destino is realizado else 'orçamento'} para {_rotulo(chave)}. "
                                 "Deixe só uma.")
            destino[j] = chave
    if ignoradas:
        avisos.append(f"Colunas não usadas em {nome}: {', '.join(ignoradas)}. O app usa só as colunas "
                      "'Orçamento de mês/ano' e 'Realizado mês/ano'.")
    regs, regs_real, invalidos, descontado = [], [], [], 0.0
    for l in linhas[ini + 1:]:
        j_cod = next((j for j in range(min(2, len(l))) if _cod(l[j])), None)
        if j_cod is None:
            continue
        desc = next((str(l[j]).strip() for j in range(j_cod + 1, i_tot)
                     if l[j] not in (None, "") and not isinstance(l[j], (int, float))), "")
        reg = {"cod": _cod(l[j_cod]), "desc": desc, "total": _num(l[i_tot]) if i_tot < len(l) else 0.0}
        reg.update({m: (_num(l[j]) if j < len(l) else 0.0) for j, m in meses.items()})
        reais = {m: (_num(l[j]) if j < len(l) else 0.0) for j, m in realizado.items()}
        invalidos += [f"{reg['cod']} ({_rotulo(m)})" for j, m in realizado.items()
                      if j < len(l) and isinstance(l[j], str) and l[j].strip() not in ("", "-") and not _num(l[j])]
        # a fórmula do total pode ter somado as colunas de realizado: só desconta se a conta fechar
        orcado, extra = sum(reg[m] for m in meses.values()), sum(reais.values())
        if extra and abs(reg["total"] - orcado - extra) < 0.01:
            reg["total"] = orcado
            descontado += extra
        regs.append(reg)
        regs_real.append({"cod": reg["cod"], "desc": reg["desc"], **reais})
    if not regs:
        raise ValueError(f"Não encontrei rubricas na planilha de orçamento {nome}.")
    if descontado:
        avisos.append(f"O 'Orçamento TOTAL' de {nome} estava somando a coluna de realizado ({brl(descontado)}). O app "
                      "descontou esse valor; corrija também a fórmula na planilha.")
    if invalidos:
        avisos.append(f"Valores de realizado que não são números em {nome}, contados como zero: "
                      f"{', '.join(invalidos)}.")
    df_real = pd.DataFrame(regs_real)
    if meses:
        soma_tot, soma_mes = sum(g["total"] for g in regs), sum(g[m] for g in regs for m in meses.values())
        if abs(soma_tot - soma_mes) >= 1:
            avisos.append(f"Em {nome}, o 'Orçamento TOTAL' ({brl(soma_tot)}) não bate com a soma dos meses "
                          f"({brl(soma_mes)}). O app usou o total; confira a fórmula.")
    # coluna de realizado ainda em branco não conta como mês com dados
    meses_real = sorted(m for m in realizado.values() if df_real[m].ne(0).any())
    return {"linhas": pd.DataFrame(regs), "meses": sorted(meses.values()), "nome": nome,
            "realizado": df_real, "meses_realizado": meses_real, "avisos": avisos}


def ler_historico(conteudo: bytes):
    try:
        h = pd.read_excel(io.BytesIO(conteudo), sheet_name="Historico", dtype={"mes": str})
        h.columns = [_norm(c) for c in h.columns]
        h["valor"] = pd.to_numeric(h["valor"], errors="coerce")
        h["mes"] = h["mes"].astype(str).str[:7]
        h["indicador"] = h["indicador"].replace(HIST_ALIAS)
        return h[["mes", "indicador", "valor"]].dropna()
    except Exception:
        raise ValueError("Não achei a aba 'Historico' nessa planilha. Use a planilha resumida gerada aqui.")


# ----------------------------------------------------------------------------
# Cálculo dos indicadores
# ----------------------------------------------------------------------------
def _soma(df, col):
    return float(df[col].sum())


def _resc(df):
    return df["rubrica"].str.upper().str.contains("RESCIS")


def _area_tot(df, col="valor"):
    s = df[df["area"].isin(AREAS)].groupby("area")[col].sum()
    return s.reindex(AREAS).fillna(0.0)


def _historico_dos_arquivos(pot, mov, emenda):
    """Valores de cada mês presente nos arquivos enviados (vão para a aba Historico)."""
    regs = []
    for m, g in pot.groupby("mes"):
        a = _area_tot(g)
        regs += [(m, f"POT II - área - {ar}", v) for ar, v in a.items()]
        regs.append((m, "POT II - despesa 6 áreas", float(a.sum())))
        sp = g[~g["provisao"]]
        regs.append((m, "POT II - rescisões", _soma(sp[_resc(sp)], "valor")))
        regs.append((m, "POT II - pagto provisão", _soma(sp[sp["area"] == PROV], "valor")))
        ins = sp[sp["cod"].isin(INSUMOS)].groupby("cod")["valor"].sum()
        regs += [(m, f"POT II - insumo - {n}", float(ins.get(c, 0.0))) for c, n in INSUMOS.items()]
    if mov is not None:
        up = mov["projeto"].str.upper()
        fpa = mov[up.str.contains("FPA PR") & (mov["ident"] != "TRANSF") & (mov["ident"] != "D")]
        for m, g in fpa.groupby("mes"):
            rec = g[(g["tipo"] == "Receita") & (g["cod"] != COD_RENDIMENTO)]
            regs.append((m, "FPA próprio - receita", _soma(rec[rec["bruto"] > 0], "bruto")))
            regs.append((m, "FPA próprio - despesa",
                         _soma(g[(g["tipo"] == "Despesa") & g["cod"].str.startswith("2")], "bruto")))
    if emenda is not None:
        for (m, c), v in emenda.groupby(["mes", "cod"])["valor"].sum().items():
            regs.append((m, f"Emenda - {c}", float(v)))
    return pd.DataFrame(regs, columns=["mes", "indicador", "valor"])


def _juntar_historico(anterior, novo, meses_pot, meses_mov, meses_emenda):
    """Os meses que vieram nos arquivos substituem o que havia na planilha anterior."""
    if anterior is None or not len(anterior):
        h = novo
    else:
        a = anterior.copy()
        fora = ((a["mes"].isin(meses_pot) & a["indicador"].str.startswith("POT II"))
                | (a["mes"].isin(meses_mov) & a["indicador"].str.startswith("FPA próprio"))
                | (a["mes"].isin(meses_emenda) & a["indicador"].str.startswith("Emenda")))
        h = pd.concat([a[~fora], novo])
    return (h.drop_duplicates(["mes", "indicador"], keep="last")
            .sort_values(["indicador", "mes"]).reset_index(drop=True))


def _historico_do_orcamento(orc, meses, mapa, proj):
    """Valores dos meses informados nas colunas "Realizado mês/ano" do orçamento, no formato do Historico."""
    d = orc["realizado"].rename(columns={"desc": "rubrica"})
    d["area"] = _aplicar_mapa(pd.Series([proj] * len(d), index=d.index), d["cod"], mapa)
    d.loc[d["cod"].isin(PAGTO_PROVISAO), "area"] = PROV
    partes = [d[["cod", "rubrica", "area"]].assign(mes=m, valor=d[m], provisao=d["cod"].str.startswith("3."))
              for m in meses]
    d = pd.concat(partes, ignore_index=True)
    return _historico_dos_arquivos(d, None, None), d[(d["area"] == FORA) & (d["valor"] != 0)]


def processar(fin, mapa, mov=None, orc_pot=None, orc_emenda=None, historico_anterior=None, info_fin=None,
              mapa_orc=None):
    """Calcula todos os indicadores.
    fin = despesas dos relatórios financeiros; mov = movimentação detalhada (opcional);
    orc_pot / orc_emenda = planilhas de orçamento (opcionais);
    mapa_orc = mapeamento usado no orçamento (ex.: Estrutura POT); se não vier, usa o mesmo do realizado."""
    info_fin = info_fin or {}
    mapa_orc = mapa_orc or mapa
    avisos = []
    up_fin = fin["projeto"].str.upper()
    pot = fin[up_fin.str.contains("POT")]
    if pot.empty:
        raise ValueError("O relatório financeiro não tem linhas do projeto POT.")
    mes_key = max(pot["mes"])
    mes = pd.Period(mes_key, "M")
    res = {"mes_key": mes_key, "mes_label": _rotulo(mes_key),
           "mes_extenso": f"{MESES_EXT[mes.month - 1]} de {mes.year}"}
    meses_pot = sorted(pot["mes"].unique())
    if len(meses_pot) > 1:
        avisos.append(f"Relatórios financeiros com {len(meses_pot)} meses ({', '.join(_rotulo(m) for m in meses_pot)}). "
                      f"Os slides do mês usam {res['mes_label']}; os outros meses entram nas séries e acumulados.")
    pot_mes = pot[pot["mes"] == mes_key]
    sem_prov = pot_mes[~pot_mes["provisao"]]
    proj_pot = pot_mes["proj"].mode().iloc[0] if pot_mes["proj"].ne("").any() else ""

    # Emenda: do relatório financeiro, se ele trouxer o projeto; se não, da movimentação
    emenda = None
    em_fin = fin[up_fin.str.contains("EMENDA") & fin["cod"].str.startswith("2")]
    if len(em_fin):
        emenda = em_fin[["mes", "cod", "rubrica", "valor"]].copy()
        res["emenda_fonte"] = "relatório financeiro"
    elif mov is not None:
        um = mov["projeto"].str.upper()
        em = mov[um.str.contains("EMENDA") & (mov["tipo"] == "Despesa") & (mov["ident"] != "D")
                 & mov["cod"].str.startswith("2")]
        if len(em):
            emenda = em[["mes", "cod", "rubrica"]].assign(valor=em["bruto"])
            res["emenda_fonte"] = "movimentação detalhada"

    # histórico: planilha anterior + todos os meses dos arquivos
    novo = _historico_dos_arquivos(pot, mov, emenda)
    if historico_anterior is not None and len(historico_anterior):
        ha = historico_anterior
        m6 = set(ha.loc[ha["indicador"] == "POT II - despesa 6 áreas", "mes"])
        velhos = sorted(m6 - set(ha.loc[ha["indicador"] == "POT II - pagto provisão", "mes"]) - set(meses_pot))
        if velhos:
            avisos.append(f"A planilha resumida enviada foi gerada por uma versão anterior do app "
                          f"({', '.join(_rotulo(m) for m in velhos)}). Se nela férias, 13º, rescisões e processos "
                          "trabalhistas estavam somados em Pessoal, o acumulado fica maior: gere de novo a "
                          "planilha resumida desses meses com esta versão.")
    meses_mov = sorted(mov["mes"].unique()) if mov is not None else []
    meses_em = sorted(emenda["mes"].unique()) if emenda is not None else []
    H = _juntar_historico(historico_anterior, novo, meses_pot, meses_mov, meses_em)

    # meses anteriores informados na planilha de orçamento (colunas "Realizado mês/ano"). Só completam o
    # que falta: se o mês veio no relatório do OngSys ou na planilha resumida, vale o que veio lá.
    notas = []
    if orc_pot is not None:
        avisos += orc_pot["avisos"]
        ind = "POT II - despesa 6 áreas"
        ja_tem = H[H["indicador"] == ind].set_index("mes")["valor"]
        candidatos = [m for m in orc_pot["meses_realizado"] if m <= mes_key]
        if candidatos:
            h_orc, sem_grupo = _historico_do_orcamento(orc_pot, candidatos, mapa, proj_pot)
            tot_orc = h_orc[h_orc["indicador"] == ind].set_index("mes")["valor"]
            prov_orc = h_orc[h_orc["indicador"] == "POT II - pagto provisão"].set_index("mes")["valor"]
            usar = [m for m in candidatos if m not in ja_tem.index]
            for m in candidatos:
                if m in usar:
                    extra = (f" nas 6 áreas, mais {brl(prov_orc[m])} pagos com a conta de provisão"
                             if abs(prov_orc.get(m, 0.0)) >= 0.01 else "")
                    notas.append(f"Realizado de {_rotulo(m)} lido da planilha de orçamento: {brl(tot_orc[m])}{extra}.")
                elif abs(ja_tem[m] - tot_orc[m]) >= 1:
                    avisos.append(f"O realizado de {_rotulo(m)} na planilha de orçamento ({brl(tot_orc[m])}) é "
                                  f"diferente do que veio no relatório ou na planilha resumida ({brl(ja_tem[m])}). "
                                  "O app usou o segundo.")
            sem_grupo = sem_grupo[sem_grupo["mes"].isin(usar)]
            if len(sem_grupo):
                avisos.append(f"Realizado da planilha de orçamento com rubrica sem grupo ({brl(sem_grupo['valor'].sum())}), "
                              f"fora das 6 áreas: {', '.join(sorted(set(sem_grupo['cod'])))}.")
            if usar:
                H = _juntar_historico(H, h_orc[h_orc["mes"].isin(usar)], usar, [], [])
    if orc_emenda is not None:
        avisos += orc_emenda["avisos"]
        if orc_emenda["meses_realizado"]:
            avisos.append("As colunas de realizado do orçamento da Emenda não são usadas: o realizado vem da "
                          "movimentação detalhada ou do relatório financeiro.")
    res["historico"] = H
    res["notas"] = notas

    def hv(ind, meses=None):
        s = H[H["indicador"] == ind]
        if meses is not None:
            s = s[s["mes"].isin(meses)]
        return float(s["valor"].sum())

    # 1) despesa por área no mês (as 6 áreas da planilha de mapeamento)
    tab_area = pd.DataFrame({"area": AREAS, "realizado": _area_tot(pot_mes).values})
    tab_area["projetado"] = np.nan
    orc_l = None
    if orc_pot is not None:
        orc_l = orc_pot["linhas"].copy()
        orc_l["area"] = _aplicar_mapa(pd.Series([proj_pot] * len(orc_l), index=orc_l.index), orc_l["cod"],
                                      mapa_orc)
        if mes_key in orc_l.columns:
            tab_area["projetado"] = tab_area["area"].map(orc_l.groupby("area")[mes_key].sum()).fillna(0.0)
        else:
            avisos.append(f"O orçamento {orc_pot['nome']} não tem a coluna de {res['mes_label']}: "
                          "sem projetado do mês.")
    tab_area["pct_realizado"] = np.where(tab_area["projetado"] > 0,
                                         tab_area["realizado"] / tab_area["projetado"], np.nan)
    res["area"] = tab_area
    res["realizado_total"] = float(tab_area["realizado"].sum())
    res["projetado_total"] = (float(tab_area["projetado"].sum())
                              if tab_area["projetado"].notna().any() else np.nan)

    # 2) custo por CF: sem provisões
    cf = sem_prov.assign(cf_nome=sem_prov["cf_num"].map(CF_NOMES).fillna(sem_prov["cf"]))
    tot_cf = cf.groupby("cf_nome")["valor"].sum()
    res["cf_geral"] = float(tot_cf.get("Geral", 0.0))
    res["cf_tabela"] = tot_cf

    # 3) gasto por curso no mês (rubricas de insumos)
    cur = sem_prov[sem_prov["cod"].isin(CURSOS)].groupby("cod")["valor"].sum()
    res["curso"] = pd.DataFrame({"curso": list(CURSOS.values()),
                                 "valor": [float(cur.get(c, 0.0)) for c in CURSOS]})

    # 4) rescisões e proporção de gastos com RH
    rescisoes = _soma(sem_prov[_resc(sem_prov)], "valor")
    resc_em_pessoal = _soma(pot_mes[(pot_mes["area"] == "Pessoal") & _resc(pot_mes)], "valor")
    res["rescisoes"] = rescisoes
    res["demais_rh"] = float(tab_area.loc[tab_area["area"] == "Pessoal", "realizado"].iloc[0]
                             - resc_em_pessoal)
    # pagamentos feitos com dinheiro da conta de provisão (fora das 6 áreas)
    prov_mes = sem_prov[sem_prov["area"] == PROV]
    por_cat = prov_mes.groupby(prov_mes["cod"].map(PAGTO_PROVISAO).fillna("Outros"))["valor"].sum()
    cats = CATEGORIAS_PROVISAO + (["Outros"] if abs(float(por_cat.get("Outros", 0.0))) >= 0.01 else [])
    res["provisao_mes"] = pd.DataFrame({"tipo": cats, "valor": [float(por_cat.get(c, 0.0)) for c in cats]})
    res["pagto_provisao"] = _soma(prov_mes, "valor")

    # 5) acumulado do aditivo (precisa do Orçamento POT)
    meses_com_dados = sorted(H.loc[H["indicador"] == "POT II - despesa 6 áreas", "mes"].unique())
    res["tem_orc"] = orc_l is not None
    res["orc_pendencias"] = pd.DataFrame(columns=["cod", "desc", "total"])
    if orc_l is not None:
        janela = [m for m in orc_pot["meses"] if m <= mes_key] or meses_com_dados
        com = [m for m in janela if m in meses_com_dados]
        falta = [m for m in janela if m not in meses_com_dados]
        res["meses_aditivo"] = janela
        res["total_meses_aditivo"] = len(orc_pot["meses"]) or len(janela)
        res["meses_sem_dados"] = falta
        res["n_mes_aditivo"] = janela.index(mes_key) + 1 if mes_key in janela else None
        if falta:
            avisos.append(f"Faltam dados de {len(falta)} mês(es) do aditivo para o acumulado: "
                          f"{', '.join(_rotulo(m) for m in falta)}. Envie esses relatórios financeiros "
                          "ou a planilha resumida do mês anterior, ou preencha a coluna 'Realizado mês/ano' "
                          "no orçamento.")
        proj_tot = orc_l.groupby("area")["total"].sum()
        ac = pd.DataFrame({"area": AREAS,
                           "projetado": [float(proj_tot.get(a, 0.0)) for a in AREAS],
                           "realizado": [hv(f"POT II - área - {a}", com) for a in AREAS]})
        ac["pct_realizado"] = np.where(ac["projetado"] > 0, ac["realizado"] / ac["projetado"], np.nan)
        res["acumulado"] = ac
        total_proj = float(ac["projetado"].sum())
        mensal = pd.DataFrame({"mes": com, "despesa": [hv("POT II - despesa 6 áreas", [m]) for m in com]})
        mensal["saldo"] = total_proj - mensal["despesa"].cumsum()
        res["mensal"] = mensal
        ins = pd.DataFrame({"insumo": list(INSUMOS.values()),
                            "projetado": [float(orc_l.loc[orc_l["cod"] == c, "total"].sum()) for c in INSUMOS],
                            "realizado": [hv(f"POT II - insumo - {n}", com) for n in INSUMOS.values()]})
        ins["pct_realizado"] = np.where(ins["projetado"] > 0, ins["realizado"] / ins["projetado"], np.nan)
        res["insumos"] = ins
        res["rescisoes_acum"] = hv("POT II - rescisões", janela)
        res["provisao_acum"] = hv("POT II - pagto provisão", janela)
        res["periodo_acum"] = f"{_rotulo(janela[0])} a {_rotulo(janela[-1])}" if janela else ""
        pend = orc_l[(orc_l["area"] == FORA) & (orc_l["total"] != 0)]
        res["orc_pendencias"] = pend[["cod", "desc", "total"]].reset_index(drop=True)
        res["orc_fora"] = float(orc_l.loc[~orc_l["area"].isin(AREAS) & (orc_l["area"] != FORA), "total"].sum())
        res["orc_total_arquivo"] = float(orc_l["total"].sum())
    else:
        meses_r = sorted(H.loc[H["indicador"] == "POT II - rescisões", "mes"].unique())
        res["rescisoes_acum"] = hv("POT II - rescisões")
        res["provisao_acum"] = hv("POT II - pagto provisão", meses_r)
        res["periodo_acum"] = f"{_rotulo(meses_r[0])} a {_rotulo(meses_r[-1])}" if meses_r else ""

    # 6 e 7) FPA próprio e Quebrada Digital (movimentação do mês de referência)
    res["fpa_fontes"] = pd.Series(dtype=float)
    res["fpa_receita"] = res["fpa_despesa"] = res["fpa_rendimentos"] = res["qd_receita"] = 0.0
    res["qd"] = pd.Series(dtype=float)
    mov_mes = mov[mov["mes"] == mes_key] if mov is not None else None
    res["tem_mov"] = mov_mes is not None and len(mov_mes) > 0
    if mov is not None and not res["tem_mov"]:
        avisos.append(f"A movimentação detalhada não tem {res['mes_label']}: slides de FPA próprio e "
                      "Quebrada Digital não foram gerados.")
    if res["tem_mov"]:
        up = mov_mes["projeto"].str.upper()
        fpa = mov_mes[up.str.contains("FPA PR") & (mov_mes["ident"] != "TRANSF") & (mov_mes["ident"] != "D")]
        rec = fpa[(fpa["tipo"] == "Receita") & (fpa["cod"] != COD_RENDIMENTO)]
        fontes = rec.groupby(rec["cod"].map(FONTES_FPA).fillna("Outras receitas"))["bruto"].sum()
        fontes = fontes[fontes > 0].sort_values(ascending=False)
        res["fpa_fontes"] = fontes
        res["fpa_receita"] = float(fontes.sum())
        res["fpa_rendimentos"] = _soma(fpa[(fpa["tipo"] == "Receita") & (fpa["cod"] == COD_RENDIMENTO)], "bruto")
        res["fpa_despesa"] = _soma(fpa[(fpa["tipo"] == "Despesa") & fpa["cod"].str.startswith("2")], "bruto")
        qd_base = mov_mes[(mov_mes["cf_num"] == "10") & up.str.contains("FPA PR")
                          & (mov_mes["ident"] != "D") & (mov_mes["ident"] != "TRANSF")]
        qd = qd_base[(qd_base["tipo"] == "Despesa") & qd_base["cod"].str.startswith("2")]
        cats = ["RH", "Administrativo", "Serviços", "Materiais", "Outros"]
        qd_tot = (qd.groupby(qd["area"].map(QD_CATEGORIAS).fillna("Outros"))["bruto"].sum()
                  .reindex(cats).fillna(0.0))
        res["qd"] = qd_tot[(qd_tot > 0) | qd_tot.index.isin(cats[:4])]
        res["qd_receita"] = _soma(qd_base[(qd_base["tipo"] == "Receita")
                                          & (qd_base["cod"] != COD_RENDIMENTO)], "bruto")

    # 8) Emenda parlamentar
    res["tem_emenda"] = emenda is not None or orc_emenda is not None
    res["emenda"] = pd.Series(dtype=float)
    res["emenda_bolsas"] = 0
    res["emenda_tab"] = None
    nomes = {}
    if emenda is not None:
        em_mes = emenda[emenda["mes"] == mes_key]
        res["emenda"] = em_mes.groupby("rubrica")["valor"].sum().sort_values(ascending=False)
        res["emenda_bolsas"] = int(em_mes["rubrica"].str.upper().str.contains("BOLSA").sum())
        nomes = emenda.groupby("cod")["rubrica"].first().to_dict()
    if orc_emenda is not None:
        eo = orc_emenda["linhas"]
        prev = eo.groupby("cod")["total"].sum()
        real = {c[len("Emenda - "):]: v for c, v in
                H[H["indicador"].str.startswith("Emenda - ")].groupby("indicador")["valor"].sum().items()}
        cods = [c for c in prev.index if prev[c] > 0] + [c for c, v in real.items() if v > 0 and prev.get(c, 0) <= 0]
        desc = eo.groupby("cod")["desc"].first().to_dict()
        tab = pd.DataFrame({"cod": cods,
                            "rubrica": [desc.get(c) or nomes.get(c, c) for c in cods],
                            "previsto": [float(prev.get(c, 0.0)) for c in cods],
                            "realizado": [float(real.get(c, 0.0)) for c in cods]})
        tab["pct_realizado"] = np.where(tab["previsto"] > 0, tab["realizado"] / tab["previsto"], np.nan)
        res["emenda_tab"] = tab
        res["emenda_aporte"] = float(prev.sum())
        res["emenda_realizado"] = float(sum(real.values()))
        meses_e = sorted(H.loc[H["indicador"].str.startswith("Emenda - "), "mes"].unique())
        res["emenda_meses"] = meses_e
        if emenda is None and not meses_e:
            avisos.append("Orçamento da Emenda enviado, mas não há despesas da Emenda nos arquivos "
                          "(envie a movimentação detalhada ou o relatório financeiro do projeto).")

    # 9) verificações (para conferir antes de usar)
    pagto_prov = _soma(pot_mes[pot_mes["area"] == "Pagto provisão"], "valor")
    nao_map = pot_mes[pot_mes["area"] == FORA]
    fora_areas = pot_mes[~pot_mes["area"].isin(AREAS) & (pot_mes["area"] != FORA)]
    res["nao_mapeadas"] = (nao_map.groupby(["cod", "rubrica"])["valor"].sum().reset_index()
                           if len(nao_map) else pd.DataFrame(columns=["cod", "rubrica", "valor"]))
    verif = [
        ("Linhas lidas nos relatórios financeiros", info_fin.get("lidas", len(fin)), ""),
        ("Linhas de receita retiradas", info_fin.get("receitas", 0),
         "Rendimentos, entradas na conta de provisão e descontos não são despesa."),
        ("Ajustes bancários retirados (linhas)", info_fin.get("ajustes", 0), "IOF e IR sobre rendimento."),
        ("Linhas de juros sem rubrica", info_fin.get("herdadas", 0), "Receberam a rubrica do próprio lançamento."),
        (f"Linhas de despesa do POT II em {res['mes_label']}", len(pot_mes), ""),
        (f"Despesa POT II em {res['mes_label']} (tudo)", _soma(pot_mes, "valor"), ""),
        ("Provisões (rubricas 3.x)", _soma(pot_mes[pot_mes["provisao"]], "valor"),
         "Entram nas 6 áreas só se a planilha de mapeamento der um grupo a elas. Nunca entram no custo por CF."),
        ("Pagamentos da conta de provisão (grupo 'Pagto provisão')", pagto_prov,
         "Férias, 13º, rescisões e processos trabalhistas: fora das 6 áreas, com slide próprio; "
         "entram no custo por CF."),
        ("Despesas em grupos fora das 6 áreas", _soma(fora_areas, "valor"),
         "Grupos como '-' ou 'Pagto provisão' na planilha de mapeamento."),
        ("Despesa realizada nas 6 áreas", res["realizado_total"], ""),
        ("Despesas com rubrica sem grupo no mapa", float(nao_map["valor"].sum()),
         "Ver aba Pendencias; entram só no custo por CF."),
        ("Rescisões do mês", rescisoes, "Rubricas com 'rescisão' no nome."),
        ("CF '1 - GERAL' (rateio pendente)", res["cf_geral"], ""),
    ]
    if orc_l is not None:
        verif += [
            ("Projetado do mês (6 áreas)", res["projetado_total"] if pd.notna(res["projetado_total"]) else 0.0,
             f"Coluna {res['mes_label']} do orçamento."),
            ("Orçamento total do arquivo", res["orc_total_arquivo"], orc_pot["nome"]),
            ("Orçamento em grupos fora das 6 áreas", res["orc_fora"], "Grupos como '-' ou 'Pagto provisão'."),
            ("Orçamento com rubrica sem grupo no mapa", float(res["orc_pendencias"]["total"].sum()),
             "Ver aba Pendencias_orcamento; fica fora do projetado."),
            ("Meses do aditivo com dados", len(res["meses_aditivo"]) - len(res["meses_sem_dados"]),
             f"de {len(res['meses_aditivo'])} meses"),
        ]
    if res["tem_mov"]:
        verif.append(("Rendimentos FPA próprio (fora da receita)", res["fpa_rendimentos"], ""))
    res["verificacoes"] = pd.DataFrame(verif, columns=["item", "valor", "observação"])
    res["avisos"] = avisos
    return res


def tabela_cf(res, somar_geral_em_glicerio=True):
    """Custo por CF na ordem do slide. O 'Geral' pode ser somado em Glicério."""
    t = res["cf_tabela"].copy()
    geral = float(t.get("Geral", 0.0))
    ordem = list(ORDEM_CF)
    if somar_geral_em_glicerio:
        t["Glicério"] = float(t.get("Glicério", 0.0)) + geral
    elif geral:
        ordem.append("Geral")
    return pd.DataFrame({"cf": ordem, "valor": [float(t.get(c, 0.0)) for c in ordem]})


# ----------------------------------------------------------------------------
# Planilha resumida (.xlsx)
# ----------------------------------------------------------------------------
def gerar_xlsx(res, somar_geral_em_glicerio=True) -> bytes:
    cf = tabela_cf(res, somar_geral_em_glicerio)
    resumo = [("POT II", "Despesa realizada (6 áreas)", res["realizado_total"])]
    if pd.notna(res["projetado_total"]):
        resumo.append(("POT II", "Despesa projetada (6 áreas)", res["projetado_total"]))
    resumo += [("POT II", f"Despesa realizada: {r.area}", r.realizado) for r in res["area"].itertuples()]
    resumo += [("POT II", f"Custo por CF: {r.cf}", r.valor) for r in cf.itertuples()]
    resumo += [("POT II", f"Gasto por curso: {r.curso}", r.valor) for r in res["curso"].itertuples()]
    resumo += [("POT II", "Pagamentos da conta de provisão do mês", res["pagto_provisao"])]
    resumo += [("POT II", f"Conta de provisão: {r.tipo}", r.valor) for r in res["provisao_mes"].itertuples()]
    resumo += [("POT II", f"Pagamentos da conta de provisão acumulados ({res['periodo_acum']})",
                res["provisao_acum"]),
               ("POT II", "Rescisões do mês", res["rescisoes"]),
               ("POT II", "Demais gastos com RH", res["demais_rh"]),
               ("POT II", f"Rescisões acumuladas ({res['periodo_acum']})", res["rescisoes_acum"])]
    if res["tem_orc"]:
        resumo += [("POT II", f"Acumulado realizado: {r.area}", r.realizado) for r in res["acumulado"].itertuples()]
    if res["tem_mov"]:
        resumo += [("FPA próprio", "Receita do mês", res["fpa_receita"]),
                   ("FPA próprio", "Despesa do mês", res["fpa_despesa"]),
                   ("Quebrada Digital", "Receita destinada ao CF", res["qd_receita"])]
        resumo += [("FPA próprio", f"Receita: {k}", v) for k, v in res["fpa_fontes"].items()]
        resumo += [("Quebrada Digital", f"Gasto: {k}", v) for k, v in res["qd"].items()]
    if res["tem_emenda"]:
        resumo.append(("Emenda parlamentar", "Bolsas pagas no mês (lançamentos)", res["emenda_bolsas"]))
        resumo += [("Emenda parlamentar", f"Despesa do mês: {k}", v) for k, v in res["emenda"].items()]
        if res["emenda_tab"] is not None:
            resumo += [("Emenda parlamentar", "Aporte do projeto", res["emenda_aporte"]),
                       ("Emenda parlamentar", "Realizado acumulado", res["emenda_realizado"])]
    abas = {"Resumo": pd.DataFrame(resumo, columns=["indicador", "item", res["mes_label"]]),
            "POT_por_area": res["area"]}
    if res["tem_orc"]:
        abas["POT_acumulado"] = res["acumulado"]
        abas["POT_mensal"] = res["mensal"].assign(mes=res["mensal"]["mes"].map(_rotulo))
        abas["Insumos_acumulado"] = res["insumos"]
    abas["POT_por_CF"] = cf
    abas["POT_por_curso"] = res["curso"]
    if res["tem_mov"]:
        abas["FPA_receitas"] = res["fpa_fontes"].rename_axis("fonte").rename("valor").reset_index()
        abas["Quebrada_Digital"] = res["qd"].rename_axis("categoria").rename("valor").reset_index()
    if res["tem_emenda"]:
        abas["Emenda_mes"] = res["emenda"].rename_axis("rubrica").rename("valor").reset_index()
        if res["emenda_tab"] is not None:
            abas["Emenda_acumulado"] = res["emenda_tab"]
    abas["Historico"] = res["historico"]
    abas["Verificacoes"] = res["verificacoes"]
    abas["Pendencias"] = res["nao_mapeadas"]
    if res["tem_orc"]:
        abas["Pendencias_orcamento"] = res["orc_pendencias"]

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for nome, tab in abas.items():
            tab.to_excel(xw, sheet_name=nome, index=False)
        from openpyxl.styles import Font
        for ws in xw.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True)
            for col in ws.columns:
                letra = col[0].column_letter
                larg = max(len(str(c.value)) if c.value is not None else 0 for c in col[:60])
                ws.column_dimensions[letra].width = min(max(12, larg + 2), 60)
                for c in col[1:]:
                    if isinstance(c.value, float):
                        c.number_format = "0.0%" if "pct" in str(col[0].value) else "#,##0.00"
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Slides (.pptx), importáveis no Canva. As barras são desenhadas com formas de ponta arredondada
# (o gráfico nativo do PowerPoint não arredonda barras); o gráfico de linha é nativo.
# Visual igual ao deck de setembro/2026 feito no Canva: fonte Poppins, fundo creme,
# títulos laranja, capas de seção com faixa azul e logo da Fundação Porta Aberta.
# As posições (em polegadas) são as do deck do Canva, slide de 13,333 x 7,5.
# ----------------------------------------------------------------------------
# logo usado nos slides: deixe o arquivo logo_fpa.png na mesma pasta deste script
LOGO_FPA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_fpa.png")
ADITIVO = "10 - 2026/2027"  # nome do aditivo nos títulos do POT
ADITIVO_DIA_INICIO = 15    # o aditivo começou no dia 15 do 1º mês (None se começou no dia 1)
EMENDA_NOME = "Janaina"    # aparece na capa da seção da Emenda ("" para não mostrar)
EMENDA_INICIO = "2026-01"  # 1º mês de execução da Emenda (set/26 = 9º mês); "" = 1º mês com dados
# ordem dos insumos no comparativo projetado x realizado
ORDEM_INSUMOS = ["Gastronomia", "Manut. e reparo", "Economia criativa", "Jardinagem", "Hig. e limpeza",
                 "Corte e costura", "Lavanderia", "Cabeleireiro", "EPI"]

# slides que podem ser escolhidos (ordem do deck); nomes curtos para caber na barra lateral
SLIDES = {
    "capa": "Capa",
    "receitas": "Receitas totais",
    "pot_mes": "POT: despesa do mês",
    "pot_acum": "POT: acumulado",
    "pot_mensal": "POT: mensal",
    "pot_insumos": "POT: insumos",
    "pot_cf": "POT: CF e cursos",
    "pot_resc": "POT: conta de provisão",
    "fpa": "FPA próprio",
    "qd": "Quebrada Digital",
    "emenda": "Emenda",
    "secoes": "Capas de seção",
}
SECOES_SLIDES = {"secao_pot": ["pot_mes", "pot_acum", "pot_mensal", "pot_insumos", "pot_cf", "pot_resc"],
                 "secao_fpa": ["fpa"], "secao_qd": ["qd"], "secao_emenda": ["emenda"]}

FONTE, FONTE_LIGHT = "Poppins", "Poppins Light"
FUNDO, BRANCO, PRETO = "FFFEFB", "FFFFFF", "000000"
AZUL, LARANJA, LARANJA_2, ANIL = "3779E3", "F15922", "FF7337", "1800AD"
C_BARRA, C_AMARELO, C_LILAS, C_ROXO = "4A7FF7", "FFBD59", "AE8DF5", "9761CE"
C_CIANO, C_AZUL_ESC, C_VERDE_REC = "6CE5E8", "2F5F98", "61C882"
C_RESC, C_VERDE, C_OURO, C_VERMELHO, C_AZUL_EMENDA = "41B8D5", "4D7966", "DAA501", "FF3131", "0074BC"
C_GRADE, C_PILULA = "E6E6E6", "FFF1EB"

FMT_VAL = "#,##0.00"
FMT_MI = '#,##0.00,,"mi";-#,##0.00,,"mi";0'
FMT_MI1 = '#,##0.0,,"mi";-#,##0.0,,"mi";0'
FMT_MIL = '#,##0.00,"mil";-#,##0.00,"mil";0'
FMT_INT = "#,##0"


def brl(v):
    s = f"{abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if v < 0 else "") + "R$ " + s


def _br(v):
    """1154728.59 -> '1.154.728,59'"""
    return brl(v)[3:] if v >= 0 else "-" + brl(v)[4:]


def _escala(maximo):
    """Escala 'redonda' do eixo de valores, como a do Canva: (máximo, intervalo)."""
    if not maximo or maximo <= 0:
        return None, None
    alvo = maximo / 5
    pot = 10 ** np.floor(np.log10(alvo))
    passo = min((1, 2, 5, 10), key=lambda m: abs(np.log10(m * pot) - np.log10(alvo))) * pot
    return float(np.ceil(maximo / passo - 1e-9) * passo), float(passo)


def gerar_pptx(res, somar_geral_em_glicerio=True, slides=None) -> bytes:
    """slides: chaves de SLIDES a incluir (None = todos). As capas de seção entram com "secoes" e se
    algum slide da seção entrar. Slides que dependem de um arquivo opcional só saem com ele.
    Devolve b"" se nenhum dos slides escolhidos puder ser gerado."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE
    from pptx.enum.chart import XL_TICK_LABEL_POSITION, XL_TICK_MARK
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt
    from lxml import etree

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    vazio = prs.slide_layouts[6]
    rgb = RGBColor.from_string
    ESQ, CENTRO, DIR, JUST = PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.JUSTIFY
    LIN = XL_CHART_TYPE.LINE_MARKERS

    marcas = []  # (chave, índice do primeiro slide do bloco)

    def marca(chave):
        marcas.append((chave, len(prs.slides)))

    per = pd.Period(res["mes_key"], "M")
    mes_ext, mes_abr, ano, aa = MESES_EXT[per.month - 1], MESES_ABR[per.month - 1], per.year, str(per.year)[2:]

    # ---------------- peças básicas ----------------
    def slide(cor_fundo=FUNDO):
        s = prs.slides.add_slide(vazio)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(cor_fundo)
        return s

    def texto(s, x, y, w, linhas, tam, cor=PRETO, negrito=False, alinhar=ESQ, fonte=FONTE, trk=-5.0,
              entrelinha=1.08, quebra=True):
        """Caixa de texto. (x, y) é o canto superior esquerdo da linha no Canva; trk é o espaçamento
        entre letras em % do tamanho (o Canva usa -5% na maioria dos textos).
        linhas: texto (\\n separa parágrafos) ou lista de parágrafos; um parágrafo pode ser uma lista
        de trechos (texto, {"negrito": .., "fonte": .., "tam": .., "cor": .., "trk": ..})."""
        if isinstance(linhas, str):
            linhas = linhas.split("\n")
        h = len(linhas) * tam * entrelinha / 72 + 0.1
        # o PowerPoint desenha a letra um pouco mais acima que o Canva: compensa aqui
        tb = s.shapes.add_textbox(Inches(x), Inches(y + 0.074 * tam / 72), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = quebra
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        for i, par in enumerate(linhas):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = alinhar
            p.line_spacing = Pt(tam * entrelinha)
            for trecho in ([(par, {})] if isinstance(par, str) else par):
                t, o = trecho if isinstance(trecho, tuple) else (trecho, {})
                r = p.add_run()
                r.text = t
                f = r.font
                f.name = o.get("fonte", fonte)
                tam_r = o.get("tam", tam)
                f.size = Pt(tam_r)
                f.bold = o.get("negrito", negrito)
                f.color.rgb = rgb(o.get("cor", cor))
                t_trk = o.get("trk", trk)
                if t_trk:
                    r._r.get_or_add_rPr().set("spc", str(int(round(t_trk / 100 * tam_r * 100))))
        return tb

    def centro(cx, w):
        return cx - w / 2

    def forma(s, tipo, x, y, w, h, cor, ajustes=None):
        sh = s.shapes.add_shape(tipo, Inches(x), Inches(y), Inches(w), Inches(h))
        estilo = sh._element.find(qn("p:style"))  # sem sombra/contorno do tema
        if estilo is not None:
            sh._element.remove(estilo)
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(cor)
        sh.line.fill.background()
        for i, v in enumerate(ajustes or []):
            sh.adjustments[i] = v
        return sh

    def logo(s, x, y, w=2.03, h=1.36):
        if not os.path.exists(LOGO_FPA):
            return
        pic = s.shapes.add_picture(LOGO_FPA, Inches(x), Inches(y), Inches(w), Inches(h))
        blip = pic._element.find(".//" + qn("a:blip"))  # logo em marca d'água, como no Canva (40%)
        etree.SubElement(blip, qn("a:alphaModFix")).set("amt", "40000")

    def legenda(s, cx, y, itens, tam, diam):
        """Legenda com bolinhas, centrada em cx (y = topo do texto no Canva)."""
        larg = [len(n) * tam * 0.56 / 72 + 0.05 for n, _ in itens]
        esp = diam * 1.4
        total = sum(diam + 0.07 + l for l in larg) + esp * (len(itens) - 1)
        x = cx - total / 2
        for (nome, cor), l in zip(itens, larg):
            forma(s, MSO_SHAPE.OVAL, x, y + tam * 0.42 / 72 - diam / 2 + 0.03, diam, diam, cor)
            texto(s, x + diam + 0.07, y, l + 0.3, nome, tam, trk=0)
            x += diam + 0.07 + l + esp

    # ---------------- gráficos ----------------
    # Barras desenhadas com formas (retângulos de ponta arredondada, como no Canva): o gráfico
    # nativo do PowerPoint não arredonda barras. Cada gráfico vira um grupo de formas.
    def _txt_eixo(v, fmt):
        if v == 0:
            return "0"
        if fmt == FMT_MI:
            return _br(v / 1e6) + "mi"
        if fmt == FMT_MI1:
            return f"{v / 1e6:.1f}".replace(".", ",") + "mi"
        if fmt == FMT_MIL:
            return _br(v / 1e3) + "mil"
        return _br(v)[:-3]

    def _larg(txt, tam):
        return len(txt) * tam * 0.56 / 72

    def caixa(alvo, x, y, w, h, partes, tam, alinhar=ESQ, rot=0):
        """Texto de gráfico centrado na vertical em (y, y + h). partes: [(texto, negrito, cor, tamanho)]."""
        tb = alvo.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.auto_size = None
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = alinhar
        for t, negrito, cor, tamanho in partes:
            r = p.add_run()
            r.text = t
            r.font.name, r.font.bold = FONTE, negrito
            r.font.size = Pt(tamanho or tam)
            r.font.color.rgb = rgb(cor)
        if rot:
            tb.rotation = rot
        return tb

    def linha_grade(alvo, x1, y1, x2, y2):
        ln = alvo.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        estilo = ln._element.find(qn("p:style"))
        if estilo is not None:
            ln._element.remove(estilo)
        ln.line.color.rgb = rgb(C_GRADE)
        ln.line.width = Pt(0.75)

    def barra(alvo, horizontal, x0, y0, comp, esp, cor, raio):
        """Barra com a ponta arredondada. (x0, y0): canto da base (esquerda/topo na horizontal;
        esquerda/baixo na vertical)."""
        if comp <= 0.004:
            return
        r = min(raio, esp / 2, comp / 2)
        if horizontal:  # forma com o topo arredondado girada 90° (o topo vira a ponta direita)
            cx, cy = x0 + comp / 2, y0 + esp / 2
            sh = forma(alvo, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, cx - esp / 2, cy - comp / 2, esp, comp, cor,
                       [r / min(esp, comp), 0.0])
            sh.rotation = 90
        else:
            forma(alvo, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x0, y0 - comp, esp, comp, cor, [r / min(esp, comp), 0.0])

    def barras(s, x, y, w, h, cats, series, cores, vertical=False, tam=10.7, tam_rot=None, fmt_eixo=FMT_MIL,
               gap=20, raio=0.08, rotulos="auto", cor_dentro=BRANCO, pcts=None, tam_pct=13.3, cores_pontos=None,
               eixo_topo=False, rot_cats=0):
        """Gráfico de barras (horizontal) ou colunas (vertical=True).
        rotulos: 'auto' (dentro da barra se couber, senão fora), 'fora', 'dentro' ou None; um por série ou um só.
        cor_dentro: cor do valor dentro da barra (uma por série, ou lista por ponto quando há uma série).
        pcts: {índice da série: lista de %} mostra o % em negrito depois da barra (Realizado)."""
        cats = [str(c) for c in cats]
        nomes = list(series)
        vals = [[float(v) for v in series[k]] for k in nomes]
        ns, n = len(vals), len(cats)
        modos = rotulos if isinstance(rotulos, (list, tuple)) else [rotulos] * ns
        cores_d = cor_dentro if isinstance(cor_dentro, (list, tuple)) else [cor_dentro] * ns
        pcts = pcts or {}
        tr = tam_rot or tam
        mx, passo = _escala(max([max(v) for v in vals if v] + [0]))
        mx, passo = (mx, passo) if mx else (1.0, 1.0)
        ticks = [passo * k for k in range(int(round(mx / passo)) + 1)]
        g = s.shapes.add_group_shape()

        def rot_txt(i, j, v):
            p = pcts.get(i)
            return _br(v) if v else "", (f"{p[j]:.0%}" if p is not None and pd.notna(p[j]) else "")

        if not vertical:
            lab_w = min(max(_larg(c, tam) for c in cats) + 0.15, w * 0.4)
            eixo_h = tam * 1.7 / 72
            pw = w - lab_w - 0.1
            for i in range(ns):  # deixa espaço para os rótulos de fora da maior barra
                for j, v in enumerate(vals[i]):
                    tv, tp = rot_txt(i, j, v)
                    lw = (_larg(tv, tr) + 0.08 if modos[i] == "fora" else 0) + (_larg(tp, tam_pct) + 0.2 if tp else 0)
                    if v > 0 and lw:
                        pw = min(pw, (w - lab_w - lw) / (v / mx))
            px, py, ph = x + lab_w, y + (eixo_h if eixo_topo else 0), h - eixo_h
            for tk in ticks:
                xv = px + tk / mx * pw
                linha_grade(g, xv, py, xv, py + ph)
                caixa(g, xv - 0.6, (y if eixo_topo else py + ph + 0.02), 1.2, eixo_h - 0.02,
                      [(_txt_eixo(tk, fmt_eixo), False, PRETO, None)], tam, CENTRO)
            banda = ph / n
            esp = banda / (ns + gap / 100)
            for j, cat in enumerate(cats):
                caixa(g, x, py + j * banda, lab_w - 0.1, banda, [(cat, False, PRETO, None)], tam, DIR)
                for i in range(ns):
                    v = vals[i][j]
                    y0 = py + j * banda + (banda - ns * esp) / 2 + i * esp
                    comp = max(v, 0) / mx * pw
                    cor = cores_pontos[j] if (cores_pontos and i == 0) else cores[i]
                    barra(g, True, px, y0, comp, esp, cor, raio)
                    tv, tp = rot_txt(i, j, v)
                    fim = px + comp
                    if tv and modos[i]:
                        dentro = modos[i] == "dentro" or (modos[i] == "auto" and comp > _larg(tv, tr) + 0.15)
                        if dentro:
                            cor_t = cores_d[j] if (ns == 1 and isinstance(cor_dentro, (list, tuple))) else cores_d[i]
                            caixa(g, fim - 0.06 - _larg(tv, tr) - 0.5, y0, _larg(tv, tr) + 0.5, esp,
                                  [(tv, False, cor_t, tr)], tr, DIR)
                        else:
                            caixa(g, fim + 0.04, y0, _larg(tv, tr) + 0.3, esp, [(tv, False, PRETO, tr)], tr)
                            fim += 0.04 + _larg(tv, tr)
                    if tp:
                        caixa(g, fim + 0.12, y0, _larg(tp, tam_pct) + 0.3, esp, [(tp, True, PRETO, tam_pct)], tam_pct)
        else:
            ax_w = max(_larg(_txt_eixo(t, fmt_eixo), tam) for t in ticks) + 0.12
            if rot_cats:
                cat_h = max(_larg(c, tam) for c in cats) * 0.72 + 0.15
            else:
                cat_h = tam * 1.7 / 72
            topo_rot = tr * 1.6 / 72
            px, pw = x + ax_w, w - ax_w
            py, ph = y + topo_rot, h - topo_rot - cat_h
            base = py + ph
            for tk in ticks:
                yv = base - tk / mx * ph
                linha_grade(g, px, yv, px + pw, yv)
                caixa(g, x, yv - 0.15, ax_w - 0.1, 0.3, [(_txt_eixo(tk, fmt_eixo), False, PRETO, None)], tam, DIR)
            banda = pw / n
            esp = banda / (ns + gap / 100)
            for j, cat in enumerate(cats):
                cxb = px + (j + 0.5) * banda
                if rot_cats:
                    bw, bh = _larg(cat, tam) + 0.1, tam * 1.5 / 72
                    c45 = 0.7071
                    ccx, ccy = cxb - bw / 2 * c45, base + 0.06 + bw / 2 * c45
                    caixa(g, ccx - bw / 2, ccy - bh / 2, bw, bh, [(cat, False, PRETO, None)], tam, DIR, rot=rot_cats)
                else:
                    caixa(g, cxb - banda / 2 - 0.3, base + 0.02, banda + 0.6, cat_h - 0.02,
                          [(cat, False, PRETO, None)], tam, CENTRO)
                for i in range(ns):
                    v = vals[i][j]
                    x0 = px + j * banda + (banda - ns * esp) / 2 + i * esp
                    comp = max(v, 0) / mx * ph
                    cor = cores_pontos[j] if (cores_pontos and i == 0) else cores[i]
                    barra(g, False, x0, base, comp, esp, cor, raio)
                    tv, _ = rot_txt(i, j, v)
                    if tv and modos[i]:
                        alt = tr * 1.5 / 72
                        if modos[i] == "dentro" or (modos[i] == "auto" and comp > alt + 0.15
                                                     and esp > _larg(tv, tr) + 0.08):
                            cor_t = cores_d[j] if (ns == 1 and isinstance(cor_dentro, (list, tuple))) else cores_d[i]
                            caixa(g, x0 - 0.5, base - comp + 0.05, esp + 1.0, alt, [(tv, False, cor_t, tr)], tr, CENTRO)
                        else:
                            caixa(g, x0 - 0.5, base - comp - alt - 0.02, esp + 1.0, alt, [(tv, False, PRETO, tr)],
                                  tr, CENTRO)
        return g

    def grafico_linha(s, x, y, w, h, cats, series, cores, tam=14.4, fmt_eixo=FMT_MI):
        """Gráfico de linhas nativo (não tem barras para arredondar)."""
        cd = CategoryChartData()
        cd.categories = list(cats)
        for nome, vs in series.items():
            cd.add_series(nome, [float(v) for v in vs])
        ch = s.shapes.add_chart(LIN, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
        ch.font.name, ch.font.size = FONTE, Pt(tam)
        ch.font.color.rgb = rgb(PRETO)
        ch.has_title = ch.has_legend = False
        for sr, cor in zip(ch.plots[0].series, cores):
            sr.smooth = False
            sr.format.line.color.rgb = rgb(cor)
            sr.format.line.width = Pt(2.25)
            sr.marker.style = XL_MARKER_STYLE.CIRCLE
            sr.marker.size = 5
            sr.marker.format.fill.solid()
            sr.marker.format.fill.fore_color.rgb = rgb(cor)
            sr.marker.format.line.color.rgb = rgb(cor)
        va, ca = ch.value_axis, ch.category_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = rgb(C_GRADE)
        va.major_gridlines.format.line.width = Pt(0.75)
        va.format.line.fill.background()
        va.major_tick_mark = va.minor_tick_mark = XL_TICK_MARK.NONE
        va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt_eixo, False
        va.minimum_scale = 0
        mx, passo = _escala(max([max(v) for v in series.values() if len(v)] + [0]))
        if mx:
            va.maximum_scale, va.major_unit = mx, passo
        ca.major_tick_mark = ca.minor_tick_mark = XL_TICK_MARK.NONE
        ca.format.line.color.rgb = rgb(C_GRADE)
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        return ch

    def serie_mensal(indicadores):
        h = res["historico"]
        meses = sorted(h.loc[h["indicador"].isin(indicadores), "mes"].unique())
        series = {}
        for ind in indicadores:
            sub = h[h["indicador"] == ind].set_index("mes")["valor"]
            series[ind] = [float(sub.get(m, 0.0)) for m in meses]
        return [_rotulo(m) for m in meses], series

    # ---------------- capas ----------------
    def secao(linhas, x, y, logo_xy=(11.30, 0.0)):
        """Capa de seção: faixa azul à esquerda e título laranja. linhas = lista de blocos (y, texto)."""
        s = slide()
        forma(s, MSO_SHAPE.RECTANGLE, 0, 0, 3.19, 7.5, AZUL)
        logo(s, *logo_xy)
        for yy, bloco in zip(y, linhas):
            texto(s, x, yy, 13.33 - x, bloco, 70.8, LARANJA, True)

    def titulo_pot(s, x=0.11, y=0.02, tam=40.0):
        texto(s, x, y, 6.0, "POT Redenção", tam, LARANJA, True)

    marca("capa")
    # =============== 1. capa ===============
    s = slide(AZUL)
    texto(s, 0.0, 1.43, 13.333, "Financeiro", 146.4, BRANCO, True, CENTRO, trk=-3.1)
    forma(s, MSO_SHAPE.ROUNDED_RECTANGLE, 4.26, 5.56, 4.82, 1.43, FUNDO, [0.04])
    texto(s, 4.26, 5.81, 4.82, res["mes_extenso"], 32, AZUL, True, CENTRO)
    forma(s, MSO_SHAPE.DONUT, 12.645, -0.24, 1.75, 1.75, FUNDO, [0.238])
    forma(s, MSO_SHAPE.DONUT, 0.12, 6.755, 1.75, 1.75, FUNDO, [0.238])

    marca("receitas")
    # =============== 2. totalidade das receitas (FPA próprio) ===============
    if res["tem_mov"]:
        s = slide()
        texto(s, 0.24, 0.25, 10.8, ["FINANCEIRO - TOTALIDADE DAS RECEITAS",
                                     [(mes_ext, {}), (" - ", {"negrito": False}), (str(ano), {})]],
              37.3, LARANJA_2, True, trk=-4.4)
        logo(s, 11.14, 0.19)
        fontes = res["fpa_fontes"]
        if len(fontes):
            barras(s, 0.57, 1.74, 9.15, 4.82, fontes.index, {"Receita": fontes.values}, [C_VERDE_REC],
                   tam=12.1, fmt_eixo=FMT_INT, gap=12, raio=0.07, rotulos="fora", eixo_topo=True)
        texto(s, centro(11.59, 3.4), 2.58, 3.4, ["Total de receitas", "no mês", brl(res["fpa_receita"])],
              26.7, ANIL, True, CENTRO, trk=-4.0)

    marca("secao_pot")
    # =============== 3. seção POT ===============
    secao(["Projeto POT II"], 5.27, [3.06])

    marca("pot_mes")
    # =============== 4. POT: despesa do mês ===============
    s = slide()
    titulo_pot(s)
    texto(s, 9.0, 0.05, 4.12, f"{mes_ext}/{aa}", 21.8, AZUL, True, DIR)
    a = res["area"]
    tem_proj = a["projetado"].notna().any() and pd.notna(res["projetado_total"])
    if tem_proj:
        legenda(s, 3.48, 2.07, [("Despesa projetada", C_CIANO), ("Despesa realizada", C_AZUL_ESC)], 15.1, 0.21)
        pct = res["realizado_total"] / res["projetado_total"] if res["projetado_total"] else 0
        texto(s, centro(3.84, 4.5), 2.33, 4.5, f"{pct:.0%}  realizado", 18.7, AZUL, alinhar=CENTRO)
        vals = [res["projetado_total"], res["realizado_total"]]
        barras(s, 0.36, 2.62, 6.31, 4.58, ["Despesa projetada", "Despesa realizada"], {"Valor": vals},
               [C_CIANO], vertical=True, tam=15.1, fmt_eixo=FMT_MI, gap=11, raio=0.136, rotulos="dentro",
               cor_dentro=[PRETO, BRANCO], cores_pontos=[C_CIANO, C_AZUL_ESC])
    else:
        legenda(s, 3.48, 2.07, [("Despesa realizada", C_AZUL_ESC)], 15.1, 0.21)
        barras(s, 0.36, 2.62, 6.31, 4.58, ["Despesa realizada"], {"Valor": [res["realizado_total"]]},
               [C_AZUL_ESC], vertical=True, tam=15.1, fmt_eixo=FMT_MI, gap=60, raio=0.136, rotulos="dentro")
    texto(s, centro(3.84, 6.0), 1.55, 6.0, f"Aditivo {ADITIVO}", 16, PRETO, True, CENTRO, trk=0)
    texto(s, centro(9.99, 5.0), 1.08, 5.0, "Despesa por rúbrica", 20, PRETO, True, CENTRO)
    texto(s, centro(9.99, 6.0), 1.5, 6.0, "Sem os pagamentos da conta de provisão", 11, PRETO, alinhar=CENTRO)
    nomes = ["Departamento Pessoal" if n == "Pessoal" else n for n in a["area"]]
    barras(s, 6.89, 1.81, 6.44, 5.41, nomes, {"Realizado": a["realizado"]}, [C_BARRA], tam=10.7,
           fmt_eixo=FMT_MI, gap=19, raio=0.107, rotulos="fora")

    if res["tem_orc"]:
        n, tot = res["n_mes_aditivo"], res["total_meses_aditivo"]
        qual = ("último mês" if n == tot else "penúltimo mês" if n == tot - 1 else f"{n}º mês") if n else mes_ext
        janela = res["meses_aditivo"]

        marca("pot_acum")
        # =============== 5. projetado x realizado acumulado ===============
        s = slide()
        titulo_pot(s, 0.21, 0.16, 24)
        logo(s, 11.14, 0.19)
        texto(s, centro(5.88, 9.0), 0.98, 9.0, f"Projetado X Realizado - {qual} do aditivo {ADITIVO}", 20.1,
              alinhar=CENTRO, trk=0)
        legenda(s, 5.88, 1.59, [("Projetado", C_BARRA), ("Realizado", C_AMARELO)], 13.4, 0.19)
        ac = res["acumulado"]
        nomes = ["Despesa de pessoal" if n_ == "Pessoal" else n_ for n_ in ac["area"]]
        barras(s, 0.21, 1.95, 11.4, 5.28, nomes, {"Projetado": ac["projetado"], "Realizado": ac["realizado"]},
               [C_BARRA, C_AMARELO], tam=13.4, fmt_eixo=FMT_MI, gap=40, raio=0.05, cor_dentro=[BRANCO, PRETO],
               pcts={1: list(ac["pct_realizado"])})

        marca("pot_mensal")
        # =============== 6. acompanhamento mensal ===============
        s = slide()
        titulo_pot(s, 0.0, -0.06)
        if janela:
            p0 = pd.Period(janela[0], "M")
            inicio = f"{MESES_EXT[p0.month - 1].lower()} /{str(p0.year)[2:]}"
            if ADITIVO_DIA_INICIO and ADITIVO_DIA_INICIO > 1:
                inicio = "2º quinzena de " + inicio
            periodo = f"{inicio} à {_rotulo(janela[-1])}"
        else:
            periodo = res["periodo_acum"]
        tit = f"Acompanhamento mensal - aditivo {ADITIVO} ({periodo})"
        texto(s, 0.2, 0.91, 12.93, tit, 22.7 if len(tit) <= 70 else 18.5, PRETO, True,
              CENTRO, trk=-2.8)
        legenda(s, 6.67, 2.10, [("Despesa do mês", C_VERMELHO), ("Saldo no mês", AZUL)], 14.4, 0.20)
        me = res["mensal"]
        if len(me):
            rot = [_rotulo(m) for m in me["mes"]]
            if ADITIVO_DIA_INICIO and janela and me["mes"].iloc[0] == janela[0]:
                rot[0] = f"{ADITIVO_DIA_INICIO} {rot[0]}"
            grafico_linha(s, 0.41, 2.45, 12.52, 4.04, rot,
                          {"Despesa do mês": me["despesa"], "Saldo no mês": me["saldo"]}, [C_VERMELHO, AZUL])

        marca("pot_insumos")
        # =============== 7. insumos projetado x realizado ===============
        s = slide()
        titulo_pot(s, 0.21, 0.16, 24)
        logo(s, 11.14, 0.19)
        texto(s, centro(5.0, 8.4), 0.81, 8.4,
              f"Comparativo do insumos - Projetado x Realizado - {qual} do aditivo {ADITIVO}", 16.1, PRETO, True,
              CENTRO, trk=0, entrelinha=1.39)
        legenda(s, 4.96, 1.61, [("Projetado", C_BARRA), ("Realizado", C_LILAS)], 10.7, 0.15)
        ins = res["insumos"].copy()
        ins["_o"] = [ORDEM_INSUMOS.index(i) if i in ORDEM_INSUMOS else 99 for i in ins["insumo"]]
        ins = ins.sort_values("_o", kind="stable")
        barras(s, 0.49, 1.85, 9.05, 4.28, ins["insumo"],
               {"Projetado": ins["projetado"], "Realizado": ins["realizado"]}, [C_BARRA, C_LILAS],
               tam=10.7, tam_rot=9.3, fmt_eixo=FMT_MIL, gap=45, raio=1.0, pcts={1: list(ins["pct_realizado"])})
        texto(s, 0.65, 6.23, 12.48, [[("OBS:", {"negrito": True}), (" (editar)", {})]], 18, alinhar=CENTRO, trk=0)

    marca("pot_cf")
    # =============== 8. custo por CF e gasto por curso ===============
    s = slide()
    titulo_pot(s, 0.0, -0.06)
    logo(s, 11.82, -0.05, 1.35, 0.90)
    texto(s, centro(3.46, 3.0), 0.86, 3.0, "Custo por CF", 14, PRETO, True, CENTRO, trk=0)
    cf = tabela_cf(res, somar_geral_em_glicerio)
    barras(s, 0.0, 1.12, 6.94, 5.98, cf["cf"], {"Custo": cf["valor"]}, [LARANJA_2], tam=9.3, fmt_eixo=FMT_MIL,
           gap=20, raio=0.08, rotulos="fora")
    texto(s, 7.94, 1.04, 5.3, "Nota: Dados abaixo por regime de caixa", 13.3, PRETO, True)
    texto(s, centro(9.67, 3.0), 1.55, 3.0, "Gasto por curso", 11.6, alinhar=CENTRO, trk=0)
    cu = res["curso"]
    barras(s, 7.09, 1.8, 5.18, 4.66, cu["curso"], {"Gasto": cu["valor"]}, [C_BARRA], tam=7.7,
           fmt_eixo=FMT_MIL, gap=20, raio=0.07)
    texto(s, 7.08, 6.58, 0.3, "•", 14.4)
    texto(s, 7.32, 6.58, 5.98, "(editar)", 14.4, alinhar=JUST)

    marca("pot_resc")
    # =============== 9. pagamentos da conta de provisão ===============
    # férias, 13º, rescisões e processos trabalhistas: pagos com dinheiro da conta de provisão (poupança),
    # por isso ficam fora do slide de despesa do mês. Os dois slides somados dão o gasto total com pessoal.
    s = slide()
    texto(s, 0.23, 0.21, 6.0, "POT Redenção", 37.3, LARANJA, True)
    texto(s, 0.23, 0.81, 6.0, f"{mes_abr}/ {ano}", 28, LARANJA)
    forma(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.25, 1.70, 5.0, 0.62, C_PILULA, [0.2])
    ini, _, fim = res["periodo_acum"].partition(" a ")
    per_resc = f"{ini[:3].lower()}./{ini[4:]} a {fim[:3].lower()}/{fim[4:]}" if fim else res["periodo_acum"]
    texto(s, 0.1, 1.75, 5.3, f"Pagamentos da conta de provisão ({per_resc})", 13.0, LARANJA_2, alinhar=CENTRO)
    texto(s, 0.1, 1.94, 5.3, brl(res["provisao_acum"]), 17.2, LARANJA_2, True, CENTRO)
    texto(s, 0.25, 2.45, 5.0, "OBS: Dados por regime de caixa", 13.3, PRETO, True)
    texto(s, centro(3.98, 7.0), 2.94, 7.0, "Pagamentos da conta de provisão - Série histórica", 16, PRETO, True,
          CENTRO, trk=0)
    rot, ser = serie_mensal(["POT II - pagto provisão"])
    if rot:
        barras(s, 0.0, 3.25, 7.96, 4.2, rot, ser, [C_RESC], vertical=True, tam=10.7, tam_rot=6.7, fmt_eixo=FMT_MIL,
               gap=10, raio=0.041, rotulos="fora", rot_cats=-45)
    texto(s, centro(10.5, 5.2), 0.98, 5.2, f"Pagamentos da provisão - {mes_ext} {aa}", 16, PRETO, True, CENTRO,
          trk=0)
    pm = res["provisao_mes"]
    barras(s, 7.96, 1.30, 5.11, 4.25, list(pm["tipo"]), {"Valor": list(pm["valor"])}, [C_ROXO], tam=10.7,
           fmt_eixo=FMT_MIL, gap=11, raio=0.127)
    pessoal = float(res["area"].loc[res["area"]["area"] == "Pessoal", "realizado"].iloc[0])
    texto(s, 8.1, 5.72, 5.0, [[("Departamento Pessoal (slide do mês): ", {}), (brl(pessoal), {"negrito": True})],
                              [("Pagamentos da conta de provisão: ", {}), (brl(res["pagto_provisao"]), {"negrito": True})],
                              [("Total com pessoal: ", {"negrito": True}),
                               (brl(pessoal + res["pagto_provisao"]), {"negrito": True})]],
          11.5, PRETO, trk=0, entrelinha=1.2)

    if res["tem_mov"]:
        marca("secao_fpa")
        # =============== 10. seção receitas e despesas próprias ===============
        secao([["RECEITAS E DESPESAS", "PRÓPRIAS"]], 3.43, [2.65], (11.14, 0.19))

        marca("fpa")
        # =============== 11. FPA próprio ===============
        s = slide()
        texto(s, 0.12, 0.61, 6.0, ["FPA PRÓPRIO", f"{mes_ext}/{ano}"], 37.3, AZUL, True)
        for xg, cor, valor, nome in ((8.77, AZUL, res["fpa_receita"], "Receita"),
                                     (10.95, LARANJA_2, res["fpa_despesa"], "Despesa")):
            forma(s, MSO_SHAPE.BLOCK_ARC, xg, 0.23, 2.12, 2.12, cor, [108.0, 0.0, 0.146])
            texto(s, xg, 0.80, 2.12, _br(valor), 15.3, PRETO, True, CENTRO)
            texto(s, xg - 0.2, 1.23, 2.52, [nome, mes_ext], 17.8, alinhar=CENTRO)
        texto(s, centro(6.29, 5.0), 2.13, 5.0, "Série histórica de receitas", 14.8, PRETO, True, CENTRO, trk=0)
        legenda(s, 6.25, 2.57, [("Receita", C_VERDE), ("Despesas", C_OURO)], 9.9, 0.14)
        rot, ser = serie_mensal(["FPA próprio - receita", "FPA próprio - despesa"])
        if rot:
            barras(s, 0.0, 2.8, 12.6, 4.1, rot, {"Receita": ser["FPA próprio - receita"],
                                                "Despesas": ser["FPA próprio - despesa"]},
                   [C_VERDE, C_OURO], vertical=True, tam=9.9, tam_rot=7.1, fmt_eixo=FMT_MIL, gap=27, raio=0.041,
                   rotulos="fora")
        texto(s, centro(5.77, 11.0), 6.87, 11.0,
              [[("Receitas:", {"negrito": True}),
                (" referem-se aos valores recebidos mensalmente provenientes de aluguéis e doações.",
                 {"fonte": FONTE_LIGHT, "trk": 0})],
               [("Despesas:", {"negrito": True}),
                (" corresponde aos gastos administrativos da fundação que não são financiados por projetos.",
                 {"fonte": FONTE_LIGHT, "trk": 0})]], 13.3, alinhar=CENTRO, entrelinha=1.14)

        marca("secao_qd")
        # =============== 12. seção Quebrada Digital ===============
        secao(["CF Geraldo Spínola", "Quebrada Digital"], 3.87, [1.71, 3.85])

        marca("qd")
        # =============== 13. Quebrada Digital ===============
        s = slide()
        texto(s, 0.23, 0.27, 13.1, f"FINANCEIRO - QUEBRADA DIGITAL - CF Geraldo Spinola - {mes_ext}/{ano}", 27,
              LARANJA, True)
        texto(s, centro(4.1, 4.0), 1.59, 4.0, f"Gastos {mes_abr.lower()}_{ano}", 12.1, PRETO, True, CENTRO, trk=0)
        qd = res["qd"]
        qd_graf = qd[qd != 0]  # como no slide de setembro: só as categorias com gasto
        if len(qd_graf):
            barras(s, 0.0, 1.85, 8.22, 4.11, qd_graf.index, {"Gastos": qd_graf.values}, [AZUL], tam=8.1,
                   fmt_eixo=FMT_MIL, gap=11, raio=0.093)
        desp_qd = float(qd.sum())
        for yb, valor, nome in ((2.26, desp_qd, "Despesa Total"), (4.22, res["qd_receita"], "Receita Total")):
            forma(s, MSO_SHAPE.OVAL, 9.67, yb, 2.68, 1.29, LARANJA_2)
            texto(s, 9.41, yb + 0.25, 3.2, [brl(valor), nome], 22.7, BRANCO, True, CENTRO)
        if desp_qd > res["qd_receita"]:
            texto(s, 9.01, 5.69, 4.3, ["*A diferença da receita para despesa,", "é pago pelo fundo da FPA - Alugueis"],
                  15.3, PRETO, True)
        texto(s, 0.10, 6.54, 13.0, [[("Receita:", {"negrito": True}),
                                    (" Refere-se ao recebimento da arrecadação do NFP.", {})]], 15)
        texto(s, 0.10, 6.98, 11.0, [[("Despesa", {"negrito": True}), (": (editar)", {})]], 15, alinhar=JUST)

    if res["tem_emenda"]:
        marca("secao_emenda")
        # =============== 14. seção Emenda ===============
        linhas = (["Projeto Emenda", "Parlamentar -", EMENDA_NOME] if EMENDA_NOME
                  else ["Projeto Emenda", "Parlamentar"])
        secao([linhas], 3.87, [1.71])

        marca("emenda")
        # =============== 15. Emenda parlamentar ===============
        s = slide()
        texto(s, 0.13, 0.05, 7.5, ["FINANCEIRO - EMENDA PARLAMENTAR -",
                                   [(mes_ext, {}), ("/", {"negrito": False}), (str(ano), {})]],
              27, LARANJA, True)
        meses_em = sorted(set(res.get("emenda_meses") or []))
        if meses_em:
            n_exec = (per - pd.Period(EMENDA_INICIO or meses_em[0], "M")).n + 1
            texto(s, 5.39, 0.51, 4.5, f"{n_exec}º mês de execução", 23.3, PRETO, True, trk=-3.8)
        tab = res["emenda_tab"]
        if tab is not None and len(tab):
            for xb, cor, valor, nome in ((3.65, C_AZUL_EMENDA, res["emenda_aporte"], "APORTE DO PROJETO"),
                                         (7.51, C_ROXO, res["emenda_realizado"], "REALIZADO")):
                forma(s, MSO_SHAPE.OVAL, xb, 1.08, 2.53, 1.01, cor)
                texto(s, xb - 0.2, 1.30, 2.93, [[(brl(valor), {"negrito": True})], nome], 16, BRANCO,
                      alinhar=CENTRO)
            if res["emenda_aporte"]:
                texto(s, centro(6.69, 1.4), 1.39, 1.4, f"{res['emenda_realizado'] / res['emenda_aporte']:.0%}",
                      19.6, PRETO, True, CENTRO)
            texto(s, centro(5.99, 4.0), 2.18, 4.0, "Emenda Parlamentar", 10.7, PRETO, True, CENTRO, trk=0)
            legenda(s, 5.99, 2.52, [("Previsto", AZUL), ("Realizado", C_ROXO)], 7.1, 0.08)
            barras(s, 2.36, 2.68, 7.28, 3.63, tab["rubrica"],
                   {"Previsto": tab["previsto"], "Realizado": tab["realizado"]}, [AZUL, C_ROXO], tam=7.1,
                   fmt_eixo=FMT_MIL, gap=22, raio=0.04, pcts={1: list(tab["pct_realizado"])})
        else:
            em = res["emenda"]
            if len(em):
                texto(s, centro(5.99, 4.0), 2.18, 4.0, "Emenda Parlamentar", 10.7, PRETO, True, CENTRO, trk=0)
                legenda(s, 5.99, 2.52, [("Realizado", C_ROXO)], 7.1, 0.08)
                barras(s, 2.36, 2.68, 7.28, 3.63, em.index, {"Realizado": em.values}, [C_ROXO], tam=7.1,
                       fmt_eixo=FMT_MIL, gap=22, raio=0.04)
        if res["emenda_bolsas"]:
            texto(s, 2.4, 6.8, 9.0, f"NOTA: Neste mês de {mes_ext.lower()}, houve o pagamento de "
                                    f"{res['emenda_bolsas']} bolsas para os alunos.", 12, PRETO, True)

    if slides is not None:
        _filtrar_slides(prs, marcas, set(slides))
    if not len(prs.slides):
        return b""
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _filtrar_slides(prs, marcas, escolhidos):
    """Tira do deck os blocos de slides que não foram escolhidos."""
    def fica(chave):
        if chave in SECOES_SLIDES:
            return "secoes" in escolhidos and any(c in escolhidos for c in SECOES_SLIDES[chave])
        return chave in escolhidos
    total = len(prs.slides)
    fora = set()
    for i, (chave, ini) in enumerate(marcas):
        fim = marcas[i + 1][1] if i + 1 < len(marcas) else total
        if not fica(chave):
            fora.update(range(ini, fim))
    lista = prs.slides._sldIdLst
    for idx in sorted(fora, reverse=True):
        sld = lista[idx]
        prs.part.drop_rel(sld.rId)
        lista.remove(sld)


# ----------------------------------------------------------------------------
# Interface (Streamlit) e linha de comando
# ----------------------------------------------------------------------------
AZUL_FPA, LARANJA_FPA = "0074BC", "F15A22"  # cores do logo e do site da FPA (interface web)


def _logo_html():
    """Logo como <img> embutido, sem a margem transparente do PNG e sem o Streamlit reduzir a imagem."""
    if not os.path.exists(LOGO_FPA):
        return ""
    import base64
    from PIL import Image
    im = Image.open(LOGO_FPA)
    caixa = im.getchannel("A").getbbox() if "A" in im.getbands() else None
    buf = io.BytesIO()
    (im.crop(caixa) if caixa else im).save(buf, format="PNG")
    return (f'<img src="data:image/png;base64,{base64.b64encode(buf.getvalue()).decode()}" '
            'alt="Fundação Porta Aberta">')


def _md(txt):
    """Escapa o "$": dois "R$" no mesmo texto viram fórmula no Streamlit."""
    return str(txt).replace("$", "\\$")


def _compacto(v):
    """1023993.35 -> 'R$ 1,02 mi'; 70798.7 -> 'R$ 70,8 mil'."""
    if v is None or pd.isna(v):
        return "—"
    if abs(v) >= 1e6:
        return "R$ " + f"{v / 1e6:.2f}".replace(".", ",") + " mi"
    if abs(v) >= 1e3:
        return "R$ " + f"{v / 1e3:.1f}".replace(".", ",") + " mil"
    return brl(v)


def interface():
    import streamlit as st

    tem_logo = os.path.exists(LOGO_FPA)
    st.set_page_config(page_title="Indicadores financeiros | Fundação Porta Aberta",
                       page_icon=LOGO_FPA if tem_logo else "📊", layout="wide",
                       initial_sidebar_state="auto")
    st.html(f"""<style>
        .block-container {{ max-width:1200px; padding-top:2rem; }}
        .fpa-topo {{ display:flex; align-items:center; gap:1.75rem; flex-wrap:wrap; }}
        .fpa-topo img {{ width:200px; max-width:50vw; height:auto; display:block; }}
        .fpa-titulo {{ font-size:2.1rem; font-weight:600; color:#1F1F1F; margin:0; line-height:1.1;
                       letter-spacing:-.01em; }}
        .fpa-sub {{ color:#5F5F5F; font-size:.95rem; margin:.35rem 0 0 0; }}
        .fpa-vazio {{ margin-top:1.5rem; padding:1.5rem 1.75rem; border:1px dashed #D6D6D6; border-radius:.75rem;
                      color:#3A3A3A; }}
        .fpa-vazio b {{ color:#1F1F1F; }}
        .fpa-vazio p {{ margin:.25rem 0; }}
        .fpa-mes {{ font-size:1.6rem; font-weight:600; color:#1F1F1F; margin:0; line-height:1.2; }}
        .fpa-mes-sub {{ color:#5F5F5F; font-size:.9rem; margin:.2rem 0 0 0; }}
        .fpa-secao {{ font-size:.75rem; font-weight:600; letter-spacing:.08em; text-transform:uppercase;
                      color:#{AZUL_FPA}; margin:.75rem 0 .25rem 0; }}
        .fpa-rodape {{ margin-top:3.5rem; padding-top:1rem; border-top:1px solid #ECECEC;
                       color:#5F5F5F; font-size:.8rem; }}
        .fpa-rodape a {{ color:#{AZUL_FPA}; text-decoration:none; font-weight:600; }}
        /* textos fixos do Streamlit em inglês ("200MB per file") */
        [data-testid="stFileUploaderDropzoneInstructions"] span {{ display:none; }}
        [data-testid="stFileUploaderDropzoneInstructions"] > div::after {{
            content:"ou arraste aqui"; color:#6B6B6B; font-size:.85rem; }}
        [data-testid="stMetricValue"] {{ font-size:1.6rem; }}  /* "R$ 50,3 mil" inteiro no cartão */
        /* no celular, a barra do topo do Streamlit cobria o logo */
        @media (max-width: 640px) {{ .block-container {{ padding-top:4.5rem; }} .fpa-topo {{ gap:1rem; }} .fpa-topo img {{ width:160px; }}
                                     .fpa-titulo {{ font-size:1.7rem; }} }}
        </style>""")
    st.html(f"""<div class="fpa-topo">{_logo_html()}<div>
        <p class="fpa-titulo">Indicadores financeiros</p>
        <p class="fpa-sub">Relatórios do OngSys → planilha resumida e slides do mês.</p></div></div>""")

    def rodape():
        st.html('<div class="fpa-rodape"><a href="https://www.portaaberta.org.br/" target="_blank">'
                'Fundação Porta Aberta</a> · Os arquivos são processados na memória e não ficam salvos.</div>')

    # senha opcional: defina "senha" nos Secrets do Streamlit para proteger o app
    try:
        senha = st.secrets.get("senha")
    except Exception:
        senha = None
    if senha:
        digitada = st.sidebar.text_input("Senha", type="password")
        if digitada != senha:
            if digitada:
                st.error("Senha incorreta.")
            else:
                st.info("Digite a senha na barra lateral para continuar.")
            rodape()
            st.stop()

    # ---------------- barra lateral: arquivos ----------------
    sb = st.sidebar
    sb.header("Arquivos")
    sb.html('<p class="fpa-secao">Obrigatórios</p>')
    fin_arqs = sb.file_uploader(
        "Relatório financeiro (OngSys)", type=["xls", "xlsx"], accept_multiple_files=True,
        help="Exportado do OngSys, original ou editado. Pode enviar vários meses de uma vez.")
    mapa_arqs = sb.file_uploader(
        "Mapeamento de rubricas", type=["csv", "xlsx", "xls"], accept_multiple_files=True,
        help="Uma ou mais Estruturas (colunas Projeto, Rubrica e Grupo). O Grupo define a área de cada despesa.")
    sb.html('<p class="fpa-secao">Opcionais</p>')
    orc_arq = sb.file_uploader(
        "Orçamento POT", type=["xls", "xlsx"],
        help="Libera o projetado x realizado do mês e acumulado, o acompanhamento mensal e os insumos. Para "
             "informar o realizado de um mês anterior, inclua uma coluna 'Realizado mês/ano' (ex.: "
             "'Realizado out/26').")
    mapa_orc_arqs = sb.file_uploader(
        "Estrutura do orçamento POT", type=["csv", "xlsx", "xls"], accept_multiple_files=True,
        help="Mapeamento usado no orçamento. Se não enviar, usa o mapeamento de rubricas.")
    mov_arqs = sb.file_uploader(
        "Movimentação detalhada", type=["xls", "xlsx"], accept_multiple_files=True,
        help="Libera os slides de FPA próprio, Quebrada Digital e Emenda.")
    orc_em_arq = sb.file_uploader(
        "Orçamento da Emenda", type=["xls", "xlsx"], help="Libera o previsto x realizado da Emenda parlamentar.")
    with sb.expander("Opções"):
        geral = st.checkbox("Somar o CF '1 - GERAL' em Glicério", value=True,
                            help="Como no slide de agosto.")
        hist_arq = st.file_uploader(
            "Planilha resumida do mês anterior", type=["xlsx"],
            help="Gerada por este app no mês anterior. Continua as séries e os acumulados.")
    with sb.expander("Avançado"):
        slides_escolhidos = st.pills(
            "Slides do deck", list(SLIDES), format_func=SLIDES.get, selection_mode="multi",
            default=list(SLIDES), key="slides",
            help="Desmarque os slides que não devem ir para o deck. Alguns só saem com o arquivo opcional: "
                 "**Receitas totais**, **FPA próprio** e **Quebrada Digital** precisam da movimentação "
                 "detalhada; **POT: acumulado**, **mensal** e **insumos** precisam do Orçamento POT. "
                 "As capas de seção acompanham o conteúdo de cada seção.")
        st.button("Marcar todos", icon=":material/select_all:", type="tertiary",
                  on_click=lambda: st.session_state.update(slides=list(SLIDES)))

    if not fin_arqs or not mapa_arqs:
        st.html("""<div class="fpa-vazio">
            <p><b>Para começar</b>, envie na barra lateral o <b>relatório financeiro</b> e o
            <b>mapeamento de rubricas</b>.<br><span style="color:#6B6B6B;font-size:.9rem">No celular, abra a barra lateral pelo botão » no canto superior esquerdo.</span></p>
            <p>Os outros arquivos são opcionais e liberam mais slides.</p></div>""")
        rodape()
        st.stop()

    # ---------------- processamento ----------------
    import hashlib
    par = lambda arqs: [(a.getvalue(), a.name) for a in arqs]
    # o resultado fica guardado só nesta sessão: trocar slides ou baixar não reprocessa os arquivos
    h = hashlib.sha256(str(geral).encode())
    for a in [*fin_arqs, *mapa_arqs, *(mov_arqs or []), *(mapa_orc_arqs or []), orc_arq, orc_em_arq, hist_arq]:
        h.update(b"|" + (a.name.encode() + b":" + a.getvalue() if a is not None else b"-"))
    chave = h.hexdigest()
    try:
        if st.session_state.get("_proc", (None,))[0] != chave:
            st.session_state.pop("_proc", None)
            with st.spinner("Processando os arquivos…"):
                mapa = ler_mapas(par(mapa_arqs))
                fin, info = ler_relatorios(par(fin_arqs), mapa)
                mov = ler_movimentacoes(par(mov_arqs or []), mapa)
                orc = ler_orcamento(orc_arq.getvalue(), orc_arq.name) if orc_arq else None
                orc_em = ler_orcamento(orc_em_arq.getvalue(), orc_em_arq.name) if orc_em_arq else None
                hist = ler_historico(hist_arq.getvalue()) if hist_arq else None
                mapa_orc = ler_mapas(par(mapa_orc_arqs)) if mapa_orc_arqs else None
                res = processar(fin, mapa, mov, orc, orc_em, hist, info, mapa_orc)
                st.session_state["_proc"] = (chave, res, gerar_xlsx(res, geral), len(mapa),
                                             sorted(fin["mes"].unique()))
        _, res, xlsx, n_mapa, meses_rel = st.session_state["_proc"]
        pptx = None
        if slides_escolhidos:
            sel = tuple(slides_escolhidos)
            if st.session_state.get("_deck", (None, None))[:2] != (chave, sel):
                with st.spinner("Montando os slides…"):
                    st.session_state["_deck"] = (chave, sel, gerar_pptx(res, geral, sel))
            pptx = st.session_state["_deck"][2]
    except Exception as e:
        st.error(f"Não consegui processar os arquivos: {e}")
        rodape()
        st.stop()

    # ---------------- resultado ----------------
    st.space("small")
    c_mes, c_b1, c_b2 = st.columns([2, 1, 1], vertical_alignment="center")
    c_mes.html(f'<p class="fpa-mes">{res["mes_extenso"]}</p><p class="fpa-mes-sub">Mês de referência · '
               f'relatórios de {", ".join(_rotulo(m) for m in meses_rel)}</p>')
    c_b1.download_button("Planilha resumida", xlsx, type="primary", icon=":material/table_chart:", on_click="ignore",
                         width="stretch", file_name=f"indicadores_resumo_{res['mes_key']}.xlsx",
                         mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if pptx:
        c_b2.download_button("Slides", pptx, type="primary", icon=":material/slideshow:", on_click="ignore",
                             width="stretch", file_name=f"indicadores_slides_{res['mes_key']}.pptx",
                             mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    else:
        c_b2.button("Slides", icon=":material/slideshow:", width="stretch", disabled=True,
                    help="Nenhum slide selecionado em Avançado." if pptx is None else
                    "Os slides selecionados em Avançado dependem de arquivos opcionais que não foram enviados.")

    # indicadores de destaque
    proj = res["projetado_total"]
    tem_proj = pd.notna(proj) and proj > 0
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Despesa realizada", _compacto(res["realizado_total"]), border=True,
              help=_md(f"POT II, 6 áreas: {brl(res['realizado_total'])}"))
    k2.metric("Despesa projetada", _compacto(proj) if tem_proj else "—", border=True,
              help=_md(f"Orçamento POT do mês: {brl(proj)}") if tem_proj else "Envie o Orçamento POT.")
    k3.metric("Execução do projetado",
              f"{res['realizado_total'] / proj:.0%}".replace(".", ",") if tem_proj else "—", border=True,
              help="Despesa realizada ÷ projetada no mês." if tem_proj else "Envie o Orçamento POT.")
    k4.metric("Conta de provisão", _compacto(res["pagto_provisao"]), border=True,
              help=_md(f"Férias, 13º, rescisões e processos trabalhistas pagos com a conta de provisão: "
                       f"{brl(res['pagto_provisao'])}. Ficam fora da despesa realizada. "
                       f"Acumulado {res['periodo_acum']}: {brl(res['provisao_acum'])}"))

    for nota in res["notas"]:
        st.info(_md(nota))

    # avisos que pedem ação (os só informativos ficam de fora)
    avisos = [a for a in res["avisos"] if not a.startswith("Relatórios financeiros com")]
    if not res["tem_mov"]:
        avisos.append("Sem a movimentação detalhada do mês: os slides de FPA próprio e Quebrada Digital "
                      "não foram gerados.")
    avisos = [_md(a) for a in avisos]
    if avisos:
        st.warning(avisos[0] if len(avisos) == 1 else "\n".join(f"- {a}" for a in avisos),
                   icon=":material/warning:")

    # verificações essenciais
    sem_grupo = float(res["nao_mapeadas"]["valor"].sum()) if len(res["nao_mapeadas"]) else 0.0
    checks = [("Despesas com rubrica sem grupo no mapeamento", sem_grupo == 0,
               "nenhuma" if sem_grupo == 0 else f"{brl(sem_grupo)} (ver Pendências)"),
              ("CF '1 - GERAL' sem rateio", res["cf_geral"] == 0,
               "nada pendente" if res["cf_geral"] == 0 else brl(res["cf_geral"]))]
    if res["tem_orc"]:
        orc_sem = float(res["orc_pendencias"]["total"].sum())
        n_tot = len(res["meses_aditivo"])
        n_ok = n_tot - len(res["meses_sem_dados"])
        checks += [("Rubricas do orçamento sem grupo", orc_sem == 0,
                    "nenhuma" if orc_sem == 0 else f"{brl(orc_sem)} (ver Pendências)"),
                   ("Meses do aditivo com dados", n_ok == n_tot, f"{n_ok} de {n_tot}")]
    n_alertas = sum(not ok for _, ok, _ in checks)
    n_pend = len(res["nao_mapeadas"]) + (len(res["orc_pendencias"]) if res["tem_orc"] else 0)

    st.space("small")
    t_graf, t_verif, t_pend = st.tabs([
        "Visão geral",
        "Verificações" + (f" · {n_alertas} alerta{'s' if n_alertas > 1 else ''}" if n_alertas else ""),
        "Pendências" + (f" · {n_pend}" if n_pend else "")])

    with t_graf:
        g1, g2 = st.columns(2, gap="large")
        series = {"realizado": "Realizado"} | ({"projetado": "Projetado"} if res["tem_orc"] else {})
        g1.markdown("**Despesa por área**")
        g1.altair_chart(_grafico_barras(res["area"], "area", series), width="stretch")
        g2.markdown("**Custo por CF**")
        g2.altair_chart(_grafico_barras(tabela_cf(res, geral), "cf", {"valor": "Custo"}), width="stretch")
        g3, g4 = st.columns(2, gap="large")
        g3.markdown("**Gasto por curso**")
        g3.altair_chart(_grafico_barras(res["curso"], "curso", {"valor": "Gasto"}), width="stretch")
        g4.markdown("**Pagamentos da conta de provisão**")
        rh = res["provisao_mes"]
        g4.altair_chart(_grafico_barras(rh, "tipo", {"valor": "Valor"}), width="stretch")

    with t_verif:
        for nome, ok, det in checks:
            icone = ":green[:material/check_circle:]" if ok else ":orange[:material/error:]"
            st.markdown(f"{icone} **{nome}** — {_md(det)}")
        with st.expander("Detalhes técnicos"):
            v = res["verificacoes"].copy()
            v["valor"] = _valores_verificacao(v)
            st.table(v.rename(columns={"item": "Item", "valor": "Valor", "observação": "Observação"})
                     .set_index("Item"))
            st.caption(f"Mapeamento aplicado: {', '.join(a.name for a in mapa_arqs)} ({n_mapa} rubricas).")

    with t_pend:
        if not n_pend:
            st.markdown(":green[:material/check_circle:] Nenhuma pendência: todas as rubricas têm grupo no "
                        "mapeamento.")
        if len(res["nao_mapeadas"]):
            st.markdown("**Despesas com rubrica sem grupo** — não entram nas 6 áreas. "
                        "Inclua o grupo na planilha de mapeamento.")
            st.dataframe(res["nao_mapeadas"], hide_index=True, width="stretch")
        if res["tem_orc"] and len(res["orc_pendencias"]):
            st.markdown("**Rubricas do orçamento sem grupo** — ficam fora do projetado.")
            st.dataframe(res["orc_pendencias"], hide_index=True, width="stretch")
    rodape()


def _grafico_barras(df, cat, series):
    """Barras horizontais da pré-visualização: categorias na ordem da tabela, eixo e dica no formato
    brasileiro (1.234.567) e cores da FPA. series = {coluna: nome na legenda}."""
    import altair as alt
    longo = (df[[cat] + list(series)].melt(id_vars=[cat], var_name="serie", value_name="_v")
             .rename(columns={"_v": "valor"}))
    longo["serie"] = longo["serie"].map(series)
    longo["valor"] = longo["valor"].fillna(0.0)
    longo["valor_br"] = longo["valor"].map(brl)
    nomes = list(series.values())
    cores = [f"#{AZUL_FPA}", f"#{LARANJA_FPA}"][:len(nomes)]
    eixo_br = "replace(replace(replace(format(datum.value, ',.0f'), ',', '#'), '.', ','), '#', '.')"
    enc = dict(
        y=alt.Y(f"{cat}:N", sort=list(df[cat]), title=None, axis=alt.Axis(labelLimit=140)),
        x=alt.X("valor:Q", title=None, axis=alt.Axis(labelExpr=eixo_br, tickCount=4, grid=True)),
        color=alt.Color("serie:N", scale=alt.Scale(domain=nomes, range=cores), title=None,
                        legend=alt.Legend(orient="bottom") if len(nomes) > 1 else None),
        tooltip=[alt.Tooltip(f"{cat}:N", title=""), alt.Tooltip("serie:N", title=""),
                 alt.Tooltip("valor_br:N", title="Valor")])
    if len(nomes) > 1:
        enc["yOffset"] = alt.YOffset("serie:N", sort=nomes)
    return (alt.Chart(longo).mark_bar(cornerRadiusEnd=3).encode(**enc)
            .properties(height=max(220, 28 * len(df) * len(nomes))))


def _valores_verificacao(v):
    """Coluna 'valor' das verificações no formato brasileiro (contagens sem casas decimais)."""
    inteiro = v["item"].str.contains(r"^Linhas|^Meses|\(linhas\)")
    return [f"{x:,.0f}".replace(",", ".") if i else _br(x) for x, i in zip(v["valor"], inteiro)]


def cli(args):
    if not args or args[0] in ("-h", "--help"):
        print(__doc__)
        return
    flags_validas = ("--mapa", "--mapa-orc", "--mov", "--orcamento", "--orc-emenda", "--hist", "--slides")
    pos, flags = [], {}
    i = 0
    while i < len(args):
        a = args[i]
        if a.startswith("--"):
            if a not in flags_validas:
                sys.exit(f"Erro: opção desconhecida {a}. Opções: {', '.join(flags_validas)}.")
            if i + 1 >= len(args):
                sys.exit(f"Erro: faltou o arquivo depois de {a}.")
            flags.setdefault(a, []).append(args[i + 1])
            i += 2
        else:
            pos.append(a)
            i += 1

    def abrir(p):
        try:
            with open(p, "rb") as f:
                return f.read(), os.path.basename(p)
        except OSError:
            sys.exit(f"Erro: não encontrei o arquivo {p}.")

    if not flags.get("--mapa"):
        sys.exit("Erro: informe a planilha de mapeamento de rubricas com --mapa arquivo.xlsx.")
    slides = None
    if "--slides" in flags:
        slides = [c.strip() for c in flags["--slides"][-1].split(",") if c.strip()]
        desconhecidos = [c for c in slides if c not in SLIDES]
        if desconhecidos:
            sys.exit(f"Erro: slide desconhecido {', '.join(desconhecidos)}. Opções: {', '.join(SLIDES)}.")
    try:
        _cli_processar(pos, flags, abrir, slides)
    except ValueError as e:
        sys.exit(f"Erro: {e}")


def _cli_processar(pos, flags, abrir, slides):
    mapa = ler_mapas([abrir(p) for p in flags["--mapa"]])
    fin, info = ler_relatorios([abrir(p) for p in pos], mapa)
    mov = ler_movimentacoes([abrir(p) for p in flags.get("--mov", [])], mapa)
    orc = ler_orcamento(*abrir(flags["--orcamento"][-1])) if "--orcamento" in flags else None
    orc_em = ler_orcamento(*abrir(flags["--orc-emenda"][-1])) if "--orc-emenda" in flags else None
    hist = ler_historico(abrir(flags["--hist"][-1])[0]) if "--hist" in flags else None
    mapa_orc = ler_mapas([abrir(p) for p in flags["--mapa-orc"]]) if "--mapa-orc" in flags else None
    res = processar(fin, mapa, mov, orc, orc_em, hist, info, mapa_orc)
    v = res["verificacoes"].copy()
    v["valor"] = _valores_verificacao(v)
    print(v.to_string(index=False))
    for nota in res["notas"]:
        print("INFO:", nota)
    for aviso in res["avisos"]:
        print("ATENÇÃO:", aviso)
    nomes = (f"indicadores_resumo_{res['mes_key']}.xlsx", f"indicadores_slides_{res['mes_key']}.pptx")
    with open(nomes[0], "wb") as f:
        f.write(gerar_xlsx(res))
    pptx = gerar_pptx(res, slides=slides)
    if not pptx:
        print("Gerado:", nomes[0])
        sys.exit("Erro: os slides escolhidos dependem de arquivos opcionais que não foram enviados.")
    with open(nomes[1], "wb") as f:
        f.write(pptx)
    print("Gerados:", *nomes)


def _no_streamlit():
    try:
        from streamlit.runtime import exists
        return exists()
    except ImportError:
        return False


if __name__ == "__main__":
    if _no_streamlit():   # streamlit run app_indicadores.py
        interface()
    else:                 # python app_indicadores.py ...
        cli(sys.argv[1:])
