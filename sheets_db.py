from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

TZ_BR = ZoneInfo("America/Sao_Paulo")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

COLUNAS_INSUMOS = [
    "Codigo",
    "Insumo",
    "Categoria",
    "Fornecedor",
    "Unidade_Estoque",
    "Peso_Unitario_Kg",
    "Estoque_Atual",
    "Estoque_Minimo",
    "Estoque_Ideal",
    "Custo_Unitario_Ref",
]

COLUNAS_CARDAPIO_CUSTOS = [
    "Codigo_Item",
    "Item_Cardapio",
    "Categoria_Venda",
    "Preco_Venda",
    "Custo_Unitario_Gravado",
    "Lucro_Unitario_Gravado",
    "Margem_Percentual",
    "Ultima_Atualizacao",
]

COLUNAS_GASTOS_AVULSOS = [
    "Data",
    "Semana_Seg_Dom",
    "Mes_Ref",
    "Descricao",
    "Categoria_Gasto",
    "Qtd_Comprada",
    "Unidade_Medida",
    "Valor_Total",
    "Custo_Por_Unidade",
    "Observacao",
]

DIAS_SEMANA_PT = [
    "Segunda",
    "Terça",
    "Quarta",
    "Quinta",
    "Sexta",
    "Sábado",
    "Domingo",
]

PRECOS_CARDAPIO: dict[str, float] = {
    "L01": 15.00,
    "L02": 18.00,
    "L03": 22.00,
    "L04": 25.00,
    "L05": 20.00,
    "L06": 35.00,
    "L07": 23.00,
    "L08": 17.00,
    "CS01": 45.00,
    "CS02": 48.00,
    "CS03": 52.00,
    "CS04": 55.00,
    "CS05": 50.00,
    "CS06": 65.00,
    "CS07": 53.00,
    "CS08": 47.00,
    "CC01": 60.00,
    "CC02": 66.00,
    "CC03": 74.00,
    "CC04": 80.00,
    "CC05": 70.00,
    "CC06": 100.00,
    "CC07": 76.00,
    "CC08": 64.00,
    "CK01": 20.00,
    "P01": 7.00,
    "B01": 15.00,
    "B02": 10.00,
    "B03": 13.00,
    "B04": 9.00,
    "B05": 10.00,
    "B06": 7.00,
    "B07": 3.00,
    "B08": 5.00,
    "B09": 6.00,
}


def formatar_brl(valor: float) -> str:
    negativo = valor < 0
    texto = f"{abs(valor):,.2f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"-R$ {texto}" if negativo else f"R$ {texto}"


def agora_brasilia() -> datetime:
    return datetime.now(TZ_BR)


def calcular_fds_referencia(dt: datetime | date | None = None) -> str:
    if dt is None:
        d = agora_brasilia().date()
    elif isinstance(dt, datetime):
        d = dt.date()
    else:
        d = dt
    dias_desde_sexta = (d.weekday() - 4) % 7
    sexta = d - timedelta(days=dias_desde_sexta)
    domingo = sexta + timedelta(days=2)
    return f"FDS {sexta.strftime('%d/%m')} a {domingo.strftime('%d/%m/%Y')}"


def calcular_semana_seg_dom(dt: datetime | date | None = None) -> str:
    if dt is None:
        d = agora_brasilia().date()
    elif isinstance(dt, datetime):
        d = dt.date()
    else:
        d = dt
    segunda = d - timedelta(days=d.weekday())
    domingo = segunda + timedelta(days=6)
    return f"Sem {segunda.strftime('%d/%m')} a {domingo.strftime('%d/%m/%Y')}"


def calcular_mes_ref(dt: datetime | date | None = None) -> str:
    if dt is None:
        d = agora_brasilia().date()
    elif isinstance(dt, datetime):
        d = dt.date()
    else:
        d = dt
    return d.strftime("%m/%Y")


def chave_ordenacao_fds(periodo_str: str) -> datetime:
    try:
        parte_final = str(periodo_str).strip().split(" a ")[-1].strip()
        return datetime.strptime(parte_final, "%d/%m/%Y")
    except Exception:
        return datetime.min


def extrair_data_registro(valor_data_hora: str) -> date | None:
    txt = str(valor_data_hora or "").strip()
    if not txt:
        return None
    parte_data = txt.split(" ")[0].strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(parte_data, fmt).date()
        except ValueError:
            continue
    return None


def to_float(valor) -> float:
    if valor is None or valor == "":
        return 0.0
    if isinstance(valor, (int, float)):
        if pd.isna(valor):
            return 0.0
        return float(valor)
    texto = (
        str(valor)
        .replace("R$", "")
        .replace("%", "")
        .strip()
    )
    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    else:
        texto = texto.replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def gerar_proximo_codigo_insumo(df_insumos: pd.DataFrame) -> str:
    maior = 0
    if not df_insumos.empty and "Codigo" in df_insumos.columns:
        for cod in df_insumos["Codigo"].astype(str):
            cod_limpo = cod.strip().upper()
            if cod_limpo.startswith("INS") and cod_limpo[3:].isdigit():
                maior = max(maior, int(cod_limpo[3:]))
    return f"INS{maior + 1:02d}"


def obter_tabela_precos_e_custos(
    df_fichas: pd.DataFrame | None = None,
    df_custos: pd.DataFrame | None = None,
) -> tuple[dict[str, float], dict[str, float]]:
    precos = dict(PRECOS_CARDAPIO)
    custos: dict[str, float] = {}

    if (
        df_fichas is not None
        and not df_fichas.empty
        and "Preco_Venda" in df_fichas.columns
        and "Codigo_Item" in df_fichas.columns
    ):
        for _, row in df_fichas[["Codigo_Item", "Preco_Venda"]].drop_duplicates().iterrows():
            cod = str(row["Codigo_Item"]).strip()
            val = to_float(row["Preco_Venda"])
            if cod and val > 0:
                precos[cod] = val

    if df_custos is not None and not df_custos.empty and "Codigo_Item" in df_custos.columns:
        for _, row in df_custos.iterrows():
            cod = str(row["Codigo_Item"]).strip()
            if not cod:
                continue
            if "Preco_Venda" in df_custos.columns:
                pv = to_float(row["Preco_Venda"])
                if pv > 0:
                    precos[cod] = pv
            if "Custo_Unitario_Gravado" in df_custos.columns:
                custos[cod] = round(to_float(row["Custo_Unitario_Gravado"]), 4)

    return precos, custos


def obter_tabela_precos(
    df_fichas: pd.DataFrame | None = None,
    df_custos: pd.DataFrame | None = None,
) -> dict[str, float]:
    precos, _ = obter_tabela_precos_e_custos(df_fichas, df_custos)
    return precos


@st.cache_resource
def conectar_planilha():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    return client.open_by_key(st.secrets["SPREADSHEET_ID"])


def _ler_aba_sem_cache(nome_aba: str) -> pd.DataFrame:
    sh = conectar_planilha()
    try:
        ws = sh.worksheet(nome_aba)
    except Exception:
        return pd.DataFrame()
    valores = ws.get_all_values()
    if not valores:
        return pd.DataFrame()
    cabecalho = valores[0]
    if len(valores) == 1:
        return pd.DataFrame(columns=cabecalho)
    linhas = [
        row + [""] * (len(cabecalho) - len(row))
        for row in valores[1:]
    ]
    return pd.DataFrame(linhas, columns=cabecalho)


@st.cache_data(ttl=60)
def carregar_aba(nome_aba: str) -> pd.DataFrame:
    return _ler_aba_sem_cache(nome_aba)


def limpar_cache():
    carregar_aba.clear()


def registrar_vendas_e_baixar_estoque(
    itens_vendidos: list[dict],
    observacao: str = "",
    data_lancamento: date | None = None,
) -> dict:
    df_fichas = _ler_aba_sem_cache("Cardapio_Fichas")
    df_insumos = _ler_aba_sem_cache("Insumos")

    if df_fichas.empty or df_insumos.empty:
        raise ValueError("As abas 'Cardapio_Fichas' e 'Insumos' precisam estar preenchidas.")

    df_fichas["Qtd_Insumo"] = [to_float(v) for v in df_fichas["Qtd_Insumo"]]
    df_insumos["Estoque_Atual"] = [to_float(v) for v in df_insumos["Estoque_Atual"]]

    agora = agora_brasilia()
    data_base = data_lancamento if data_lancamento is not None else agora.date()
    data_hora_str = f"{data_base.strftime('%d/%m/%Y')} {agora.strftime('%H:%M:%S')}"
    fds_ref = calcular_fds_referencia(data_base)

    linhas_vendas = []
    consumo_por_insumo: dict[str, float] = {}

    for item in itens_vendidos:
        cod_item = str(item["Codigo_Item"]).strip()
        nome_item = str(item["Item_Cardapio"]).strip()
        qtd_vendida = to_float(item["Qtd_Vendida"])

        if qtd_vendida <= 0:
            continue

        linhas_vendas.append(
            [data_hora_str, fds_ref, cod_item, nome_item, qtd_vendida, observacao.strip()]
        )

        receita = df_fichas[df_fichas["Codigo_Item"].astype(str).str.strip() == cod_item]
        for _, comp in receita.iterrows():
            cod_ins = str(comp["Codigo_Insumo"]).strip()
            qtd_unit = to_float(comp["Qtd_Insumo"])
            consumo_por_insumo[cod_ins] = consumo_por_insumo.get(cod_ins, 0.0) + (
                qtd_vendida * qtd_unit
            )

    if not linhas_vendas:
        raise ValueError("Nenhuma quantidade maior que zero foi informada.")

    sh = conectar_planilha()
    ws_vendas = sh.worksheet("Historico_Vendas")
    ws_insumos = sh.worksheet("Insumos")

    ws_vendas.append_rows(linhas_vendas, value_input_option="RAW")

    cabecalho = ws_insumos.row_values(1)
    col_estoque = cabecalho.index("Estoque_Atual") + 1
    df_insumos["Codigo_Str"] = df_insumos["Codigo"].astype(str).str.strip()

    celulas_atualizar = []
    for idx, row in df_insumos.iterrows():
        cod_ins = row["Codigo_Str"]
        if cod_ins in consumo_por_insumo:
            novo_saldo = round(max(0.0, row["Estoque_Atual"] - consumo_por_insumo[cod_ins]), 3)
            linha_planilha = idx + 2
            celulas_atualizar.append(
                gspread.Cell(row=linha_planilha, col=col_estoque, value=novo_saldo)
            )

    if celulas_atualizar:
        ws_insumos.update_cells(celulas_atualizar, value_input_option="RAW")

    limpar_cache()
    return consumo_por_insumo


def registrar_gasto_avulso(
    data_gasto: date,
    descricao: str,
    categoria_gasto: str,
    qtd_comprada: float,
    unidade_medida: str,
    valor_total: float,
    observacao: str = "",
) -> float:
    desc = descricao.strip()
    if not desc:
        raise ValueError("Informe a descrição do gasto ou insumo menor.")
    if valor_total <= 0:
        raise ValueError("O valor total pago deve ser maior que zero.")

    qtd = max(0.0, float(qtd_comprada))
    custo_unit = round(valor_total / qtd, 6) if qtd > 0 else round(valor_total, 2)

    linha = [
        data_gasto.strftime("%d/%m/%Y"),
        calcular_semana_seg_dom(data_gasto),
        calcular_mes_ref(data_gasto),
        desc,
        categoria_gasto,
        qtd,
        unidade_medida.strip() or "un",
        round(float(valor_total), 2),
        custo_unit,
        observacao.strip(),
    ]

    sh = conectar_planilha()
    ws = sh.worksheet("Gastos_Avulsos")
    ws.append_row(linha, value_input_option="RAW")
    limpar_cache()
    return custo_unit


def registrar_entrada_mercadorias(
    entradas: list[dict],
    fornecedor: str,
    observacao: str = "",
) -> int:
    df_insumos = _ler_aba_sem_cache("Insumos")
    df_insumos["Estoque_Atual"] = [to_float(v) for v in df_insumos["Estoque_Atual"]]
    df_insumos["Codigo_Str"] = df_insumos["Codigo"].astype(str).str.strip()

    data_hora_str = agora_brasilia().strftime("%d/%m/%Y %H:%M:%S")
    linhas_compras = []
    soma_estoque: dict[str, float] = {}

    for ent in entradas:
        cod_ins = str(ent["Codigo"]).strip()
        nome_ins = str(ent["Insumo"]).strip()
        qtd_recebida = to_float(ent["Qtd_Recebida"])
        unidade = str(ent["Unidade"]).strip()

        if qtd_recebida <= 0:
            continue

        linhas_compras.append(
            [data_hora_str, fornecedor, cod_ins, nome_ins, qtd_recebida, unidade, observacao.strip()]
        )
        soma_estoque[cod_ins] = soma_estoque.get(cod_ins, 0.0) + qtd_recebida

    if not linhas_compras:
        raise ValueError("Informe ao menos um item com quantidade maior que zero.")

    sh = conectar_planilha()
    ws_compras = sh.worksheet("Historico_Compras")
    ws_insumos = sh.worksheet("Insumos")

    ws_compras.append_rows(linhas_compras, value_input_option="RAW")

    cabecalho = ws_insumos.row_values(1)
    col_estoque = cabecalho.index("Estoque_Atual") + 1

    celulas_atualizar = []
    for idx, row in df_insumos.iterrows():
        cod_ins = row["Codigo_Str"]
        if cod_ins in soma_estoque:
            novo_saldo = round(row["Estoque_Atual"] + soma_estoque[cod_ins], 3)
            celulas_atualizar.append(
                gspread.Cell(row=idx + 2, col=col_estoque, value=novo_saldo)
            )

    if celulas_atualizar:
        ws_insumos.update_cells(celulas_atualizar, value_input_option="RAW")

    limpar_cache()
    return len(linhas_compras)


def salvar_alteracoes_insumos(
    df_original: pd.DataFrame,
    df_editado: pd.DataFrame,
) -> int:
    df_atual_planilha = _ler_aba_sem_cache("Insumos")
    if df_atual_planilha.empty:
        raise ValueError("A aba 'Insumos' está vazia na planilha.")

    sh = conectar_planilha()
    ws = sh.worksheet("Insumos")
    cabecalho = ws.row_values(1)

    mapa_linha_por_codigo = {
        str(row["Codigo"]).strip(): idx + 2
        for idx, row in df_atual_planilha.iterrows()
    }

    orig_por_cod = {
        str(row["Codigo"]).strip(): row
        for _, row in df_original.iterrows()
    }

    campos_texto = ["Fornecedor"]
    campos_numericos = [
        "Estoque_Atual",
        "Estoque_Minimo",
        "Estoque_Ideal",
        "Custo_Unitario_Ref",
    ]

    celulas_atualizar = []
    linhas_alteradas = set()

    for _, row_new in df_editado.iterrows():
        cod = str(row_new["Codigo"]).strip()
        if cod not in mapa_linha_por_codigo or cod not in orig_por_cod:
            continue

        row_old = orig_por_cod[cod]
        linha_sheet = mapa_linha_por_codigo[cod]

        for col_nome in campos_texto:
            if col_nome not in cabecalho or col_nome not in df_editado.columns:
                continue
            val_old = str(row_old.get(col_nome, "") or "").strip()
            val_new = str(row_new.get(col_nome, "") or "").strip()
            if val_new != val_old:
                col_idx = cabecalho.index(col_nome) + 1
                celulas_atualizar.append(
                    gspread.Cell(row=linha_sheet, col=col_idx, value=val_new)
                )
                linhas_alteradas.add(cod)

        for col_nome in campos_numericos:
            if col_nome not in cabecalho or col_nome not in df_editado.columns:
                continue
            val_old = round(to_float(row_old.get(col_nome, 0)), 4)
            val_new = round(to_float(row_new.get(col_nome, 0)), 4)
            if val_new != val_old:
                col_idx = cabecalho.index(col_nome) + 1
                celulas_atualizar.append(
                    gspread.Cell(row=linha_sheet, col=col_idx, value=val_new)
                )
                linhas_alteradas.add(cod)

    if celulas_atualizar:
        ws.update_cells(celulas_atualizar, value_input_option="RAW")
        limpar_cache()

    return len(linhas_alteradas)


def salvar_custos_cardapio(
    df_original: pd.DataFrame,
    df_editado: pd.DataFrame,
) -> int:
    df_atual = _ler_aba_sem_cache("Cardapio_Custos")
    if df_atual.empty:
        raise ValueError("A aba 'Cardapio_Custos' não foi encontrada ou está vazia.")

    sh = conectar_planilha()
    ws = sh.worksheet("Cardapio_Custos")
    cabecalho = ws.row_values(1)

    mapa_linha = {
        str(row["Codigo_Item"]).strip(): idx + 2
        for idx, row in df_atual.iterrows()
    }
    orig_map = {
        str(row["Codigo_Item"]).strip(): row
        for _, row in df_original.iterrows()
    }

    agora_str = agora_brasilia().strftime("%d/%m/%Y %H:%M")
    celulas_atualizar = []
    itens_alterados = 0

    for _, row_new in df_editado.iterrows():
        cod = str(row_new["Codigo_Item"]).strip()
        if cod not in mapa_linha or cod not in orig_map:
            continue

        row_old = orig_map[cod]
        preco_old = round(to_float(row_old.get("Preco_Venda", 0)), 2)
        custo_old = round(to_float(row_old.get("Custo_Unitario_Gravado", 0)), 2)

        preco_new = round(to_float(row_new.get("Preco_Venda", 0)), 2)
        custo_new = round(to_float(row_new.get("Custo_Unitario_Gravado", 0)), 2)

        if preco_new != preco_old or custo_new != custo_old:
            linha_sheet = mapa_linha[cod]
            lucro_new = round(preco_new - custo_new, 2)
            margem_new = round((lucro_new / preco_new * 100), 1) if preco_new > 0 else 0.0

            atualizacoes = {
                "Preco_Venda": preco_new,
                "Custo_Unitario_Gravado": custo_new,
                "Lucro_Unitario_Gravado": lucro_new,
                "Margem_Percentual": margem_new,
                "Ultima_Atualizacao": agora_str,
            }
            for col_nome, valor in atualizacoes.items():
                if col_nome in cabecalho:
                    col_idx = cabecalho.index(col_nome) + 1
                    celulas_atualizar.append(
                        gspread.Cell(row=linha_sheet, col=col_idx, value=valor)
                    )
            itens_alterados += 1

    if celulas_atualizar:
        ws.update_cells(celulas_atualizar, value_input_option="RAW")
        limpar_cache()

    return itens_alterados


def recalcular_custos_pela_ficha(
    df_insumos: pd.DataFrame,
    df_fichas: pd.DataFrame,
    df_custos: pd.DataFrame,
) -> pd.DataFrame:
    custo_ins_map = {
        str(r["Codigo"]).strip(): to_float(r.get("Custo_Unitario_Ref", 0))
        for _, r in df_insumos.iterrows()
    }

    custo_item_map: dict[str, float] = {}
    if not df_fichas.empty:
        for _, r in df_fichas.iterrows():
            cod_item = str(r["Codigo_Item"]).strip()
            cod_ins = str(r["Codigo_Insumo"]).strip()
            qtd = to_float(r["Qtd_Insumo"])
            custo_item_map[cod_item] = custo_item_map.get(cod_item, 0.0) + (
                qtd * custo_ins_map.get(cod_ins, 0.0)
            )

    df_calc = df_custos.copy()
    novos_custos = []
    novos_lucros = []
    novas_margens = []

    for _, r in df_calc.iterrows():
        cod = str(r["Codigo_Item"]).strip()
        pv = round(to_float(r["Preco_Venda"]), 2)
        custo_ficha = round(custo_item_map.get(cod, 0.0), 2)
        custo_final = custo_ficha if custo_ficha > 0 else round(to_float(r["Custo_Unitario_Gravado"]), 2)
        lucro = round(pv - custo_final, 2)
        margem = round((lucro / pv * 100), 1) if pv > 0 else 0.0

        novos_custos.append(custo_final)
        novos_lucros.append(lucro)
        novas_margens.append(margem)

    df_calc["Custo_Unitario_Gravado"] = novos_custos
    df_calc["Lucro_Unitario_Gravado"] = novos_lucros
    df_calc["Margem_Percentual"] = novas_margens
    return df_calc


def preparar_base_analitica(
    df_vendas: pd.DataFrame,
    df_fichas: pd.DataFrame,
    df_custos: pd.DataFrame,
    df_gastos: pd.DataFrame,
) -> dict:
    precos_map, custos_map = obter_tabela_precos_e_custos(df_fichas, df_custos)

    cat_map: dict[str, str] = {}
    if not df_fichas.empty and "Codigo_Item" in df_fichas.columns and "Categoria_Venda" in df_fichas.columns:
        for _, row in df_fichas[["Codigo_Item", "Categoria_Venda"]].drop_duplicates().iterrows():
            cat_map[str(row["Codigo_Item"]).strip()] = str(row["Categoria_Venda"]).strip()

    colunas_vendas_enriq = [
        "Data",
        "Data_Str",
        "Dia_Semana",
        "Dia_Num",
        "Semana_Seg_Dom",
        "Mes_Ref",
        "FDS_Referencia",
        "Codigo_Item",
        "Item_Cardapio",
        "Categoria",
        "Qtd_Vendida",
        "Preco_Unit",
        "Custo_Unit",
        "Lucro_Unit",
        "Faturamento",
        "Custo_Total",
        "Lucro_Bruto",
    ]

    if df_vendas.empty:
        df_v = pd.DataFrame(columns=colunas_vendas_enriq)
    else:
        rows_v = []
        hoje = agora_brasilia().date()
        for _, r in df_vendas.iterrows():
            qtd = to_float(r.get("Qtd_Vendida", 0))
            if qtd <= 0:
                continue
            dt_reg = extrair_data_registro(r.get("Data_Hora", "")) or hoje
            cod = str(r.get("Codigo_Item", "")).strip()
            nome = str(r.get("Item_Cardapio", "")).strip()
            cat = cat_map.get(cod, "Outros")
            pv = float(precos_map.get(cod, 0.0))
            cu = float(custos_map.get(cod, 0.0))
            lu = round(pv - cu, 4)
            fat = round(qtd * pv, 2)
            ct = round(qtd * cu, 2)
            lb = round(fat - ct, 2)

            rows_v.append(
                {
                    "Data": dt_reg,
                    "Data_Str": dt_reg.strftime("%d/%m/%Y"),
                    "Dia_Semana": DIAS_SEMANA_PT[dt_reg.weekday()],
                    "Dia_Num": dt_reg.weekday(),
                    "Semana_Seg_Dom": calcular_semana_seg_dom(dt_reg),
                    "Mes_Ref": calcular_mes_ref(dt_reg),
                    "FDS_Referencia": str(r.get("FDS_Referencia", "")).strip(),
                    "Codigo_Item": cod,
                    "Item_Cardapio": nome,
                    "Categoria": cat,
                    "Qtd_Vendida": qtd,
                    "Preco_Unit": pv,
                    "Custo_Unit": cu,
                    "Lucro_Unit": lu,
                    "Faturamento": fat,
                    "Custo_Total": ct,
                    "Lucro_Bruto": lb,
                }
            )
        df_v = pd.DataFrame(rows_v, columns=colunas_vendas_enriq)

    if df_gastos.empty:
        df_g = pd.DataFrame(columns=COLUNAS_GASTOS_AVULSOS + ["Data_Obj"])
    else:
        df_g = df_gastos.copy()
        df_g["Valor_Total"] = [to_float(v) for v in df_g["Valor_Total"]]
        df_g["Qtd_Comprada"] = [to_float(v) for v in df_g["Qtd_Comprada"]]
        df_g["Custo_Por_Unidade"] = [to_float(v) for v in df_g["Custo_Por_Unidade"]]
        df_g["Data_Obj"] = [
            extrair_data_registro(d) or agora_brasilia().date() for d in df_g["Data"]
        ]
        df_g["Semana_Seg_Dom"] = [
            str(s).strip() or calcular_semana_seg_dom(d)
            for s, d in zip(df_g["Semana_Seg_Dom"], df_g["Data_Obj"])
        ]
        df_g["Mes_Ref"] = [
            str(m).strip() or calcular_mes_ref(d)
            for m, d in zip(df_g["Mes_Ref"], df_g["Data_Obj"])
        ]

    return {
        "df_vendas": df_v,
        "df_gastos": df_g,
        "precos_map": precos_map,
        "custos_map": custos_map,
    }


def cadastrar_novo_insumo(novo: dict):
    cod = str(novo["Codigo"]).strip().upper()
    nome = str(novo["Insumo"]).strip()
    if not cod or not nome:
        raise ValueError("Preencha o Código e o Nome do Insumo.")

    df_atual = _ler_aba_sem_cache("Insumos")
    if not df_atual.empty and "Codigo" in df_atual.columns:
        codigos_existentes = {
            str(c).strip().upper() for c in df_atual["Codigo"].tolist()
        }
        if cod in codigos_existentes:
            raise ValueError(
                f"O código '{cod}' já existe na planilha. Use outro código (ex.: {gerar_proximo_codigo_insumo(df_atual)})."
            )

    sh = conectar_planilha()
    ws = sh.worksheet("Insumos")
    linha = [
        cod,
        nome,
        novo["Categoria"],
        str(novo["Fornecedor"] or "").strip(),
        novo["Unidade_Estoque"],
        to_float(novo["Peso_Unitario_Kg"]),
        to_float(novo["Estoque_Atual"]),
        to_float(novo["Estoque_Minimo"]),
        to_float(novo["Estoque_Ideal"]),
        to_float(novo.get("Custo_Unitario_Ref", 0.0)),
    ]
    ws.append_row(linha, value_input_option="RAW")
    limpar_cache()


def cadastrar_fornecedor(nome_fornecedor: str):
    nome = nome_fornecedor.strip()
    if not nome:
        raise ValueError("Digite o nome do fornecedor.")
    df_forn = _ler_aba_sem_cache("Fornecedores")
    if (
        not df_forn.empty
        and "Nome_Fornecedor" in df_forn.columns
        and nome.lower() in df_forn["Nome_Fornecedor"].astype(str).str.strip().str.lower().values
    ):
        raise ValueError("Este fornecedor já está cadastrado.")
    sh = conectar_planilha()
    ws = sh.worksheet("Fornecedores")
    ws.append_row([nome], value_input_option="RAW")
    limpar_cache()
