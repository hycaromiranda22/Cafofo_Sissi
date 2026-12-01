from datetime import datetime, timedelta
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
]

# Tabela base de preços do cardápio (V1)
PRECOS_CARDAPIO: dict[str, float] = {
    # Lanches
    "L01": 15.00,  # Smash burguer (1 carne)
    "L02": 18.00,  # Smash burguer (2 carnes)
    "L03": 22.00,  # Bofa
    "L04": 25.00,  # Costeludo
    "L05": 20.00,  # Fritando nemo
    "L06": 35.00,  # Me tora
    "L07": 23.00,  # Mandei smash
    "L08": 17.00,  # Franguito Silva
    # Combos Solo
    "CS01": 45.00,  # Combo Solo - Smash burguer (1 carne)
    "CS02": 48.00,  # Combo Solo - Smash burguer (2 carnes)
    "CS03": 52.00,  # Combo Solo - Bofa
    "CS04": 55.00,  # Combo Solo - Costeludo
    "CS05": 50.00,  # Combo Solo - Fritando nemo
    "CS06": 65.00,  # Combo Solo - Me tora
    "CS07": 53.00,  # Combo Solo - Mandei smash
    "CS08": 47.00,  # Combo Solo - Franguito Silva
    # Combos Casal
    "CC01": 60.00,  # Combo Casal - Smash burguer (1 carne)
    "CC02": 66.00,  # Combo Casal - Smash burguer (2 carnes)
    "CC03": 74.00,  # Combo Casal - Bofa
    "CC04": 80.00,  # Combo Casal - Costeludo
    "CC05": 70.00,  # Combo Casal - Fritando nemo
    "CC06": 100.00,  # Combo Casal - Me tora
    "CC07": 76.00,  # Combo Casal - Mandei smash
    "CC08": 64.00,  # Combo Casal - Franguito Silva
    # Combo Kids e Porções
    "CK01": 20.00,  # Combo Kids
    "P01": 7.00,    # Batata 200g
    # Bebidas
    "B01": 15.00,   # Coca-Cola 2L
    "B02": 10.00,   # Coca-Cola 1L
    "B03": 13.00,   # Guaraná 2L
    "B04": 9.00,    # Guaraná 1L
    "B05": 10.00,   # Paquera 2L
    "B06": 7.00,    # H2O 500ml
    "B07": 3.00,    # Caçulinha 200ml
    "B08": 5.00,    # Refrigerante Lata 350ml
    "B09": 6.00,    # Cerveja 473ml
}


def formatar_brl(valor: float) -> str:
    """Formata um número float para moeda brasileira (ex.: R$ 4.068,00)."""
    texto = f"{valor:,.2f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def agora_brasilia() -> datetime:
    return datetime.now(TZ_BR)


def calcular_fds_referencia(dt: datetime | None = None) -> str:
    """
    Agrupa vendas de sexta (4), sábado (5) e domingo (6) no mesmo ciclo de FDS,
    ancorado na data da sexta-feira correspondente.
    """
    if dt is None:
        dt = agora_brasilia()
    dias_desde_sexta = (dt.weekday() - 4) % 7
    sexta = dt.date() - timedelta(days=dias_desde_sexta)
    domingo = sexta + timedelta(days=2)
    return f"FDS {sexta.strftime('%d/%m')} a {domingo.strftime('%d/%m/%Y')}"


def chave_ordenacao_fds(fds_str: str) -> datetime:
    """
    Extrai a data de domingo (DD/MM/AAAA) de 'FDS DD/MM a DD/MM/AAAA'
    para garantir ordenação cronológica real mesmo na virada de mês/ano.
    """
    try:
        parte_final = str(fds_str).strip().split(" a ")[-1].strip()
        return datetime.strptime(parte_final, "%d/%m/%Y")
    except Exception:
        return datetime.min


def to_float(valor) -> float:
    """Converte números vindos do Google Sheets (com vírgula ou ponto) com segurança."""
    if valor is None or valor == "":
        return 0.0
    if isinstance(valor, (int, float)):
        if pd.isna(valor):
            return 0.0
        return float(valor)
    texto = str(valor).strip().replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def gerar_proximo_codigo_insumo(df_insumos: pd.DataFrame) -> str:
    """Sugere automaticamente o próximo código disponível (ex.: INS24)."""
    maior = 0
    if not df_insumos.empty and "Codigo" in df_insumos.columns:
        for cod in df_insumos["Codigo"].astype(str):
            cod_limpo = cod.strip().upper()
            if cod_limpo.startswith("INS") and cod_limpo[3:].isdigit():
                maior = max(maior, int(cod_limpo[3:]))
    return f"INS{maior + 1:02d}"


def obter_tabela_precos(df_fichas: pd.DataFrame | None = None) -> dict[str, float]:
    """
    Retorna o dicionário {Codigo_Item: Preco_Venda}.
    Se a aba Cardapio_Fichas tiver uma coluna 'Preco_Venda' preenchida no futuro,
    ela sobrescreve automaticamente o valor padrão.
    """
    precos = dict(PRECOS_CARDAPIO)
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
    return precos


def calcular_resumo_caixa(
    df_vendas: pd.DataFrame,
    df_fichas: pd.DataFrame,
    fds_selecionado: str = "Todos",
) -> dict:
    """
    Calcula os indicadores financeiros e tabelas por categoria/item para o Mini Caixa.
    """
    precos = obter_tabela_precos(df_fichas)
    fds_atual = calcular_fds_referencia()

    cat_map: dict[str, str] = {}
    if not df_fichas.empty and "Codigo_Item" in df_fichas.columns and "Categoria_Venda" in df_fichas.columns:
        for _, row in df_fichas[["Codigo_Item", "Categoria_Venda"]].drop_duplicates().iterrows():
            cat_map[str(row["Codigo_Item"]).strip()] = str(row["Categoria_Venda"]).strip()

    if df_vendas.empty:
        return {
            "faturamento_fds_atual": 0.0,
            "qtd_fds_atual": 0,
            "faturamento_total": 0.0,
            "qtd_total": 0,
            "media_por_fds": 0.0,
            "lista_fds": [],
            "df_categorias": pd.DataFrame(columns=["Categoria", "Qtd_Vendida", "Faturamento", "Participacao"]),
            "df_itens": pd.DataFrame(columns=["Codigo", "Item", "Categoria", "Preco_Unit", "Qtd_Vendida", "Subtotal"]),
            "faturamento_filtrado": 0.0,
            "qtd_filtrada": 0,
        }

    vendas = df_vendas.copy()
    vendas["Codigo_Str"] = vendas["Codigo_Item"].astype(str).str.strip()
    vendas["FDS_Str"] = vendas["FDS_Referencia"].astype(str).str.strip()
    vendas["Qtd_Num"] = [to_float(v) for v in vendas["Qtd_Vendida"]]
    vendas["Preco_Unit"] = [float(precos.get(c, 0.0)) for c in vendas["Codigo_Str"]]
    vendas["Subtotal"] = vendas["Qtd_Num"].astype(float) * vendas["Preco_Unit"].astype(float)
    vendas["Categoria"] = [str(cat_map.get(c, "Outros")) for c in vendas["Codigo_Str"]]

    fat_total = float(vendas["Subtotal"].sum())
    qtd_total = int(vendas["Qtd_Num"].sum())

    vendas_atual = vendas[vendas["FDS_Str"] == fds_atual]
    fat_atual = float(vendas_atual["Subtotal"].sum())
    qtd_atual = int(vendas_atual["Qtd_Num"].sum())

    fds_unicos = sorted(
        list({f for f in vendas["FDS_Str"].tolist() if f}),
        key=chave_ordenacao_fds,
    )
    media_fds = fat_total / max(1, len(fds_unicos))

    if fds_selecionado != "Todos":
        vendas_filt = vendas[vendas["FDS_Str"] == fds_selecionado].copy()
    else:
        vendas_filt = vendas.copy()

    fat_filtrado = float(vendas_filt["Subtotal"].sum())
    qtd_filtrado = int(vendas_filt["Qtd_Num"].sum())

    if vendas_filt.empty:
        df_cat = pd.DataFrame(columns=["Categoria", "Qtd_Vendida", "Faturamento", "Participacao"])
        df_itens = pd.DataFrame(columns=["Codigo", "Item", "Categoria", "Preco_Unit", "Qtd_Vendida", "Subtotal"])
    else:
        df_cat = (
            vendas_filt.groupby("Categoria", as_index=False)
            .agg(Qtd_Vendida=("Qtd_Num", "sum"), Faturamento=("Subtotal", "sum"))
            .sort_values("Faturamento", ascending=False)
        )
        df_cat["Qtd_Vendida"] = df_cat["Qtd_Vendida"].astype(int)
        df_cat["Participacao"] = (
            (df_cat["Faturamento"] / fat_filtrado * 100).round(1) if fat_filtrado > 0 else 0.0
        )

        df_itens = (
            vendas_filt.groupby(["Codigo_Str", "Item_Cardapio", "Categoria", "Preco_Unit"], as_index=False)
            .agg(Qtd_Vendida=("Qtd_Num", "sum"), Subtotal=("Subtotal", "sum"))
            .sort_values("Subtotal", ascending=False)
            .rename(columns={"Codigo_Str": "Codigo", "Item_Cardapio": "Item"})
        )
        df_itens["Qtd_Vendida"] = df_itens["Qtd_Vendida"].astype(int)

    return {
        "faturamento_fds_atual": fat_atual,
        "qtd_fds_atual": qtd_atual,
        "faturamento_total": fat_total,
        "qtd_total": qtd_total,
        "media_por_fds": media_fds,
        "lista_fds": fds_unicos,
        "df_categorias": df_cat,
        "df_itens": df_itens,
        "faturamento_filtrado": fat_filtrado,
        "qtd_filtrada": qtd_filtrado,
    }


@st.cache_resource
def conectar_planilha():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    return client.open_by_key(st.secrets["SPREADSHEET_ID"])


def _ler_aba_sem_cache(nome_aba: str) -> pd.DataFrame:
    """Lê diretamente da planilha no momento da gravação para evitar saldo desatualizado."""
    sh = conectar_planilha()
    ws = sh.worksheet(nome_aba)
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
) -> dict:
    """
    Lê o saldo mais recente da planilha, grava as vendas em Historico_Vendas
    e abate os insumos correspondentes na aba Insumos em lote atômico.
    """
    df_fichas = _ler_aba_sem_cache("Cardapio_Fichas")
    df_insumos = _ler_aba_sem_cache("Insumos")

    if df_fichas.empty or df_insumos.empty:
        raise ValueError("As abas 'Cardapio_Fichas' e 'Insumos' precisam estar preenchidas.")

    df_fichas["Qtd_Insumo"] = [to_float(v) for v in df_fichas["Qtd_Insumo"]]
    df_insumos["Estoque_Atual"] = [to_float(v) for v in df_insumos["Estoque_Atual"]]

    agora = agora_brasilia()
    data_hora_str = agora.strftime("%d/%m/%Y %H:%M:%S")
    fds_ref = calcular_fds_referencia(agora)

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


def registrar_entrada_mercadorias(
    entradas: list[dict],
    fornecedor: str,
    observacao: str = "",
) -> int:
    """
    Lê o saldo mais recente, registra compras em Historico_Compras e soma ao Estoque_Atual.
    """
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
    """
    Atualiza APENAS as células realmente modificadas pelo usuário na aba Insumos,
    sem usar ws.clear() e sem sobrescrever linhas que não foram alteradas.
    """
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
    campos_numericos = ["Estoque_Atual", "Estoque_Minimo", "Estoque_Ideal"]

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
            val_old = round(to_float(row_old.get(col_nome, 0)), 3)
            val_new = round(to_float(row_new.get(col_nome, 0)), 3)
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