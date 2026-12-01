from io import BytesIO
import math
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sheets_db import agora_brasilia, chave_ordenacao_fds, to_float

COLUNAS_SUGESTAO = [
    "Codigo",
    "Insumo",
    "Categoria",
    "Fornecedor",
    "Estoque_Atual",
    "Un_Estoque",
    "Media_FDS",
    "Qtd_Comprar",
    "Un_Compra",
    "Observacao_Compra",
]


def calcular_sugestao_compras(
    df_insumos: pd.DataFrame,
    df_vendas: pd.DataFrame,
    df_fichas: pd.DataFrame,
    qtd_fds_cobertura: int = 1,
    janela_fds_media: int = 4,
) -> pd.DataFrame:
    """
    Calcula o consumo médio por final de semana (Sex-Dom) em ordem cronológica real,
    projeta a necessidade e converte itens como o Bife (80g) para kg de carne moída.
    """
    if df_insumos.empty:
        return pd.DataFrame(columns=COLUNAS_SUGESTAO)

    insumos = df_insumos.copy()
    for col in ["Peso_Unitario_Kg", "Estoque_Atual", "Estoque_Minimo", "Estoque_Ideal"]:
        insumos[col] = insumos[col].apply(to_float)

    insumos["Codigo_Str"] = insumos["Codigo"].astype(str).str.strip()
    consumo_medio_map: dict[str, float] = {}

    if not df_vendas.empty and not df_fichas.empty:
        vendas = df_vendas.copy()
        fichas = df_fichas.copy()
        vendas["Qtd_Vendida"] = vendas["Qtd_Vendida"].apply(to_float)
        fichas["Qtd_Insumo"] = fichas["Qtd_Insumo"].apply(to_float)

        vendas["Codigo_Item_Str"] = vendas["Codigo_Item"].astype(str).str.strip()
        vendas["FDS_Str"] = vendas["FDS_Referencia"].astype(str).str.strip()
        fichas["Codigo_Item_Str"] = fichas["Codigo_Item"].astype(str).str.strip()
        fichas["Codigo_Insumo_Str"] = fichas["Codigo_Insumo"].astype(str).str.strip()

        fds_unicos = sorted(
            list({f for f in vendas["FDS_Str"].tolist() if f}),
            key=chave_ordenacao_fds,
        )
        fds_recentes = fds_unicos[-janela_fds_media:]
        qtd_fds_efetivos = max(1, len(fds_recentes))

        vendas_rec = vendas[vendas["FDS_Str"].isin(fds_recentes)]
        explosao = vendas_rec.merge(fichas, on="Codigo_Item_Str", how="inner")
        explosao["Consumo_Total"] = explosao["Qtd_Vendida"] * explosao["Qtd_Insumo"]

        agrupado = explosao.groupby("Codigo_Insumo_Str")["Consumo_Total"].sum()
        for cod_ins, total in agrupado.items():
            consumo_medio_map[cod_ins] = round(total / qtd_fds_efetivos, 3)

    linhas = []
    for _, row in insumos.iterrows():
        cod = row["Codigo_Str"]
        est_atual = row["Estoque_Atual"]
        est_min = row["Estoque_Minimo"]
        est_ideal = row["Estoque_Ideal"]
        peso_unit = row["Peso_Unitario_Kg"]
        un_est = str(row["Unidade_Estoque"]).strip()

        media_fds = consumo_medio_map.get(cod, 0.0)
        demanda_projetada = (media_fds * qtd_fds_cobertura) + est_min
        alvo_estoque = max(est_ideal, demanda_projetada)
        necessidade_est = max(0.0, alvo_estoque - est_atual)

        if un_est == "un":
            necessidade_est = float(math.ceil(necessidade_est))
        else:
            necessidade_est = round(necessidade_est, 2)

        if peso_unit > 0 and un_est == "un":
            qtd_comprar = round(necessidade_est * peso_unit, 2)
            un_compra = "kg"
            obs_calc = f"Carne moída p/ {int(necessidade_est)} bifes ({int(peso_unit * 1000)}g/un)"
        else:
            qtd_comprar = int(necessidade_est) if un_est == "un" else necessidade_est
            un_compra = un_est
            obs_calc = "Compra direta na unidade de estoque"

        fornecedor = str(row.get("Fornecedor", "")).strip() or "Sem Fornecedor"

        linhas.append(
            {
                "Codigo": cod,
                "Insumo": row["Insumo"],
                "Categoria": row["Categoria"],
                "Fornecedor": fornecedor,
                "Estoque_Atual": est_atual,
                "Un_Estoque": un_est,
                "Media_FDS": media_fds,
                "Qtd_Comprar": qtd_comprar,
                "Un_Compra": un_compra,
                "Observacao_Compra": obs_calc,
            }
        )

    return pd.DataFrame(linhas, columns=COLUNAS_SUGESTAO)


def gerar_excel_compras(
    df_pedido: pd.DataFrame,
    qtd_fds_cobertura: int,
) -> bytes:
    """
    Gera o arquivo .xlsx formatado pronto para impressão ou envio no WhatsApp.
    """
    wb = Workbook()
    ws_geral = wb.active
    ws_geral.title = "Pedido de Compras Geral"

    cor_cabecalho = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    cor_titulo = PatternFill(start_color="D97706", end_color="D97706", fill_type="solid")
    cor_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

    fonte_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fonte_sub = Font(name="Calibri", size=10, italic=True, color="374151")
    fonte_cab = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fonte_dados = Font(name="Calibri", size=10, color="111827")
    fonte_destaque = Font(name="Calibri", size=11, bold=True, color="111827")

    borda_fina = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    emissao = agora_brasilia().strftime("%d/%m/%Y às %H:%M")

    ws_geral.merge_cells("A1:I1")
    ws_geral["A1"] = "CAFOFO DA SISSI — LISTA DE COMPRAS E REPOSIÇÃO"
    ws_geral["A1"].font = fonte_titulo
    ws_geral["A1"].fill = cor_titulo
    ws_geral["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_geral.row_dimensions[1].height = 28

    ws_geral.merge_cells("A2:I2")
    ws_geral["A2"] = (
        f"Emitido em: {emissao} (Brasília) | Cobertura planejada: {qtd_fds_cobertura} Final(is) de Semana (Sex-Dom)"
    )
    ws_geral["A2"].font = fonte_sub
    ws_geral["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_geral.row_dimensions[2].height = 20

    colunas = [
        "Código",
        "Insumo",
        "Categoria",
        "Fornecedor",
        "Estoque Atual",
        "Média / FDS",
        "Qtd. a Comprar",
        "Unidade",
        "Detalhamento / Observação",
    ]

    ws_geral.row_dimensions[4].height = 24
    for col_idx, titulo in enumerate(colunas, start=1):
        cell = ws_geral.cell(row=4, column=col_idx, value=titulo)
        cell.font = fonte_cab
        cell.fill = cor_cabecalho
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borda_fina

    if df_pedido.empty or "Qtd_Comprar" not in df_pedido.columns:
        df_ativos = pd.DataFrame(columns=COLUNAS_SUGESTAO)
    else:
        df_temp = df_pedido.copy()
        df_temp["Qtd_Comprar"] = df_temp["Qtd_Comprar"].apply(to_float)
        df_ativos = df_temp[df_temp["Qtd_Comprar"] > 0].copy()

    for idx, (_, row) in enumerate(df_ativos.iterrows(), start=5):
        valores = [
            row["Codigo"],
            row["Insumo"],
            row["Categoria"],
            row["Fornecedor"],
            f"{row['Estoque_Atual']} {row['Un_Estoque']}",
            f"{row['Media_FDS']} {row['Un_Estoque']}",
            row["Qtd_Comprar"],
            row["Un_Compra"],
            row["Observacao_Compra"],
        ]
        for col_idx, val in enumerate(valores, start=1):
            cell = ws_geral.cell(row=idx, column=col_idx, value=val)
            cell.font = fonte_destaque if col_idx in (7, 8) else fonte_dados
            cell.border = borda_fina
            if idx % 2 == 1:
                cell.fill = cor_zebra
            if col_idx in (1, 5, 6, 7, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws_forn = wb.create_sheet(title="Resumo por Fornecedor")
    ws_forn.merge_cells("A1:C1")
    ws_forn["A1"] = "CAFOFO DA SISSI — RESUMO POR FORNECEDOR"
    ws_forn["A1"].font = fonte_titulo
    ws_forn["A1"].fill = cor_titulo
    ws_forn["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_forn.row_dimensions[1].height = 28

    cabs_forn = ["Fornecedor", "Qtd. de Itens Diferentes", "Lista de Itens"]
    for col_idx, titulo in enumerate(cabs_forn, start=1):
        cell = ws_forn.cell(row=3, column=col_idx, value=titulo)
        cell.font = fonte_cab
        cell.fill = cor_cabecalho
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borda_fina

    if not df_ativos.empty:
        for idx, (forn, grupo) in enumerate(
            df_ativos.groupby("Fornecedor", sort=False), start=4
        ):
            resumo_texto = ", ".join(
                f"{r['Insumo']} ({r['Qtd_Comprar']} {r['Un_Compra']})"
                for _, r in grupo.iterrows()
            )
            ws_forn.cell(row=idx, column=1, value=forn).border = borda_fina
            c2 = ws_forn.cell(row=idx, column=2, value=int(len(grupo)))
            c2.border = borda_fina
            c2.alignment = Alignment(horizontal="center")
            c3 = ws_forn.cell(row=idx, column=3, value=resumo_texto)
            c3.border = borda_fina

    larguras_geral = [10, 26, 20, 22, 16, 15, 16, 12, 38]
    for col_idx, largura in enumerate(larguras_geral, start=1):
        ws_geral.column_dimensions[get_column_letter(col_idx)].width = largura

    larguras_forn = [28, 25, 55]
    for col_idx, largura in enumerate(larguras_forn, start=1):
        ws_forn.column_dimensions[get_column_letter(col_idx)].width = largura

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
