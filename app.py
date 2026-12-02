import math
import pandas as pd
import streamlit as st
from planilha_compras import calcular_sugestao_compras, gerar_excel_compras, gerar_pdf_compras
from sheets_db import (
    DIAS_SEMANA_PT,
    agora_brasilia,
    cadastrar_fornecedor,
    cadastrar_novo_insumo,
    calcular_fds_referencia,
    calcular_mes_ref,
    calcular_semana_seg_dom,
    carregar_aba,
    formatar_brl,
    gerar_proximo_codigo_insumo,
    limpar_cache,
    obter_tabela_precos_e_custos,
    preparar_base_analitica,
    recalcular_custos_pela_ficha,
    registrar_entrada_mercadorias,
    registrar_gasto_avulso,
    registrar_vendas_e_baixar_estoque,
    salvar_alteracoes_insumos,
    salvar_custos_cardapio,
    to_float,
)

st.set_page_config(
    page_title="Estoque & Caixa — Cafofo da Sissi",
    page_icon="🍔",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# CSS Responsivo para Desktop e Celular
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }
    .stButton > button, .stDownloadButton > button {
        min-height: 2.75rem;
        font-weight: 600;
    }
    button[data-baseweb="tab"] {
        white-space: nowrap;
        padding-left: 0.9rem;
        padding-right: 0.9rem;
    }
    @media (max-width: 768px) {
        .block-container {
            padding-top: 0.8rem;
            padding-left: 0.75rem;
            padding-right: 0.75rem;
        }
        h1 {
            font-size: 1.45rem !important;
        }
        h2, h3 {
            font-size: 1.15rem !important;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.35rem !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def verificar_login() -> bool:
    if st.session_state.get("autenticado"):
        return True

    st.title("🍔 Cafofo da Sissi — Controle de Estoque & Caixa")
    st.caption("Acesso restrito. Informe a senha para gerenciar vendas, compras e finanças.")

    with st.form("form_login"):
        senha = st.text_input("Senha de acesso", type="password")
        entrou = st.form_submit_button("Entrar", type="primary", use_container_width=True)
        if entrou:
            if senha == st.secrets["SENHA_ACESSO"]:
                st.session_state["autenticado"] = True
                st.rerun()
            else:
                st.error("Senha incorreta.")
    return False


if not verificar_login():
    st.stop()

defaults = {
    "vendas_reset": 0,
    "entrada_reset": 0,
    "ajuste_reset": 0,
    "custos_reset": 0,
    "carrinho_vendas": {},
    "carrinho_entrada": {},
    "flash_msg": None,
    "salvando_operacao": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

hoje_br = agora_brasilia().date()
fds_atual_label = calcular_fds_referencia(hoje_br)
semana_atual_label = calcular_semana_seg_dom(hoje_br)

# Cabeçalho responsivo (Desktop & Celular)
col_titulo, col_modo, col_btn = st.columns([4.2, 1.5, 1.3])
with col_titulo:
    st.title("🍔 Cafofo da Sissi — Estoque & Caixa")
    st.caption(
        f"Hoje: **{hoje_br.strftime('%d/%m/%Y')} ({DIAS_SEMANA_PT[hoje_br.weekday()]})** | "
        f"Semana: **{semana_atual_label}**"
    )
with col_modo:
    modo_celular = st.toggle(
        "📱 Modo Celular",
        value=False,
        help="Oculta colunas secundárias nas tabelas para facilitar o uso na tela do celular.",
    )
with col_btn:
    if st.button("🔄 Atualizar Dados", use_container_width=True):
        limpar_cache()
        st.session_state["ajuste_reset"] += 1
        st.session_state["custos_reset"] += 1
        st.rerun()

# Exibe mensagens persistentes após recarregamento (rerun)
if st.session_state["flash_msg"]:
    tipo_msg, texto_msg = st.session_state["flash_msg"]
    if tipo_msg == "success":
        st.success(texto_msg)
    elif tipo_msg == "warning":
        st.warning(texto_msg)
    else:
        st.info(texto_msg)
    st.session_state["flash_msg"] = None

try:
    df_insumos = carregar_aba("Insumos")
    df_fichas = carregar_aba("Cardapio_Fichas")
    df_vendas = carregar_aba("Historico_Vendas")
    df_fornecedores = carregar_aba("Fornecedores")
    df_custos = carregar_aba("Cardapio_Custos")
    df_gastos = carregar_aba("Gastos_Avulsos")
except Exception as e:
    st.error(f"Erro ao conectar com o Google Sheets: {e}")
    st.stop()

aba1, aba2, aba3, aba4, aba5 = st.tabs(
    [
        "1️⃣ Lançar Vendas",
        "2️⃣ Lista de Compras",
        "3️⃣ Entrada de Mercadorias",
        "4️⃣ Estoque & Fornecedores",
        "5️⃣ Finanças, Lucro & Ritmo",
    ]
)

# ==============================================================================
# ABA 1 — LANÇAR VENDAS (TELA LIMPA) + GASTOS AVULSOS NO FUNDO
# ==============================================================================
with aba1:
    st.subheader("Lançamento de Vendas do Cardápio")
    st.caption(
        "Selecione a data do movimento, digite as quantidades vendidas e salve. "
        "Todos os indicadores financeiros e gráficos ficam organizados na Aba 5."
    )

    if df_fichas.empty:
        st.warning("A aba 'Cardapio_Fichas' está vazia no Google Sheets.")
    else:
        tabela_precos, _ = obter_tabela_precos_e_custos(df_fichas, df_custos)
        itens_unicos = (
            df_fichas[["Codigo_Item", "Item_Cardapio", "Categoria_Venda"]]
            .drop_duplicates()
            .copy()
        )
        itens_unicos["Codigo_Item"] = itens_unicos["Codigo_Item"].astype(str).str.strip()
        itens_unicos["Preco_Unit"] = [
            float(tabela_precos.get(c, 0.0)) for c in itens_unicos["Codigo_Item"]
        ]

        carrinho_v: dict[str, int] = st.session_state["carrinho_vendas"]
        itens_unicos["Qtd_Vendida"] = [
            int(carrinho_v.get(c, 0)) for c in itens_unicos["Codigo_Item"]
        ]

        col_d1, col_f1, col_f2 = st.columns([1.2, 1.3, 2])
        with col_d1:
            data_lanc_venda = st.date_input(
                "Data do movimento",
                value=hoje_br,
                format="DD/MM/YYYY",
                key=f"data_venda_{st.session_state['vendas_reset']}",
                help="Dia real em que a venda aconteceu (usado para o ritmo diário, semanal e mensal).",
            )
        with col_f1:
            categorias = ["Todas"] + sorted(
                itens_unicos["Categoria_Venda"].astype(str).unique().tolist()
            )
            cat_sel = st.selectbox("Filtrar Categoria", categorias, key="filtro_cat_vendas")
        with col_f2:
            busca_item = st.text_input(
                "Buscar item do cardápio",
                placeholder="Ex.: Bofa, Smash, Coca...",
                key="busca_item_vendas",
            )

        st.caption(
            f"📅 Lançando para: **{data_lanc_venda.strftime('%d/%m/%Y')} "
            f"({DIAS_SEMANA_PT[data_lanc_venda.weekday()]})** | "
            f"Semana: **{calcular_semana_seg_dom(data_lanc_venda)}**"
        )

        df_exibir = itens_unicos.copy()
        if cat_sel != "Todas":
            df_exibir = df_exibir[df_exibir["Categoria_Venda"] == cat_sel]
        if busca_item.strip():
            df_exibir = df_exibir[
                df_exibir["Item_Cardapio"].str.contains(
                    busca_item.strip(), case=False, na=False
                )
            ]

        cols_vendas_visiveis = (
            ["Codigo_Item", "Item_Cardapio", "Preco_Unit", "Qtd_Vendida"]
            if modo_celular
            else ["Codigo_Item", "Item_Cardapio", "Categoria_Venda", "Preco_Unit", "Qtd_Vendida"]
        )

        editado_vendas = st.data_editor(
            df_exibir[cols_vendas_visiveis],
            hide_index=True,
            use_container_width=True,
            disabled=["Codigo_Item", "Item_Cardapio", "Categoria_Venda", "Preco_Unit"],
            column_config={
                "Codigo_Item": st.column_config.TextColumn(
                    "Cód." if modo_celular else "Código", width="small"
                ),
                "Item_Cardapio": st.column_config.TextColumn(
                    "Item" if modo_celular else "Item do Cardápio", width="large"
                ),
                "Categoria_Venda": st.column_config.TextColumn(
                    "Categoria", width="medium"
                ),
                "Preco_Unit": st.column_config.NumberColumn(
                    "Preço" if modo_celular else "Preço Unitário",
                    format="R$ %.2f",
                    width="small",
                ),
                "Qtd_Vendida": st.column_config.NumberColumn(
                    "Qtd." if modo_celular else "Quantidade Vendida",
                    min_value=0,
                    step=1,
                    format="%d",
                    width="small",
                ),
            },
            key=f"editor_vendas_{st.session_state['vendas_reset']}_{cat_sel}_{busca_item.strip()}",
        )

        for _, r in editado_vendas.iterrows():
            cod_r = str(r["Codigo_Item"]).strip()
            qtd_r = int(to_float(r["Qtd_Vendida"]))
            if qtd_r > 0:
                carrinho_v[cod_r] = qtd_r
            elif cod_r in carrinho_v:
                del carrinho_v[cod_r]

        itens_no_carrinho = itens_unicos[itens_unicos["Codigo_Item"].isin(carrinho_v.keys())].copy()
        if itens_no_carrinho.empty:
            total_previa = 0.0
            total_un_carrinho = 0
        else:
            itens_no_carrinho["Qtd_Vendida"] = [
                int(carrinho_v.get(c, 0)) for c in itens_no_carrinho["Codigo_Item"]
            ]
            total_previa = float(
                (
                    itens_no_carrinho["Preco_Unit"].astype(float)
                    * itens_no_carrinho["Qtd_Vendida"].astype(float)
                ).sum()
            )
            total_un_carrinho = int(itens_no_carrinho["Qtd_Vendida"].sum())

        if total_un_carrinho > 0:
            st.info(
                f"💵 **Resumo deste lançamento:** {total_un_carrinho} unidade(s) — "
                f"**{formatar_brl(total_previa)}**"
            )

        obs_venda = st.text_input(
            "Observação do fechamento (opcional)",
            placeholder="Ex.: Fechamento Sexta-feira / Movimento Domingo",
            key=f"obs_venda_{st.session_state['vendas_reset']}",
        )

        col_btn_v1, col_btn_v2 = st.columns([3, 1])
        with col_btn_v1:
            salvar_vendas_clicado = st.button(
                "✅ Registrar Vendas e Abater Estoque",
                type="primary",
                use_container_width=True,
                disabled=st.session_state["salvando_operacao"],
            )
        with col_btn_v2:
            limpar_vendas_clicado = st.button(
                "🧹 Limpar",
                use_container_width=True,
                disabled=(total_un_carrinho == 0),
            )

        if limpar_vendas_clicado:
            st.session_state["carrinho_vendas"] = {}
            st.session_state["vendas_reset"] += 1
            st.rerun()

        if salvar_vendas_clicado:
            if total_un_carrinho == 0:
                st.warning("Preencha a quantidade de pelo menos um item antes de salvar.")
            else:
                st.session_state["salvando_operacao"] = True
                try:
                    vendidos = itens_no_carrinho[
                        ["Codigo_Item", "Item_Cardapio", "Qtd_Vendida"]
                    ].to_dict("records")
                    consumo = registrar_vendas_e_baixar_estoque(
                        vendidos,
                        observacao=obs_venda,
                        data_lancamento=data_lanc_venda,
                    )
                    st.session_state["carrinho_vendas"] = {}
                    st.session_state["vendas_reset"] += 1
                    st.session_state["ajuste_reset"] += 1
                    st.session_state["flash_msg"] = (
                        "success",
                        f"Vendas de {data_lanc_venda.strftime('%d/%m/%Y')} registradas ({formatar_brl(total_previa)})! "
                        f"{len(consumo)} insumo(s) abatido(s) do estoque.",
                    )
                except Exception as e:
                    st.error(f"Erro ao registrar vendas: {e}")
                finally:
                    st.session_state["salvando_operacao"] = False
                st.rerun()

    # ==========================================================================
    # FUNDO DA ABA 1 — LANÇAMENTO DE GASTOS AVULSOS & INSUMOS MENORES
    # ==========================================================================
    st.divider()
    st.subheader("🧾 Lançar Gastos Avulsos & Insumos Menores")
    st.caption(
        "Registre compras fracionadas ou despesas operacionais (ex.: 2.000 g de cebola por R$ 10,00, "
        "botijão de gás, embalagens, óleo). O sistema calcula o custo por grama/unidade e abate no balanço."
    )

    with st.form("form_gasto_avulso", clear_on_submit=True):
        cg1, cg2, cg3 = st.columns([1.2, 2.2, 1.5])
        with cg1:
            g_data = st.date_input("Data do gasto", value=hoje_br, format="DD/MM/YYYY")
        with cg2:
            g_desc = st.text_input(
                "Descrição do gasto / insumo menor",
                placeholder="Ex.: Cebola, Botijão de Gás P13, Embalagens...",
            )
        with cg3:
            g_cat = st.selectbox(
                "Categoria do gasto",
                [
                    "Insumos Menores / Temperos",
                    "Gás de Cozinha",
                    "Embalagens e Descartáveis",
                    "Limpeza e Operação",
                    "Outros Gastos",
                ],
            )

        cg4, cg5, cg6, cg7 = st.columns([1.2, 1.1, 1.3, 2.2])
        with cg4:
            g_qtd = st.number_input(
                "Quantidade total",
                min_value=0.0,
                value=1.0,
                step=1.0,
                help="Ex.: digite 2000 se comprou 2 kg (2.000 g) de cebola, ou 1 para 1 botijão de gás.",
            )
        with cg5:
            g_un = st.selectbox(
                "Unidade",
                ["g", "ml", "un", "kg", "botijão", "pacote"],
            )
        with cg6:
            g_valor = st.number_input(
                "Valor total pago (R$)",
                min_value=0.0,
                value=0.0,
                step=1.0,
            )
        with cg7:
            g_obs = st.text_input(
                "Observação (opcional)",
                placeholder="Ex.: Rendimento estimado para o fim de semana",
            )

        salvar_gasto = st.form_submit_button(
            "💾 Salvar Gasto Avulso / Insumo Menor",
            use_container_width=modo_celular,
        )

        if salvar_gasto:
            try:
                custo_u = registrar_gasto_avulso(
                    data_gasto=g_data,
                    descricao=g_desc,
                    categoria_gasto=g_cat,
                    qtd_comprada=g_qtd,
                    unidade_medida=g_un,
                    valor_total=g_valor,
                    observacao=g_obs,
                )
                detalhe_unit = (
                    f" ({formatar_brl(custo_u)} por {g_un})"
                    if g_qtd > 0
                    else ""
                )
                st.session_state["flash_msg"] = (
                    "success",
                    f"Gasto '{g_desc.strip()}' registrado ({formatar_brl(g_valor)}{detalhe_unit})!",
                )
                st.rerun()
            except Exception as e:
                st.error(str(e))

    if not df_gastos.empty:
        with st.expander("📋 Ver últimos gastos avulsos / insumos menores lançados"):
            df_g_recentes = df_gastos.tail(10).iloc[::-1].copy()
            st.dataframe(
                df_g_recentes[
                    [
                        "Data",
                        "Descricao",
                        "Categoria_Gasto",
                        "Qtd_Comprada",
                        "Unidade_Medida",
                        "Valor_Total",
                        "Custo_Por_Unidade",
                    ]
                ],
                hide_index=True,
                use_container_width=True,
                column_config={
                    "Data": st.column_config.TextColumn("Data"),
                    "Descricao": st.column_config.TextColumn("Descrição"),
                    "Categoria_Gasto": st.column_config.TextColumn("Categoria"),
                    "Qtd_Comprada": st.column_config.NumberColumn("Quantidade"),
                    "Unidade_Medida": st.column_config.TextColumn("Unidade"),
                    "Valor_Total": st.column_config.TextColumn("Valor Pago"),
                    "Custo_Por_Unidade": st.column_config.TextColumn("Custo / Unidade"),
                },
            )

# ==============================================================================
# ABA 2 — LISTA DE COMPRAS (QUINTA-FEIRA) + PDF E EXCEL
# ==============================================================================
with aba2:
    st.subheader("Planejamento de Compras (Quinta-feira)")
    st.caption(
        "O estoque controla os bifes em unidades moldadas (80g), mas a sugestão de compra já sai convertida em quilos (kg) de carne moída."
    )

    col_c1, col_c2 = st.columns(2)
    with col_c1:
        qtd_fds = st.number_input(
            "Quantos finais de semana deseja abastecer?",
            min_value=1,
            max_value=6,
            value=1,
            help="Define para quantos finais de semana (sexta a domingo) você está comprando mercadoria agora.",
        )
    with col_c2:
        janela_media = st.number_input(
            "Calcular média com base nos últimos finais de semana",
            min_value=1,
            max_value=12,
            value=4,
            help="Quantidade de finais de semana passados usados para calcular o consumo médio de cada ingrediente.",
        )

    col_c3, col_c4 = st.columns(2)
    with col_c3:
        lista_forn = ["Todos"] + sorted(
            [
                str(x).strip() or "Sem Fornecedor"
                for x in df_insumos["Fornecedor"].fillna("").unique().tolist()
            ]
        )
        lista_forn = list(dict.fromkeys(lista_forn))
        forn_filtro = st.selectbox("Filtrar por Fornecedor", lista_forn)
    with col_c4:
        lista_cats_ins = ["Todas"] + sorted(
            df_insumos["Categoria"].astype(str).unique().tolist()
        )
        cat_ins_filtro = st.selectbox("Filtrar por Categoria", lista_cats_ins)

    apenas_faltantes = st.checkbox(
        "Mostrar apenas itens que precisam comprar",
        value=modo_celular,
    )

    df_sugestao = calcular_sugestao_compras(
        df_insumos=df_insumos,
        df_vendas=df_vendas,
        df_fichas=df_fichas,
        qtd_fds_cobertura=int(qtd_fds),
        janela_fds_media=int(janela_media),
    )

    if forn_filtro != "Todos":
        df_sugestao = df_sugestao[df_sugestao["Fornecedor"] == forn_filtro]
    if cat_ins_filtro != "Todas":
        df_sugestao = df_sugestao[df_sugestao["Categoria"] == cat_ins_filtro]
    if apenas_faltantes and not df_sugestao.empty:
        df_sugestao = df_sugestao[df_sugestao["Qtd_Comprar"] > 0]

    qtd_itens_comprar = int((df_sugestao["Qtd_Comprar"] > 0).sum()) if not df_sugestao.empty else 0
    carne_kg = 0.0
    if not df_sugestao.empty:
        linha_bife = df_sugestao[df_sugestao["Codigo"] == "INS02"]
        if not linha_bife.empty:
            carne_kg = float(linha_bife["Qtd_Comprar"].iloc[0])

    k1, k2 = st.columns(2)
    with k1:
        st.metric("🛒 Itens para Comprar", f"{qtd_itens_comprar} item(ns)")
    with k2:
        st.metric("🥩 Carne Moída (Bifes 80g)", f"{carne_kg:.2f} kg")

    cols_compras_visiveis = (
        ["Insumo", "Estoque_Atual", "Qtd_Comprar", "Un_Compra"]
        if modo_celular
        else [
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
    )

    pedido_editado_view = st.data_editor(
        df_sugestao[cols_compras_visiveis],
        hide_index=True,
        use_container_width=True,
        disabled=[
            "Codigo",
            "Insumo",
            "Categoria",
            "Fornecedor",
            "Estoque_Atual",
            "Un_Estoque",
            "Media_FDS",
            "Un_Compra",
            "Observacao_Compra",
        ],
        column_config={
            "Codigo": st.column_config.TextColumn("Código", width="small"),
            "Insumo": st.column_config.TextColumn("Insumo", width="medium"),
            "Categoria": st.column_config.TextColumn("Categoria", width="small"),
            "Fornecedor": st.column_config.TextColumn("Fornecedor", width="medium"),
            "Estoque_Atual": st.column_config.NumberColumn(
                "Atual" if modo_celular else "Estoque Atual", width="small"
            ),
            "Un_Estoque": st.column_config.TextColumn("Unidade Estoque", width="small"),
            "Media_FDS": st.column_config.NumberColumn(
                "Consumo Médio / FDS", width="small"
            ),
            "Qtd_Comprar": st.column_config.NumberColumn(
                "Comprar" if modo_celular else "Quantidade a Comprar",
                min_value=0.0,
                step=0.5,
                width="small",
            ),
            "Un_Compra": st.column_config.TextColumn(
                "Un." if modo_celular else "Unidade Compra", width="small"
            ),
            "Observacao_Compra": st.column_config.TextColumn(
                "Detalhamento", width="large"
            ),
        },
        key="editor_compras",
    )

    pedido_completo = df_sugestao.copy()
    if not pedido_editado_view.empty:
        pedido_completo["Qtd_Comprar"] = pedido_editado_view["Qtd_Comprar"].values

    pdf_bytes = gerar_pdf_compras(pedido_completo, int(qtd_fds))
    excel_bytes = gerar_excel_compras(pedido_completo, int(qtd_fds))
    carimbo_data = agora_brasilia().strftime("%Y%m%d_%H%M")

    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        st.download_button(
            label="📄 Baixar Lista de Compras (.pdf)",
            data=pdf_bytes,
            file_name=f"Lista_Compras_Cafofo_Sissi_{carimbo_data}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True,
        )
    with col_dl2:
        st.download_button(
            label="📥 Baixar Planilha (.xlsx)",
            data=excel_bytes,
            file_name=f"Lista_Compras_Cafofo_Sissi_{carimbo_data}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.divider()
    st.subheader("📦 Conversor Rápido de Fardo / Pacote")
    st.caption(
        "Selecione um item da lista ou digite as unidades para saber quantos fardos fechados pegar."
    )

    col_conv1, col_conv2, col_conv3 = st.columns(3)
    with col_conv1:
        itens_para_conv = ["Digitar manualmente"] + [
            f"{r['Insumo']} ({int(to_float(r['Qtd_Comprar']))} {r['Un_Compra']})"
            for _, r in pedido_completo[
                (pedido_completo["Un_Compra"] == "un")
                & (pedido_completo["Qtd_Comprar"].apply(to_float) > 0)
            ].iterrows()
        ]
        escolha_conv = st.selectbox("Item da lista (opcional)", itens_para_conv)

    qtd_padrao_conv = 12
    if escolha_conv != "Digitar manualmente":
        trecho = escolha_conv.split("(")[-1].split(" ")[0]
        qtd_padrao_conv = int(float(trecho))

    with col_conv2:
        qtd_total_un = st.number_input(
            "Total de unidades", min_value=1, value=max(1, qtd_padrao_conv)
        )
    with col_conv3:
        un_por_fardo = st.number_input(
            "Unidades por fardo ou pacote", min_value=2, value=12
        )

    fardos_inteiros = qtd_total_un // un_por_fardo
    sobra_avulsa = qtd_total_un % un_por_fardo
    fardos_arredondados = math.ceil(qtd_total_un / un_por_fardo)

    st.success(
        f"**Resultado:** **{fardos_inteiros} fardo(s)** + **{sobra_avulsa} unidade(s) avulsa(s)** "
        f"*(ou **{fardos_arredondados} fardo(s) fechado(s)**)*."
    )

# ==============================================================================
# ABA 3 — ENTRADA DE MERCADORIAS (COM CARRINHO PERSISTENTE)
# ==============================================================================
with aba3:
    st.subheader("Entrada de Mercadorias Compradas")
    st.caption(
        "Informe as quantidades que chegaram. Para o **Bife (80g)**, informe a quantidade de bifes moldados "
        "(ex.: 1 kg de carne rende 12,5 bifes; 10 kg = 125 bifes)."
    )

    opcoes_forn = ["Não informado"]
    if not df_fornecedores.empty and "Nome_Fornecedor" in df_fornecedores.columns:
        opcoes_forn += sorted(df_fornecedores["Nome_Fornecedor"].astype(str).tolist())

    col_e1, col_e2 = st.columns(2)
    with col_e1:
        forn_entrada = st.selectbox("Fornecedor da Compra", opcoes_forn)
    with col_e2:
        obs_entrada = st.text_input(
            "Observação da compra",
            placeholder="Ex.: Compras de quinta-feira",
            key=f"obs_entrada_{st.session_state['entrada_reset']}",
        )

    df_entrada = df_insumos[
        ["Codigo", "Insumo", "Categoria", "Unidade_Estoque", "Estoque_Atual"]
    ].copy()
    df_entrada["Codigo"] = df_entrada["Codigo"].astype(str).str.strip()
    df_entrada["Estoque_Atual"] = [to_float(v) for v in df_entrada["Estoque_Atual"]]
    df_entrada = df_entrada.rename(columns={"Unidade_Estoque": "Unidade"})

    carrinho_e: dict[str, float] = st.session_state["carrinho_entrada"]
    df_entrada["Qtd_Recebida"] = [
        float(carrinho_e.get(c, 0.0)) for c in df_entrada["Codigo"]
    ]

    busca_ent = st.text_input(
        "Filtrar insumo na entrada",
        placeholder="Ex.: Pão, Bife, Coca...",
        key="busca_insumo_entrada",
    )
    df_ent_exibir = df_entrada.copy()
    if busca_ent.strip():
        df_ent_exibir = df_ent_exibir[
            df_ent_exibir["Insumo"].str.contains(busca_ent.strip(), case=False, na=False)
        ]

    cols_ent_visiveis = (
        ["Codigo", "Insumo", "Estoque_Atual", "Qtd_Recebida", "Unidade"]
        if modo_celular
        else ["Codigo", "Insumo", "Categoria", "Estoque_Atual", "Qtd_Recebida", "Unidade"]
    )

    editado_entrada = st.data_editor(
        df_ent_exibir[cols_ent_visiveis],
        hide_index=True,
        use_container_width=True,
        disabled=["Codigo", "Insumo", "Categoria", "Unidade", "Estoque_Atual"],
        column_config={
            "Codigo": st.column_config.TextColumn(
                "Cód." if modo_celular else "Código", width="small"
            ),
            "Insumo": st.column_config.TextColumn("Insumo", width="medium"),
            "Categoria": st.column_config.TextColumn("Categoria", width="small"),
            "Estoque_Atual": st.column_config.NumberColumn(
                "Atual" if modo_celular else "Estoque Atual", width="small"
            ),
            "Qtd_Recebida": st.column_config.NumberColumn(
                "Chegou" if modo_celular else "Quantidade Recebida",
                min_value=0.0,
                step=1.0,
                width="small",
            ),
            "Unidade": st.column_config.TextColumn(
                "Un." if modo_celular else "Unidade", width="small"
            ),
        },
        key=f"editor_entrada_{st.session_state['entrada_reset']}_{busca_ent.strip()}",
    )

    for _, r in editado_entrada.iterrows():
        cod_r = str(r["Codigo"]).strip()
        qtd_r = round(to_float(r["Qtd_Recebida"]), 3)
        if qtd_r > 0:
            carrinho_e[cod_r] = qtd_r
        elif cod_r in carrinho_e:
            del carrinho_e[cod_r]

    itens_ent_selecionados = df_entrada[df_entrada["Codigo"].isin(carrinho_e.keys())].copy()
    if not itens_ent_selecionados.empty:
        itens_ent_selecionados["Qtd_Recebida"] = [
            float(carrinho_e.get(c, 0.0)) for c in itens_ent_selecionados["Codigo"]
        ]

    if len(itens_ent_selecionados) > 0:
        st.info(f"📦 **{len(itens_ent_selecionados)} insumo(s)** prontos para dar entrada.")

    col_be1, col_be2 = st.columns([3, 1])
    with col_be1:
        dar_entrada_clicado = st.button(
            "📦 Dar Entrada no Estoque",
            type="primary",
            use_container_width=True,
            disabled=st.session_state["salvando_operacao"],
        )
    with col_be2:
        limpar_entrada_clicado = st.button(
            "🧹 Limpar",
            key="btn_limpar_entrada",
            use_container_width=True,
            disabled=(len(itens_ent_selecionados) == 0),
        )

    if limpar_entrada_clicado:
        st.session_state["carrinho_entrada"] = {}
        st.session_state["entrada_reset"] += 1
        st.rerun()

    if dar_entrada_clicado:
        if len(itens_ent_selecionados) == 0:
            st.warning("Informe a quantidade recebida em pelo menos um item.")
        else:
            st.session_state["salvando_operacao"] = True
            try:
                itens_ent = itens_ent_selecionados[
                    ["Codigo", "Insumo", "Qtd_Recebida", "Unidade"]
                ].to_dict("records")
                total_reg = registrar_entrada_mercadorias(
                    itens_ent, forn_entrada, obs_entrada
                )
                st.session_state["carrinho_entrada"] = {}
                st.session_state["entrada_reset"] += 1
                st.session_state["ajuste_reset"] += 1
                st.session_state["flash_msg"] = (
                    "success",
                    f"Entrada concluída! {total_reg} item(ns) somados ao estoque atual.",
                )
            except Exception as e:
                st.error(f"Erro ao dar entrada: {e}")
            finally:
                st.session_state["salvando_operacao"] = False
            st.rerun()

# ==============================================================================
# ABA 4 — ESTOQUE, AJUSTES MANUAIS & FORNECEDORES (ANTI-SOBRESCRITA)
# ==============================================================================
with aba4:
    col_esq, col_dir = st.columns([2.2, 1])

    with col_esq:
        st.subheader("Ajuste Manual de Saldo, Estoque Mínimo, Ideal e Custo Base")
        st.caption(
            "Edite apenas as células necessárias. Você também pode preencher o custo unitário de referência de cada insumo."
        )

        lista_forn_tabela = [""]
        if not df_fornecedores.empty and "Nome_Fornecedor" in df_fornecedores.columns:
            lista_forn_tabela += sorted(
                df_fornecedores["Nome_Fornecedor"].astype(str).tolist()
            )

        df_ajuste_base = df_insumos.copy()
        df_ajuste_base["Codigo"] = df_ajuste_base["Codigo"].astype(str).str.strip()
        if "Custo_Unitario_Ref" not in df_ajuste_base.columns:
            df_ajuste_base["Custo_Unitario_Ref"] = 0.0
        for c in [
            "Peso_Unitario_Kg",
            "Estoque_Atual",
            "Estoque_Minimo",
            "Estoque_Ideal",
            "Custo_Unitario_Ref",
        ]:
            df_ajuste_base[c] = [to_float(v) for v in df_ajuste_base[c]]

        cols_ajuste_visiveis = (
            ["Codigo", "Insumo", "Estoque_Atual", "Estoque_Minimo", "Estoque_Ideal"]
            if modo_celular
            else [
                "Codigo",
                "Insumo",
                "Categoria",
                "Fornecedor",
                "Unidade_Estoque",
                "Estoque_Atual",
                "Estoque_Minimo",
                "Estoque_Ideal",
                "Custo_Unitario_Ref",
            ]
        )

        editado_ajuste = st.data_editor(
            df_ajuste_base[cols_ajuste_visiveis],
            hide_index=True,
            use_container_width=True,
            disabled=[
                "Codigo",
                "Insumo",
                "Categoria",
                "Unidade_Estoque",
            ],
            column_config={
                "Codigo": st.column_config.TextColumn(
                    "Cód." if modo_celular else "Código", width="small"
                ),
                "Insumo": st.column_config.TextColumn("Insumo", width="medium"),
                "Categoria": st.column_config.TextColumn("Categoria", width="small"),
                "Fornecedor": st.column_config.SelectboxColumn(
                    "Fornecedor", options=lista_forn_tabela, width="medium"
                ),
                "Unidade_Estoque": st.column_config.TextColumn(
                    "Un." if modo_celular else "Unidade", width="small"
                ),
                "Estoque_Atual": st.column_config.NumberColumn(
                    "Atual" if modo_celular else "Estoque Atual",
                    min_value=0.0,
                    step=0.5,
                    width="small",
                ),
                "Estoque_Minimo": st.column_config.NumberColumn(
                    "Mínimo" if modo_celular else "Estoque Mínimo",
                    min_value=0.0,
                    step=0.5,
                    width="small",
                ),
                "Estoque_Ideal": st.column_config.NumberColumn(
                    "Ideal" if modo_celular else "Estoque Ideal",
                    min_value=0.0,
                    step=0.5,
                    width="small",
                ),
                "Custo_Unitario_Ref": st.column_config.NumberColumn(
                    "Custo Base (R$)",
                    min_value=0.0,
                    step=0.05,
                    format="R$ %.2f",
                    width="small",
                ),
            },
            key=f"editor_ajuste_{st.session_state['ajuste_reset']}",
        )

        if st.button(
            "💾 Salvar Alterações na Tabela",
            type="primary",
            use_container_width=modo_celular,
            disabled=st.session_state["salvando_operacao"],
        ):
            st.session_state["salvando_operacao"] = True
            try:
                qtd_linhas_mod = salvar_alteracoes_insumos(
                    df_ajuste_base[cols_ajuste_visiveis],
                    editado_ajuste,
                )
                st.session_state["ajuste_reset"] += 1
                if qtd_linhas_mod == 0:
                    st.session_state["flash_msg"] = (
                        "info",
                        "Nenhuma alteração foi detectada na tabela.",
                    )
                else:
                    st.session_state["flash_msg"] = (
                        "success",
                        f"{qtd_linhas_mod} insumo(s) atualizado(s) com segurança no Google Sheets!",
                    )
            except Exception as e:
                st.error(f"Erro ao salvar alterações: {e}")
            finally:
                st.session_state["salvando_operacao"] = False
            st.rerun()

    with col_dir:
        st.subheader("🚚 Fornecedores")
        with st.form("form_fornecedor", clear_on_submit=True):
            nome_forn = st.text_input(
                "Nome do Fornecedor", placeholder="Ex.: Açougue Central"
            )
            if st.form_submit_button("Cadastrar Fornecedor", use_container_width=True):
                try:
                    cadastrar_fornecedor(nome_forn)
                    st.session_state["ajuste_reset"] += 1
                    st.session_state["flash_msg"] = (
                        "success",
                        f"Fornecedor '{nome_forn}' cadastrado!",
                    )
                    st.rerun()
                except Exception as e:
                    st.error(str(e))

        if not df_fornecedores.empty:
            st.dataframe(df_fornecedores, hide_index=True, use_container_width=True)

        st.divider()
        st.subheader("➕ Novo Insumo")
        proximo_cod = gerar_proximo_codigo_insumo(df_insumos)
        with st.form("form_novo_insumo", clear_on_submit=True):
            n_cod = st.text_input("Código", value=proximo_cod)
            n_nome = st.text_input("Nome do Insumo")
            n_cat = st.selectbox(
                "Categoria",
                [
                    "Padaria",
                    "Carnes",
                    "Frios e Laticínios",
                    "Hortifruti e Ovos",
                    "Congelados",
                    "Bebidas",
                ],
            )
            n_forn = st.selectbox("Fornecedor", lista_forn_tabela)
            n_un = st.selectbox("Unidade de Estoque", ["un", "kg"])
            n_peso = st.number_input(
                "Peso por unidade em kg (0 se não converter)",
                min_value=0.0,
                step=0.01,
            )
            n_atual = st.number_input("Estoque Atual", min_value=0.0, step=1.0)
            n_min = st.number_input("Estoque Mínimo", min_value=0.0, step=1.0)
            n_ideal = st.number_input("Estoque Ideal", min_value=0.0, step=1.0)
            n_custo = st.number_input("Custo Unitário Base (R$)", min_value=0.0, step=0.10)

            if st.form_submit_button("Adicionar Insumo", use_container_width=True):
                try:
                    cadastrar_novo_insumo(
                        {
                            "Codigo": n_cod,
                            "Insumo": n_nome,
                            "Categoria": n_cat,
                            "Fornecedor": n_forn,
                            "Unidade_Estoque": n_un,
                            "Peso_Unitario_Kg": n_peso,
                            "Estoque_Atual": n_atual,
                            "Estoque_Minimo": n_min,
                            "Estoque_Ideal": n_ideal,
                            "Custo_Unitario_Ref": n_custo,
                        }
                    )
                    st.session_state["ajuste_reset"] += 1
                    st.session_state["flash_msg"] = (
                        "success",
                        f"Insumo '{n_nome}' ({n_cod.strip().upper()}) cadastrado!",
                    )
                    st.rerun()
                except Exception as e:
                    st.error(str(e))

# ==============================================================================
# ABA 5 — FINANÇAS, LUCRO & RITMO (LUCRO/BALANÇO PRIMEIRO -> GRÁFICOS DEPOIS)
# ==============================================================================
with aba5:
    st.subheader("💰 Balanço Financeiro, Lucro Unitário & Indicadores")
    st.caption(
        "Primeiro você acompanha o balanço real (faturamento, custos, gastos avulsos e lucro líquido) "
        "e depois analisa os gráficos de ritmo por dia da semana, mês e oportunidades de promoção."
    )

    base_fin = preparar_base_analitica(df_vendas, df_fichas, df_custos, df_gastos)
    df_v_all = base_fin["df_vendas"]
    df_g_all = base_fin["df_gastos"]

    meses_disp = sorted(
        list(set(df_v_all["Mes_Ref"].tolist() + df_g_all["Mes_Ref"].tolist() + [calcular_mes_ref(hoje_br)])),
        reverse=True,
    )
    semanas_disp = sorted(
        list(set(df_v_all["Semana_Seg_Dom"].tolist() + df_g_all["Semana_Seg_Dom"].tolist() + [semana_atual_label])),
        reverse=True,
    )

    cf1, cf2, cf3 = st.columns([1.2, 1.5, 1.8])
    with cf1:
        modo_periodo = st.selectbox(
            "Recorte do Balanço",
            ["Semana Atual (Seg–Dom)", "Escolher Semana (Seg–Dom)", "Escolher Mês", "Todo o Histórico"],
        )
    with cf2:
        if modo_periodo == "Escolher Semana (Seg–Dom)":
            sel_periodo = st.selectbox("Semana (Segunda a Domingo)", semanas_disp)
        elif modo_periodo == "Escolher Mês":
            sel_periodo = st.selectbox("Mês de Referência", meses_disp)
        elif modo_periodo == "Semana Atual (Seg–Dom)":
            sel_periodo = semana_atual_label
            st.text_input("Semana ativa", value=semana_atual_label, disabled=True)
        else:
            sel_periodo = "Todo o Histórico"
            st.text_input("Período", value="Todo o Histórico", disabled=True)
    with cf3:
        dias_filtro = st.multiselect(
            "Filtrar dias da semana (opcional)",
            options=DIAS_SEMANA_PT,
            default=[],
            placeholder="Todos os dias",
        )

    df_v_filt = df_v_all.copy()
    df_g_filt = df_g_all.copy()

    if modo_periodo in ("Semana Atual (Seg–Dom)", "Escolher Semana (Seg–Dom)"):
        df_v_filt = df_v_filt[df_v_filt["Semana_Seg_Dom"] == sel_periodo]
        df_g_filt = df_g_filt[df_g_filt["Semana_Seg_Dom"] == sel_periodo]
    elif modo_periodo == "Escolher Mês":
        df_v_filt = df_v_filt[df_v_filt["Mes_Ref"] == sel_periodo]
        df_g_filt = df_g_filt[df_g_filt["Mes_Ref"] == sel_periodo]

    if dias_filtro:
        df_v_filt = df_v_filt[df_v_filt["Dia_Semana"].isin(dias_filtro)]
        df_g_filt = df_g_filt[
            [DIAS_SEMANA_PT[d.weekday()] in dias_filtro for d in df_g_filt["Data_Obj"]]
        ] if not df_g_filt.empty else df_g_filt

    # --------------------------------------------------------------------------
    # BLOCO 1 (NO TOPO): BALANÇO E LUCRO DO PERÍODO
    # --------------------------------------------------------------------------
    fat_periodo = float(df_v_filt["Faturamento"].sum()) if not df_v_filt.empty else 0.0
    custo_prod_periodo = float(df_v_filt["Custo_Total"].sum()) if not df_v_filt.empty else 0.0
    lucro_bruto_periodo = float(df_v_filt["Lucro_Bruto"].sum()) if not df_v_filt.empty else 0.0
    gastos_avulsos_periodo = float(df_g_filt["Valor_Total"].sum()) if not df_g_filt.empty else 0.0
    lucro_liquido_periodo = round(lucro_bruto_periodo - gastos_avulsos_periodo, 2)
    qtd_un_periodo = int(df_v_filt["Qtd_Vendida"].sum()) if not df_v_filt.empty else 0
    margem_liq_pct = (lucro_liquido_periodo / fat_periodo * 100) if fat_periodo > 0 else 0.0

    df_v_hoje = df_v_all[df_v_all["Data"] == hoje_br]
    fat_hoje = float(df_v_hoje["Faturamento"].sum()) if not df_v_hoje.empty else 0.0
    lucro_hoje = float(df_v_hoje["Lucro_Bruto"].sum()) if not df_v_hoje.empty else 0.0

    b1, b2, b3, b4 = st.columns(4)
    with b1:
        st.metric(
            label="💵 Faturamento do Período",
            value=formatar_brl(fat_periodo),
            delta=f"{qtd_un_periodo} itens vendidos",
        )
    with b2:
        st.metric(
            label="🍔 Lucro Bruto dos Produtos",
            value=formatar_brl(lucro_bruto_periodo),
            delta=f"Custo itens: {formatar_brl(custo_prod_periodo)}",
        )
    with b3:
        st.metric(
            label="🧾 Gastos Avulsos / Gás / Menores",
            value=formatar_brl(gastos_avulsos_periodo),
            delta=f"{len(df_g_filt)} lançamento(s)",
        )
    with b4:
        st.metric(
            label="🏆 Lucro Líquido do Balanço",
            value=formatar_brl(lucro_liquido_periodo),
            delta=f"Margem líquida: {margem_liq_pct:.1f}%",
        )

    st.info(
        f"📆 **Movimento de Hoje ({hoje_br.strftime('%d/%m/%Y')}):** "
        f"Faturamento de **{formatar_brl(fat_hoje)}** | "
        f"Lucro bruto estimado nos itens: **{formatar_brl(lucro_hoje)}**."
    )

    # --------------------------------------------------------------------------
    # BLOCO 2: CUSTO UNITÁRIO GRAVADO POR ITEM + SIMULADOR DE PROMOÇÕES
    # --------------------------------------------------------------------------
    st.divider()
    st.subheader("🧮 Custo Unitário Gravado, Lucro por Unidade & Limite de Promoção")
    st.caption(
        "Edite o Preço de Venda ou o Custo Unitário de cada item e clique em **Gravar Custos na Planilha**. "
        "Se preferir, use o botão de cálculo automático pela ficha técnica como ponto de partida e ajuste o que quiser."
    )

    if df_custos.empty:
        st.warning("A aba 'Cardapio_Custos' está vazia na planilha.")
    else:
        df_custos_edit = df_custos.copy()
        for col_c in ["Preco_Venda", "Custo_Unitario_Gravado", "Lucro_Unitario_Gravado", "Margem_Percentual"]:
            if col_c in df_custos_edit.columns:
                df_custos_edit[col_c] = [round(to_float(v), 2) for v in df_custos_edit[col_c]]

        col_cb1, col_cb2 = st.columns([1.5, 2.5])
        with col_cb1:
            cat_custo_sel = st.selectbox(
                "Filtrar Categoria do Cardápio",
                ["Todas"] + sorted(df_custos_edit["Categoria_Venda"].astype(str).unique().tolist()),
                key="filtro_cat_custos",
            )
        with col_cb2:
            st.write("")
            if st.button(
                "⚙️ Puxar Custo Estimado pelos Insumos (Opcional)",
                help="Soma (Qtd_Insumo × Custo Base) da ficha técnica para os insumos que tiverem custo preenchido.",
            ):
                df_recalc = recalcular_custos_pela_ficha(df_insumos, df_fichas, df_custos_edit)
                qtd_grav = salvar_custos_cardapio(df_custos_edit, df_recalc)
                st.session_state["custos_reset"] += 1
                st.session_state["flash_msg"] = (
                    "success",
                    f"Custos recalculados pela ficha técnica e gravados ({qtd_grav} item(ns) atualizado(s))!",
                )
                st.rerun()

        df_custos_view = df_custos_edit.copy()
        if cat_custo_sel != "Todas":
            df_custos_view = df_custos_view[df_custos_view["Categoria_Venda"] == cat_custo_sel]

        df_custos_view["Desconto_Max_Seguro"] = [
            round((max(0.0, pv - cu) / pv * 100), 1) if pv > 0 else 0.0
            for pv, cu in zip(df_custos_view["Preco_Venda"], df_custos_view["Custo_Unitario_Gravado"])
        ]

        cols_custos_mostrar = (
            ["Item_Cardapio", "Preco_Venda", "Custo_Unitario_Gravado", "Lucro_Unitario_Gravado"]
            if modo_celular
            else [
                "Codigo_Item",
                "Item_Cardapio",
                "Categoria_Venda",
                "Preco_Venda",
                "Custo_Unitario_Gravado",
                "Lucro_Unitario_Gravado",
                "Margem_Percentual",
                "Desconto_Max_Seguro",
            ]
        )

        editado_custos = st.data_editor(
            df_custos_view[cols_custos_mostrar],
            hide_index=True,
            use_container_width=True,
            disabled=[
                "Codigo_Item",
                "Item_Cardapio",
                "Categoria_Venda",
                "Lucro_Unitario_Gravado",
                "Margem_Percentual",
                "Desconto_Max_Seguro",
            ],
            column_config={
                "Codigo_Item": st.column_config.TextColumn("Código", width="small"),
                "Item_Cardapio": st.column_config.TextColumn("Item do Cardápio", width="large"),
                "Categoria_Venda": st.column_config.TextColumn("Categoria", width="medium"),
                "Preco_Venda": st.column_config.NumberColumn(
                    "Preço Venda", min_value=0.0, step=0.5, format="R$ %.2f", width="small"
                ),
                "Custo_Unitario_Gravado": st.column_config.NumberColumn(
                    "Custo Unitário", min_value=0.0, step=0.10, format="R$ %.2f", width="small"
                ),
                "Lucro_Unitario_Gravado": st.column_config.NumberColumn(
                    "Lucro / Un.", format="R$ %.2f", width="small"
                ),
                "Margem_Percentual": st.column_config.NumberColumn(
                    "Margem %", format="%.1f%%", width="small"
                ),
                "Desconto_Max_Seguro": st.column_config.NumberColumn(
                    "Desc. Máx. Promo", format="%.1f%%", width="small"
                ),
            },
            key=f"editor_custos_{st.session_state['custos_reset']}_{cat_custo_sel}",
        )

        if st.button(
            "💾 Gravar Custos e Lucro Unitário na Planilha",
            type="primary",
            use_container_width=modo_celular,
            disabled=st.session_state["salvando_operacao"],
        ):
            st.session_state["salvando_operacao"] = True
            try:
                qtd_alt_custo = salvar_custos_cardapio(
                    df_custos_view[cols_custos_mostrar],
                    editado_custos,
                )
                st.session_state["custos_reset"] += 1
                if qtd_alt_custo == 0:
                    st.session_state["flash_msg"] = (
                        "info",
                        "Nenhuma alteração de preço ou custo unitário foi feita.",
                    )
                else:
                    st.session_state["flash_msg"] = (
                        "success",
                        f"{qtd_alt_custo} item(ns) atualizado(s) e gravado(s) na aba Cardapio_Custos!",
                    )
            except Exception as e:
                st.error(f"Erro ao gravar custos: {e}")
            finally:
                st.session_state["salvando_operacao"] = False
            st.rerun()

        with st.expander("🏷️ Simulador de Promoção (Testar Desconto sem Perder Dinheiro)"):
            sp1, sp2, sp3 = st.columns([2, 1, 1])
            with sp1:
                mapa_itens_sim = {
                    f"{r['Item_Cardapio']} ({formatar_brl(r['Preco_Venda'])})": r
                    for _, r in df_custos_edit.iterrows()
                }
                escolha_sim = st.selectbox("Escolha o produto para simular", list(mapa_itens_sim.keys()))
            row_sim = mapa_itens_sim[escolha_sim]
            pv_sim = float(row_sim["Preco_Venda"])
            cu_sim = float(row_sim["Custo_Unitario_Gravado"])

            with sp2:
                desc_sim = st.slider("Desconto da promoção (%)", min_value=0, max_value=70, value=10)
            with sp3:
                qtd_meta_sim = st.number_input("Meta de vendas (un.)", min_value=1, value=20)

            preco_promo = round(pv_sim * (1 - desc_sim / 100), 2)
            lucro_promo_un = round(preco_promo - cu_sim, 2)
            lucro_total_sim = round(lucro_promo_un * qtd_meta_sim, 2)

            if lucro_promo_un <= 0:
                st.error(
                    f"⚠️ **Alerta de Prejuízo:** Com {desc_sim}% de desconto, o preço vai para "
                    f"**{formatar_brl(preco_promo)}**, abaixo ou igual ao custo unitário (**{formatar_brl(cu_sim)}**)."
                )
            else:
                st.success(
                    f"**Preço Promocional:** {formatar_brl(preco_promo)} | "
                    f"**Lucro por unidade:** {formatar_brl(lucro_promo_un)} | "
                    f"**Lucro total em {qtd_meta_sim} unidades:** {formatar_brl(lucro_total_sim)}"
                )

    # --------------------------------------------------------------------------
    # BLOCO 3: PREÇO MÉDIO, GASTO MÉDIO E LUCRO MÉDIO POR CATEGORIA
    # --------------------------------------------------------------------------
    st.divider()
    st.subheader("📊 Preço Médio, Custo Médio e Lucro por Categoria")

    if df_v_filt.empty:
        st.info("Ainda não há vendas registradas neste período para calcular médias por categoria.")
    else:
        df_cat_fin = (
            df_v_filt.groupby("Categoria", as_index=False)
            .agg(
                Qtd_Vendida=("Qtd_Vendida", "sum"),
                Faturamento=("Faturamento", "sum"),
                Custo_Total=("Custo_Total", "sum"),
                Lucro_Bruto=("Lucro_Bruto", "sum"),
            )
            .sort_values("Faturamento", ascending=False)
        )
        df_cat_fin["Preco_Medio"] = df_cat_fin["Faturamento"] / df_cat_fin["Qtd_Vendida"]
        df_cat_fin["Custo_Medio"] = df_cat_fin["Custo_Total"] / df_cat_fin["Qtd_Vendida"]
        df_cat_fin["Lucro_Medio_Un"] = df_cat_fin["Lucro_Bruto"] / df_cat_fin["Qtd_Vendida"]
        df_cat_fin["Mix_Receita_Pct"] = (
            (df_cat_fin["Faturamento"] / fat_periodo * 100) if fat_periodo > 0 else 0.0
        )

        df_cat_disp = pd.DataFrame(
            {
                "Categoria": df_cat_fin["Categoria"],
                "Qtd. Vendida": df_cat_fin["Qtd_Vendida"].astype(int),
                "Mix Receita (%)": [f"{x:.1f}%" for x in df_cat_fin["Mix_Receita_Pct"]],
                "Preço Médio": [formatar_brl(x) for x in df_cat_fin["Preco_Medio"]],
                "Custo Médio / Un.": [formatar_brl(x) for x in df_cat_fin["Custo_Medio"]],
                "Lucro Médio / Un.": [formatar_brl(x) for x in df_cat_fin["Lucro_Medio_Un"]],
                "Lucro Total": [formatar_brl(x) for x in df_cat_fin["Lucro_Bruto"]],
            }
        )
        st.dataframe(df_cat_disp, hide_index=True, use_container_width=True)

    # --------------------------------------------------------------------------
    # BLOCO 4 (POR ÚLTIMO): GRÁFICOS DE RITMO, PREVISÃO DE DIAS CRÍTICOS E LEGENDAS
    # --------------------------------------------------------------------------
    st.divider()
    st.subheader("📈 Gráficos de Ritmo (Dia da Semana & Mês) e Previsão de Dias Críticos")

    if df_v_all.empty:
        st.info("Assim que você registrar os primeiros fechamentos na Aba 1, os gráficos de ritmo aparecerão aqui.")
    else:
        col_g1, col_g2 = st.columns(2)

        with col_g1:
            st.markdown("**1. Ritmo Médio por Dia da Semana (Segunda a Domingo)**")
            por_data = (
                df_v_all.groupby(["Data", "Dia_Semana", "Dia_Num"], as_index=False)
                .agg(Faturamento=("Faturamento", "sum"), Lucro=("Lucro_Bruto", "sum"), Unidades=("Qtd_Vendida", "sum"))
            )
            ritmo_dia = (
                por_data.groupby(["Dia_Num", "Dia_Semana"], as_index=False)
                .agg(
                    Media_Faturamento=("Faturamento", "mean"),
                    Media_Lucro=("Lucro", "mean"),
                    Dias_Operados=("Data", "count"),
                )
                .sort_values("Dia_Num")
            )
            base_7_dias = pd.DataFrame({"Dia_Num": range(7), "Dia_Semana": DIAS_SEMANA_PT})
            ritmo_7 = base_7_dias.merge(ritmo_dia, on=["Dia_Num", "Dia_Semana"], how="left").fillna(0.0)
            chart_dia = ritmo_7.set_index("Dia_Semana")[["Media_Faturamento", "Media_Lucro"]]
            chart_dia.columns = ["Faturamento Médio (R$)", "Lucro Bruto Médio (R$)"]
            st.bar_chart(chart_dia)

        with col_g2:
            st.markdown("**2. Evolução Mensal (Faturamento vs. Lucro Bruto)**")
            ritmo_mes = (
                df_v_all.groupby("Mes_Ref", as_index=False)
                .agg(Faturamento=("Faturamento", "sum"), Lucro=("Lucro_Bruto", "sum"))
            )
            ritmo_mes["Ordem"] = [
                int(m.split("/")[1]) * 100 + int(m.split("/")[0]) for m in ritmo_mes["Mes_Ref"]
            ]
            ritmo_mes = ritmo_mes.sort_values("Ordem")
            chart_mes = ritmo_mes.set_index("Mes_Ref")[["Faturamento", "Lucro"]]
            chart_mes.columns = ["Faturamento (R$)", "Lucro Bruto (R$)"]
            st.bar_chart(chart_mes)

        dias_ativos = ritmo_7[ritmo_7["Dias_Operados"] > 0].copy()
        if not dias_ativos.empty:
            dia_pico = dias_ativos.sort_values("Media_Faturamento", ascending=False).iloc[0]
            media_geral_dia = float(dias_ativos["Media_Faturamento"].mean())
            st.success(
                f"🔥 **Dia Crítico de Maior Movimento:** **{dia_pico['Dia_Semana']}** "
                f"(média de **{formatar_brl(dia_pico['Media_Faturamento'])}** por dia operado, "
                f"contra média geral de **{formatar_brl(media_geral_dia)}** nos dias em que a casa abre)."
            )

        st.markdown("**3. Concentração de Receita & Desempenho por Item do Cardápio**")
        df_rank = (
            df_v_filt.groupby(["Item_Cardapio", "Categoria"], as_index=False)
            .agg(
                Qtd_Vendida=("Qtd_Vendida", "sum"),
                Faturamento=("Faturamento", "sum"),
                Lucro_Bruto=("Lucro_Bruto", "sum"),
            )
            .sort_values("Faturamento", ascending=False)
        )
        if not df_rank.empty:
            df_rank["Participacao_Fat"] = (
                (df_rank["Faturamento"] / fat_periodo * 100) if fat_periodo > 0 else 0.0
            )
            df_rank["Acumulado_Pct"] = df_rank["Participacao_Fat"].cumsum()
            df_rank_show = pd.DataFrame(
                {
                    "Item do Cardápio": df_rank["Item_Cardapio"],
                    "Categoria": df_rank["Categoria"],
                    "Qtd.": df_rank["Qtd_Vendida"].astype(int),
                    "Faturamento": [formatar_brl(x) for x in df_rank["Faturamento"]],
                    "Peso na Receita": [f"{x:.1f}%" for x in df_rank["Participacao_Fat"]],
                    "Acumulado": [f"{x:.1f}%" for x in df_rank["Acumulado_Pct"]],
                    "Lucro Bruto": [formatar_brl(x) for x in df_rank["Lucro_Bruto"]],
                }
            )
            st.dataframe(df_rank_show, hide_index=True, use_container_width=True)

    # --------------------------------------------------------------------------
    # LEGENDA EXPLICATIVA DOS INDICADORES ADMINISTRATIVOS
    # --------------------------------------------------------------------------
    st.divider()
    with st.expander("📖 Legenda dos Indicadores Administrativos (O que cada número mede)", expanded=True):
        st.markdown(
            """
            * **💵 Faturamento do Período:** Soma total de tudo que entrou em vendas no recorte escolhido (Dia, Semana `Seg–Dom` ou Mês).
            * **🍔 Lucro Bruto dos Produtos:** Quanto sobra das vendas depois de descontar o **Custo Unitário Gravado** de cada lanche, combo, porção ou bebida vendida.
            * **🧾 Gastos Avulsos / Gás / Menores:** Soma das despesas lançadas no fundo da Aba 1 (botijão de gás, cebola comprada por grama, embalagens, descartáveis).
            * **🏆 Lucro Líquido do Balanço:** É o resultado real do período (`Lucro Bruto dos Produtos - Gastos Avulsos`). Mostra quanto realmente sobrou no caixa antes de retiradas pessoais.
            * **📊 Mix de Receita (%):** Mostra qual fatia do faturamento vem de cada categoria (*Lanches*, *Combos Solo*, *Combos Casal*, *Bebidas*). Ajuda a ver onde está o volume e onde está o lucro.
            * **🏷️ Desconto Máximo Seguro (Promoção):** Percentual máximo de desconto que você pode dar em um item antes que o preço promocional fique igual ao custo unitário (abaixo desse limite você passa a ter prejuízo na unidade).
            * **🎯 Concentração de Receita (Peso na Receita e Acumulado):** Ordena os itens do que mais fatura para o que menos fatura. Se 5 ou 6 itens já somam **70% a 80% do faturamento acumulado**, esses são os carros-chefes que nunca podem faltar insumo; os itens do final da lista ajudam a decidir o que reformular ou tirar do cardápio.
            * **🔥 Ritmo por Dia da Semana & Dia Crítico:** Compara a média de vendas de segunda a domingo para prever quais dias exigem maior preparo antecipado de carne e compras, além de servir de base estatística caso você decida testar abertura em um dia novo (como quinta-feira).
            """
        )
