import math
import streamlit as st
from planilha_compras import calcular_sugestao_compras, gerar_excel_compras, gerar_pdf_compras
from sheets_db import (
    agora_brasilia,
    cadastrar_fornecedor,
    cadastrar_novo_insumo,
    calcular_fds_referencia,
    calcular_resumo_caixa,
    carregar_aba,
    formatar_brl,
    gerar_proximo_codigo_insumo,
    limpar_cache,
    obter_tabela_precos,
    registrar_entrada_mercadorias,
    registrar_vendas_e_baixar_estoque,
    salvar_alteracoes_insumos,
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
    st.caption("Acesso restrito. Informe a senha para gerenciar vendas e compras.")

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
    "carrinho_vendas": {},
    "carrinho_entrada": {},
    "flash_msg": None,
    "salvando_operacao": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

fds_atual_label = calcular_fds_referencia()

# Cabeçalho responsivo (Desktop & Celular)
col_titulo, col_modo, col_btn = st.columns([4.2, 1.5, 1.3])
with col_titulo:
    st.title("🍔 Cafofo da Sissi — Estoque & Caixa")
    st.caption(f"Ciclo atual: **{fds_atual_label}** | Operação Sexta a Domingo")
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
except Exception as e:
    st.error(f"Erro ao conectar com o Google Sheets: {e}")
    st.stop()

aba1, aba2, aba3, aba4 = st.tabs(
    [
        "1️⃣ Lançar Vendas",
        "2️⃣ Lista de Compras",
        "3️⃣ Entrada de Mercadorias",
        "4️⃣ Estoque & Fornecedores",
    ]
)

# ==============================================================================
# ABA 1 — LANÇAR VENDAS (COM CARRINHO PERSISTENTE) + MINI CAIXA LOGO ABAIXO
# ==============================================================================
with aba1:
    st.subheader("Lançamento de Vendas do Cardápio")
    st.caption(
        "Digite as quantidades vendidas. Você pode filtrar por categoria ou buscar itens sem perder o que já digitou."
    )

    if df_fichas.empty:
        st.warning("A aba 'Cardapio_Fichas' está vazia no Google Sheets.")
    else:
        tabela_precos = obter_tabela_precos(df_fichas)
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

        col_f1, col_f2 = st.columns([1, 2])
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
                f"💵 **Resumo do lançamento atual:** {total_un_carrinho} item(ns) selecionado(s) — "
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
                    consumo = registrar_vendas_e_baixar_estoque(vendidos, obs_venda)
                    st.session_state["carrinho_vendas"] = {}
                    st.session_state["vendas_reset"] += 1
                    st.session_state["ajuste_reset"] += 1
                    st.session_state["flash_msg"] = (
                        "success",
                        f"Vendas registradas ({formatar_brl(total_previa)})! {len(consumo)} insumos foram abatidos do estoque.",
                    )
                except Exception as e:
                    st.error(f"Erro ao registrar vendas: {e}")
                finally:
                    st.session_state["salvando_operacao"] = False
                st.rerun()

    # ==========================================================================
    # MINI CAIXA — POSICIONADO LOGO APÓS O LANÇAMENTO DE VENDAS
    # ==========================================================================
    st.divider()
    st.subheader("🧾 Mini Caixa — Relatório de Vendas")

    resumo_base = calcular_resumo_caixa(df_vendas, df_fichas, fds_selecionado="Todos")

    m1, m2, m3 = st.columns(3)
    with m1:
        st.metric(
            label=f"💰 Faturamento ({fds_atual_label})",
            value=formatar_brl(resumo_base["faturamento_fds_atual"]),
            delta=f"{resumo_base['qtd_fds_atual']} itens no ciclo",
        )
    with m2:
        st.metric(
            label="📊 Faturamento Total Acumulado",
            value=formatar_brl(resumo_base["faturamento_total"]),
            delta=f"{resumo_base['qtd_total']} itens no histórico",
        )
    with m3:
        st.metric(
            label="📈 Média por Final de Semana",
            value=formatar_brl(resumo_base["media_por_fds"]),
            delta=f"{len(resumo_base['lista_fds'])} final(is) de semana registrado(s)",
        )

    opcoes_fds = ["Todos"] + list(reversed(resumo_base["lista_fds"]))
    idx_padrao = opcoes_fds.index(fds_atual_label) if fds_atual_label in opcoes_fds else 0
    fds_escolhido = st.selectbox(
        "Filtrar período do relatório",
        opcoes_fds,
        index=idx_padrao,
        key="filtro_fds_caixa",
    )

    resumo_filt = calcular_resumo_caixa(df_vendas, df_fichas, fds_selecionado=fds_escolhido)
    st.markdown(
        f"**Total no período ({fds_escolhido}):** "
        f"`{formatar_brl(resumo_filt['faturamento_filtrado'])}` "
        f"({resumo_filt['qtd_filtrada']} unidades)"
    )

    col_cx1, col_cx2 = st.columns([1, 1.4])
    with col_cx1:
        st.markdown("**Faturamento por Categoria**")
        df_cat_show = resumo_filt["df_categorias"].copy()
        if df_cat_show.empty:
            st.info("Nenhuma venda registrada neste período.")
        else:
            df_cat_show["Faturamento"] = df_cat_show["Faturamento"].apply(formatar_brl)
            df_cat_show["Participacao"] = df_cat_show["Participacao"].apply(lambda x: f"{x:.1f}%")
            st.dataframe(
                df_cat_show,
                hide_index=True,
                use_container_width=True,
                column_config={
                    "Categoria": st.column_config.TextColumn("Categoria"),
                    "Qtd_Vendida": st.column_config.NumberColumn("Quantidade"),
                    "Faturamento": st.column_config.TextColumn("Faturamento"),
                    "Participacao": st.column_config.TextColumn("Participação"),
                },
            )

    with col_cx2:
        st.markdown("**Detalhamento por Item do Cardápio**")
        df_itens_show = resumo_filt["df_itens"].copy()
        if df_itens_show.empty:
            st.info("Nenhum item vendido neste período.")
        else:
            df_itens_show["Preco_Unit"] = df_itens_show["Preco_Unit"].apply(formatar_brl)
            df_itens_show["Subtotal"] = df_itens_show["Subtotal"].apply(formatar_brl)
            cols_itens_cx = (
                ["Item", "Qtd_Vendida", "Subtotal"]
                if modo_celular
                else ["Item", "Categoria", "Preco_Unit", "Qtd_Vendida", "Subtotal"]
            )
            st.dataframe(
                df_itens_show[cols_itens_cx],
                hide_index=True,
                use_container_width=True,
                column_config={
                    "Item": st.column_config.TextColumn("Item"),
                    "Categoria": st.column_config.TextColumn("Categoria"),
                    "Preco_Unit": st.column_config.TextColumn("Preço Unitário"),
                    "Qtd_Vendida": st.column_config.NumberColumn(
                        "Qtd." if modo_celular else "Quantidade"
                    ),
                    "Subtotal": st.column_config.TextColumn("Subtotal"),
                },
            )

# ==============================================================================
# ABA 2 — LISTA DE COMPRAS (QUINTA-FEIRA) + CONVERSOR DE FARDO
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
    col_esq, col_dir = st.columns([2, 1])

    with col_esq:
        st.subheader("Ajuste Manual de Saldo, Estoque Mínimo e Ideal")
        st.caption(
            "Edite apenas as células necessárias. O sistema grava somente o que você alterou, sem apagar nem sobrescrever outros dados."
        )

        lista_forn_tabela = [""]
        if not df_fornecedores.empty and "Nome_Fornecedor" in df_fornecedores.columns:
            lista_forn_tabela += sorted(
                df_fornecedores["Nome_Fornecedor"].astype(str).tolist()
            )

        df_ajuste_base = df_insumos.copy()
        df_ajuste_base["Codigo"] = df_ajuste_base["Codigo"].astype(str).str.strip()
        for c in [
            "Peso_Unitario_Kg",
            "Estoque_Atual",
            "Estoque_Minimo",
            "Estoque_Ideal",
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