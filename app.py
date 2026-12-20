import io
import re
import altair as alt
import pandas as pd
import streamlit as st
from pydantic import BaseModel, Field
from typing import List
from google import genai
from google.genai import types
from pypdf import PdfReader
import docx

# ==========================================
# 1. CONFIGURAÇÃO DA PÁGINA E ESTRUTURAS
# ==========================================
st.set_page_config(
    page_title="Painel de Performance Pós-Evento",
    page_icon="📊",
    layout="wide"
)

class EventoAnalisado(BaseModel):
    nome_evento: str
    data_evento: str
    porte_estimado: int = Field(description="Público estimado informado no contrato pré-evento")
    status_pontualidade: str = Field(description="Ex: No horário, Atraso leve, Atraso considerável")
    pontual: bool = Field(description="True se começou e terminou dentro do horário contratado")
    status_entrega_estrutura: str = Field(description="Ex: Conforme combinado, Falha pontual, Problema grave")
    estrutura_conforme: bool = Field(description="True se todos os equipamentos e serviços funcionaram sem falhas")
    nota_estrutura: float
    nota_equipe_tecnica: float
    nota_satisfacao_geral: float
    nps_nota: int
    classificacao_nps: str = Field(description="Promotor (9-10), Neutro (7-8) ou Detrator (0-6)")
    comentario_cliente: str = Field(description="Resumo fiel do feedback ou ocorrência relatada no Forms")
    receita_evento: float
    custo_agua: float
    custo_papel: float
    custo_limpeza: float
    outros_insumos: float
    custo_total_evento: float
    saldo_liquido_evento: float

class RelatorioGerencial(BaseModel):
    resumo_executivo: str = Field(description="Parecer direto para a diretoria destacando resultados, gargalos e finanças")
    total_eventos: int
    indice_pontualidade_percentual: float = Field(description="% de eventos que ocorreram rigorosamente no horário")
    conformidade_infraestrutura_percentual: float = Field(description="% de eventos sem nenhuma falha de equipamento/serviço")
    media_satisfacao_geral: float
    media_nps: float
    destaque_positivo_evento: str = Field(description="Nome do evento com melhor desempenho geral e financeiro e o motivo")
    ponto_critico_evento: str = Field(description="Nome do evento com maior problema operacional ou maior gasto/prejuízo e o motivo")
    receita_total_periodo: float
    custo_total_periodo: float
    saldo_liquido_periodo: float
    custo_medio_por_evento: float
    diagnostico_financeiro: str = Field(description="Análise de onde houve maior gasto de insumos, margem e comportamento financeiro")
    eventos: List[EventoAnalisado]
    problemas_identificados: List[str]
    acoes_recomendadas: List[str]

# ==========================================
# 2. FUNÇÕES AUXILIARES
# ==========================================
def extrair_texto_lista(lista_arquivos) -> str:
    if not lista_arquivos:
        return ""
    textos = []
    for uploaded_file in lista_arquivos:
        nome = uploaded_file.name.lower()
        if nome.endswith(".txt") or nome.endswith(".csv"):
            conteudo = uploaded_file.getvalue().decode("utf-8", errors="ignore")
        elif nome.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            conteudo = "\n".join([page.extract_text() or "" for page in reader.pages])
        elif nome.endswith(".docx"):
            doc = docx.Document(uploaded_file)
            conteudo = "\n".join([p.text for p in doc.paragraphs])
        else:
            conteudo = ""
        textos.append(f"--- Arquivo: {uploaded_file.name} ---\n{conteudo}")
    return "\n\n".join(textos)

def extrair_texto_planilha_unica(uploaded_file) -> str:
    if uploaded_file is None:
        return ""
    nome = uploaded_file.name.lower()
    if nome.endswith(".csv"):
        return uploaded_file.getvalue().decode("utf-8", errors="ignore")
    elif nome.endswith((".xlsx", ".xls")):
        excel_dict = pd.read_excel(uploaded_file, sheet_name=None)
        partes_excel = []
        for aba, df_aba in excel_dict.items():
            partes_excel.append(f"[Aba: {aba}]\n{df_aba.to_csv(index=False)}")
        return "\n".join(partes_excel)
    return ""
def mascarar_dados_pessoais(texto: str) -> str:
    if not texto:
        return ""
    texto = re.sub(r'\b\d{3}\.\d{3}\.\d{3}-\d{2}\b', '[CPF_OCULTO]', texto)
    texto = re.sub(r'\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b', '[CNPJ_OCULTO]', texto)
    texto = re.sub(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', '[EMAIL_OCULTO]', texto)
    texto = re.sub(r'\(?\d{2}\)?\s*9?\d{4}-?\d{4}', '[TELEFONE_OCULTO]', texto)
    texto = re.sub(r'\b\d{1,2}\.?\d{3}\.?\d{3}-?[0-9Xx]\b', '[RG_OCULTO]', texto)
    texto = re.sub(r'\b\d{11}\b', '[CPF_OCULTO]', texto)
    texto = re.sub(r'(?i)(ag[eê]ncia|conta|pix|banco)\s*[:\-]?\s*[a-zA-Z0-9.\-/@]+', r'\1: [DADO_BANCARIO_OCULTO]', texto)
    return texto

def gerar_excel_bytes(abas: dict) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for nome_aba, df in abas.items():
            df.to_excel(writer, sheet_name=nome_aba[:31], index=False)
    return output.getvalue()

def gerar_modelo_financeiro_bytes() -> bytes:
    df_modelo = pd.DataFrame([
        {
            "Nome do Evento": "Exemplo: Simpósio de Direito Digital",
            "Receita (R$)": 2200.00,
            "Água Mineral (R$)": 120.00,
            "Papel Higiênico / Toalha (R$)": 95.00,
            "Material de Limpeza (R$)": 70.00,
            "Outros Insumos (R$)": 30.00,
            "Observações": "Desconto institucional aplicado"
        },
        {
            "Nome do Evento": "Exemplo: Fórum Corporativo ESG",
            "Receita (R$)": 3500.00,
            "Água Mineral (R$)": 110.00,
            "Papel Higiênico / Toalha (R$)": 100.00,
            "Material de Limpeza (R$)": 75.00,
            "Outros Insumos (R$)": 35.00,
            "Observações": "Evento de dia inteiro"
        }
    ])
    return gerar_excel_bytes({"Controle_Financeiro_Mensal": df_modelo})

@st.dialog("⚠️ Planilha Fora do Padrão")
def aviso_modelo_padrao():
    st.warning(
        "A planilha financeira enviada não possui as colunas esperadas pelo sistema "
        "(ex: **Nome do Evento**, **Receita (R$)**, **Água Mineral**, **Papel Higiênico**, etc.)."
    )
    st.write(
        "Para evitar cálculos zerados ou incorretos, baixe e utilize o **Modelo de Planilha Financeira (.xlsx)** "
        "disponível na Coluna 3."
    )
    st.download_button(
        label="📥 Baixar Modelo Padrão Agora (.xlsx)",
        data=gerar_modelo_financeiro_bytes(),
        file_name="Modelo_Planilha_Financeira_Mensal.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

# ==========================================
# 3. INTERFACE DO USUÁRIO
# ==========================================
with st.sidebar:
    st.header("🔑 Autenticação Temporária")
    api_key = st.text_input(
        "Cole sua API Key do Google Gemini",
        type="password",
        help="A chave fica apenas na memória desta aba e é apagada ao atualizar ou fechar."
    )
    modelo_escolhido = "gemini-3.5-flash-lite"

    st.info("🔒 Privacidade LGPD: CPFs, CNPJs, e-mails e telefones são mascarados automaticamente antes do envio à IA, e nenhum dado fica salvo após fechar a aba.")

st.title("📊 Painel de Performance Pós-Evento")
st.caption("Cruzamento automatizado por evento (Contratos + Forms + Financeiro) • Sessão temporária")

# --- BLOCO DE UPLOAD EM 3 COLUNAS ---
st.subheader("1. Base de Dados dos Eventos")

if "lista_doc1" not in st.session_state:
    st.session_state.lista_doc1 = {}

col_d1, col_d2, col_d3 = st.columns(3)

with col_d1:
    st.markdown("##### 📄 1. Contratos (Pré-Evento)")
    st.caption("Envie 1 ou mais arquivos de reserva/contratação.")
    if "uploader_key" not in st.session_state:
        st.session_state.uploader_key = 0

    uploads_1 = st.file_uploader(
        "Contratos ou fichas de reserva",
        type=["txt", "pdf", "docx"],
        accept_multiple_files=True,
        key=f"up_doc1_{st.session_state.uploader_key}",
        label_visibility="collapsed"
    )
    if uploads_1:
        for arq in uploads_1:
            st.session_state.lista_doc1[arq.name] = arq
        st.session_state.uploader_key += 1
        st.rerun()

    if st.session_state.lista_doc1:
        st.markdown(f"**Anexados ({len(st.session_state.lista_doc1)}):**")
        for nome_arq in list(st.session_state.lista_doc1.keys()):
            c_nome, c_rem = st.columns([5, 1])
            c_nome.write(f"📄 {nome_arq}")
            if c_rem.button("❌", key=f"rem1_{nome_arq}", help="Remover arquivo"):
                del st.session_state.lista_doc1[nome_arq]
                st.session_state.pop("ultimo_relatorio", None)
                st.rerun()

with col_d2:
    st.markdown("##### 📝 2. Respostas Forms (Pós-Evento)")
    st.caption("Envie **apenas 1 planilha** consolidada baixada do Google Forms.")
    doc2_file = st.file_uploader(
        "Planilha do Google Forms",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=False,
        key="up_doc2",
        label_visibility="collapsed"
    )

with col_d3:
    st.markdown("##### 💰 3. Planilha Financeira Mensal")
    st.warning("⚠️ Envie **apenas 1 planilha mensal** onde **cada linha é um evento**, identificado pela coluna **Nome do Evento**.")
    doc3_file = st.file_uploader(
        "Planilha Financeira Mensal",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=False,
        key="up_doc3",
        label_visibility="collapsed"
    )
    st.download_button(
        label="📥 Baixar Modelo de Planilha Financeira (.xlsx)",
        data=gerar_modelo_financeiro_bytes(),
        file_name="Modelo_Planilha_Financeira_Mensal.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

doc1_files = list(st.session_state.lista_doc1.values())

st.divider()

# --- BOTÃO ÚNICO E RELATÓRIO GERENCIAL ---
if st.button("🚀 Gerar Relatório Gerencial e Gráficos", type="primary", use_container_width=True):
    if not api_key:
        st.error("Insira sua API Key do Gemini na barra lateral.")
    elif not doc1_files or doc2_file is None:
        st.warning("Anexe pelo menos os Contratos (Coluna 1) e a Planilha do Forms (Coluna 2) para continuar.")
    else:
        with st.spinner("Processando dados e gerando análise..."):
            try:
                tem_financeiro = doc3_file is not None
                mapa_financeiro = {}

                if tem_financeiro:
                    df_fin_raw = pd.read_excel(doc3_file) if doc3_file.name.lower().endswith((".xlsx", ".xls")) else pd.read_csv(doc3_file)
                    df_fin_raw.columns = [str(c).strip() for c in df_fin_raw.columns]

                    colunas_lower = [c.lower() for c in df_fin_raw.columns]
                    tem_receita = any("receita" in c for c in colunas_lower)
                    tem_insumos = any(p in c for c in colunas_lower for p in ["água", "agua", "papel", "limpeza", "outros"])

                    if not tem_receita or not tem_insumos or len(df_fin_raw.columns) < 2:
                        aviso_modelo_padrao()
                        st.stop()

                    def pegar_num(row, palavras_chave):
                        for col in df_fin_raw.columns:
                            if any(p in col.lower() for p in palavras_chave):
                                raw_val = str(row[col]).replace("R$", "").strip()
                                if "," in raw_val and "." in raw_val:
                                    raw_val = raw_val.replace(".", "").replace(",", ".")
                                elif "," in raw_val:
                                    raw_val = raw_val.replace(",", ".")
                                val = pd.to_numeric(raw_val, errors="coerce")
                                return float(val) if pd.notna(val) else 0.0
                        return 0.0

                    for _, row in df_fin_raw.iterrows():
                        nome_ev = str(row.iloc[0]).strip()
                        if not nome_ev or nome_ev.lower() == "nan":
                            continue
                        rec = pegar_num(row, ["receita"])
                        agua = pegar_num(row, ["água", "agua"])
                        papel = pegar_num(row, ["papel"])
                        limp = pegar_num(row, ["limpeza"])
                        outros = pegar_num(row, ["outros"])
                        custo_tot = round(agua + papel + limp + outros, 2)
                        mapa_financeiro[nome_ev.lower()] = {
                            "receita": round(rec, 2),
                            "agua": round(agua, 2),
                            "papel": round(papel, 2),
                            "limpeza": round(limp, 2),
                            "outros": round(outros, 2),
                            "custo_total": custo_tot,
                            "saldo": round(rec - custo_tot, 2)
                        }

                texto_doc1 = mascarar_dados_pessoais(extrair_texto_lista(doc1_files))
                texto_doc2 = mascarar_dados_pessoais(extrair_texto_planilha_unica(doc2_file))
                texto_doc3 = mascarar_dados_pessoais(extrair_texto_planilha_unica(doc3_file)) if tem_financeiro else "Nenhuma planilha financeira enviada."

                prompt = f"""
                Você é um analista sênior de operações e finanças de eventos.
                Analise APENAS os {len(doc1_files)} contrato(s) anexado(s) na FONTE 1 e busque nas planilhas abaixo SOMENTE as linhas referentes a esse(s) {len(doc1_files)} evento(s).

                Regras obrigatórias:
                - A lista 'eventos' DEVE conter EXATAMENTE {len(doc1_files)} item(ns), correspondente(s) ao(s) contrato(s) na FONTE 1. Ignore completamente todos os outros eventos das planilhas.
                - Use exatamente o nome oficial do evento conforme consta nos contratos.
                - Se a FONTE 3 informar que nenhuma planilha financeira foi enviada, preencha os valores financeiros com 0.0.
                - PROIBIDO citar valores monetários em R$ ou porcentagens no 'resumo_executivo' e no 'diagnostico_financeiro'. Faça uma análise estritamente qualitativa.
                - Em 'problemas_identificados' e 'acoes_recomendadas', baseie-se ESTRITAMENTE nos fatos concretos relatados (atrasos, falhas de equipamentos, notas baixas e custos reais).

                === FONTE 1: CONTRATOS PRÉ-EVENTO ({len(doc1_files)} ARQUIVO(S)) ===
                {texto_doc1}

                === FONTE 2: PLANILHA GOOGLE FORMS (PÓS-EVENTO) ===
                {texto_doc2}

                === FONTE 3: PLANILHA FINANCEIRA MENSAL ===
                {texto_doc3}
                """

                client = genai.Client(api_key=api_key)
                response = client.models.generate_content(
                    model=modelo_escolhido,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=RelatorioGerencial,
                        temperature=0.0,
                        seed=42,
                    ),
                )

                rel = RelatorioGerencial.model_validate_json(response.text)

                # Trava de segurança: limita exatamente à quantidade de contratos anexados
                rel.eventos = rel.eventos[:len(doc1_files)]

                for ev in rel.eventos:
                    if tem_financeiro:
                        chave = ev.nome_evento.strip().lower()
                        fin_exato = mapa_financeiro.get(chave)
                        if not fin_exato:
                            for k, v in mapa_financeiro.items():
                                if k in chave or chave in k:
                                    fin_exato = v
                                    break
                        if fin_exato:
                            ev.receita_evento = fin_exato["receita"]
                            ev.custo_agua = fin_exato["agua"]
                            ev.custo_papel = fin_exato["papel"]
                            ev.custo_limpeza = fin_exato["limpeza"]
                            ev.outros_insumos = fin_exato["outros"]
                            ev.custo_total_evento = fin_exato["custo_total"]
                            ev.saldo_liquido_evento = fin_exato["saldo"]
                    else:
                        ev.receita_evento = 0.0
                        ev.custo_agua = 0.0
                        ev.custo_papel = 0.0
                        ev.custo_limpeza = 0.0
                        ev.outros_insumos = 0.0
                        ev.custo_total_evento = 0.0
                        ev.saldo_liquido_evento = 0.0

                    ev.pontual = "no horário" in ev.status_pontualidade.lower()
                    ev.estrutura_conforme = "conforme" in ev.status_entrega_estrutura.lower() and "parcial" not in ev.status_entrega_estrutura.lower()

                rel.total_eventos = len(rel.eventos)
                if rel.total_eventos > 0:
                    rel.indice_pontualidade_percentual = round((sum(1 for e in rel.eventos if e.pontual) / rel.total_eventos) * 100, 1)
                    rel.conformidade_infraestrutura_percentual = round((sum(1 for e in rel.eventos if e.estrutura_conforme) / rel.total_eventos) * 100, 1)
                    rel.media_satisfacao_geral = round(sum(e.nota_satisfacao_geral for e in rel.eventos) / rel.total_eventos, 1)
                    rel.media_nps = round(sum(e.nps_nota for e in rel.eventos) / rel.total_eventos, 1)
                    rel.receita_total_periodo = round(sum(e.receita_evento for e in rel.eventos), 2)
                    rel.custo_total_periodo = round(sum(e.custo_total_evento for e in rel.eventos), 2)
                    rel.saldo_liquido_periodo = round(rel.receita_total_periodo - rel.custo_total_periodo, 2)
                    rel.custo_medio_por_evento = round(rel.custo_total_periodo / rel.total_eventos, 2)

                if tem_financeiro:
                    rel.resumo_executivo = (
                        f"No período de {rel.total_eventos} evento(s), a receita total foi de R$ {rel.receita_total_periodo:,.2f}, "
                        f"com custo de insumos de R$ {rel.custo_total_periodo:,.2f} e saldo líquido de R$ {rel.saldo_liquido_periodo:,.2f} "
                        f"(pontualidade de {rel.indice_pontualidade_percentual:.1f}% e conformidade de {rel.conformidade_infraestrutura_percentual:.1f}%).\n\n"
                        + rel.resumo_executivo
                    )
                else:
                    rel.resumo_executivo = (
                        f"No período de {rel.total_eventos} evento(s) analisado(s), a pontualidade foi de {rel.indice_pontualidade_percentual:.1f}%, "
                        f"conformidade de infraestrutura de {rel.conformidade_infraestrutura_percentual:.1f}%, satisfação média de {rel.media_satisfacao_geral:.1f}/5.0 "
                        f"e NPS médio de {rel.media_nps:.1f}/10.\n\n"
                        + rel.resumo_executivo
                    )

                st.session_state["ultimo_relatorio"] = rel
                st.session_state["modo_financeiro"] = tem_financeiro

            except st.runtime.scriptrunner.StopException:
                raise
 
            except Exception as e:
                erro_str = str(e).lower()
                if "503" in erro_str or "unavailable" in erro_str or "high demand" in erro_str:
                    st.warning("⏳ Erro no servidor do Google (alta demanda no momento). Tente novamente em alguns minutos.")
                elif "429" in erro_str or "quota" in erro_str:
                    st.warning("⏳ Limite temporário de requisições da API atingido. Aguarde 1 minuto e tente novamente.")
                elif "api_key" in erro_str or "400" in erro_str or "403" in erro_str:
                    st.error("🔑 Chave de API inválida ou sem permissão. Verifique sua API Key do Gemini na barra lateral.")
                else:
                    st.error(f"Erro ao processar análise: {e}")

if "ultimo_relatorio" in st.session_state:
    rel = st.session_state["ultimo_relatorio"]
    modo_fin = st.session_state.get("modo_financeiro", False)

    st.success(f"Análise concluída ({rel.total_eventos} evento(s) cruzado(s) com sucesso)")
    st.info(f"**Parecer Executivo:** {rel.resumo_executivo}")

    # Linha 1 de KPIs: Operação e Satisfação Real
    st.markdown("#### 📌 KPIs de Execução Operacional e Satisfação")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Índice de Pontualidade", f"{rel.indice_pontualidade_percentual:.1f}%", f"{rel.total_eventos} evento(s)")
    k2.metric("Conformidade Estrutura", f"{rel.conformidade_infraestrutura_percentual:.1f}%")
    k3.metric("Satisfação Geral Média", f"{rel.media_satisfacao_geral:.1f} / 5.0")
    k4.metric("NPS Médio", f"{rel.media_nps:.1f} / 10")

    # Linha 2 de KPIs: Fechamento Financeiro (apenas se planilha financeira foi enviada)
    if modo_fin:
        st.markdown("#### 💰 Fechamento Financeiro do Período")
        f1, f2, f3, f4 = st.columns(4)
        f1.metric("Receita Total", f"R$ {rel.receita_total_periodo:,.2f}")
        f2.metric("Custo Total Insumos", f"R$ {rel.custo_total_periodo:,.2f}")
        f3.metric("Saldo Líquido", f"R$ {rel.saldo_liquido_periodo:,.2f}")
        f4.metric("Custo Médio / Evento", f"R$ {rel.custo_medio_por_evento:,.2f}")

    df_eventos = pd.DataFrame([ev.model_dump() for ev in rel.eventos])

    # Gráficos por Evento
    st.markdown("#### 📈 Comparativo Visual por Evento")
    g1, g2 = st.columns(2)

    with g1:
        st.caption("Notas de Qualidade por Evento (Escala 1 a 5)")
        df_qual = df_eventos[["nome_evento", "nota_estrutura", "nota_equipe_tecnica", "nota_satisfacao_geral"]].melt(
            id_vars="nome_evento", var_name="Indicador", value_name="Nota"
        )
        df_qual["Indicador"] = df_qual["Indicador"].replace({
            "nota_estrutura": "Estrutura",
            "nota_equipe_tecnica": "Equipe Técnica",
            "nota_satisfacao_geral": "Satisfação Geral"
        })
        base_qual = alt.Chart(df_qual).encode(
            y=alt.Y("nome_evento:N", title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X("Nota:Q", title="Nota (1 a 5)", scale=alt.Scale(domain=[0, 5.8])),
            yOffset="Indicador:N"
        )
        bar_qual = base_qual.mark_bar(cornerRadiusEnd=4).encode(
            color=alt.Color("Indicador:N", title=None, legend=alt.Legend(orient="top")),
            tooltip=["nome_evento", "Indicador", "Nota"]
        )
        text_qual = base_qual.mark_text(align="left", dx=6, color="white", fontWeight="bold" ).encode(
            text="Nota:Q"
        )
        st.altair_chart((bar_qual + text_qual).properties(height=300), use_container_width=True)

    with g2:
        st.caption("NPS por Evento (Escala 0 a 10)")
        base_nps = alt.Chart(df_eventos).encode(
            y=alt.Y("nome_evento:N", title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X("nps_nota:Q", title="Nota NPS (0 a 10)", scale=alt.Scale(domain=[0, 11.5]))
        )
        bar_nps = base_nps.mark_bar(cornerRadiusEnd=4).encode(
            color=alt.Color("classificacao_nps:N", title="Perfil NPS", legend=alt.Legend(orient="top")),
            tooltip=["nome_evento", "nps_nota", "classificacao_nps"]
        )
        text_nps = base_nps.mark_text(align="left", dx=6, color="white", fontWeight="bold" ).encode(
            text="nps_nota:Q"
        )
        st.altair_chart((bar_nps + text_nps).properties(height=300), use_container_width=True)

    # Gráficos Financeiros (apenas se planilha financeira foi enviada)
    if modo_fin:
        st.markdown("#### 📊 Análise Financeira por Evento e Insumos")
        gf1, gf2 = st.columns(2)

        with gf1:
            st.caption("Receita vs. Custo de Insumos vs. Saldo por Evento (R$)")
            df_fin_ev = df_eventos[["nome_evento", "receita_evento", "custo_total_evento", "saldo_liquido_evento"]].melt(
                id_vars="nome_evento", var_name="Tipo", value_name="Valor"
            )
            df_fin_ev["Tipo"] = df_fin_ev["Tipo"].replace({
                "receita_evento": "Receita",
                "custo_total_evento": "Custo Insumos",
                "saldo_liquido_evento": "Saldo Líquido"
            })
            df_fin_ev["Texto"] = df_fin_ev["Valor"].apply(lambda v: f"R$ {v:,.2f}")
            max_val_ev = max(df_fin_ev["Valor"].max(), 1)
            base_fin_ev = alt.Chart(df_fin_ev).encode(
                y=alt.Y("nome_evento:N", title=None, axis=alt.Axis(labelLimit=260)),
                x=alt.X("Valor:Q", title="Valor (R$)", scale=alt.Scale(domain=[min(0, df_fin_ev["Valor"].min()), max_val_ev * 1.25])),
                yOffset="Tipo:N"
            )
            bar_fin_ev = base_fin_ev.mark_bar(cornerRadiusEnd=4).encode(
                color=alt.Color("Tipo:N", title=None, legend=alt.Legend(orient="top")),
                tooltip=["nome_evento", "Tipo", "Texto"]
            )
            text_fin_ev = base_fin_ev.mark_text(align="left", dx=6, color="white", fontWeight="bold" ).encode(
                text="Texto:N"
            )
            st.altair_chart((bar_fin_ev + text_fin_ev).properties(height=300), use_container_width=True)

        with gf2:
            st.caption("Gasto Total por Categoria de Insumo no Período (R$)")
            tot_agua = float(df_eventos["custo_agua"].sum())
            tot_papel = float(df_eventos["custo_papel"].sum())
            tot_limpeza = float(df_eventos["custo_limpeza"].sum())
            tot_outros = float(df_eventos["outros_insumos"].sum())
            df_insumos = pd.DataFrame({
                "Insumo": ["Água Mineral", "Papel Hig./Toalha", "Material Limpeza", "Outros Insumos"],
                "Gasto": [tot_agua, tot_papel, tot_limpeza, tot_outros],
                "Texto": [f"R$ {v:,.2f}" for v in [tot_agua, tot_papel, tot_limpeza, tot_outros]]
            })
            max_ins = max(tot_agua, tot_papel, tot_limpeza, tot_outros, 1)
            base_ins = alt.Chart(df_insumos).encode(
                y=alt.Y("Insumo:N", sort=None, title=None, axis=alt.Axis(labelLimit=200)),
                x=alt.X("Gasto:Q", title="Gasto Total (R$)", scale=alt.Scale(domain=[0, max_ins * 1.25]))
            )
            bar_ins = base_ins.mark_bar(cornerRadiusEnd=4).encode(
                color=alt.Color("Insumo:N", legend=None),
                tooltip=["Insumo", "Texto"]
            )
            text_ins = base_ins.mark_text(align="left", dx=6, color="white", fontWeight="bold" ).encode(
                text="Texto:N"
            )
            st.altair_chart((bar_ins + text_ins).properties(height=300), use_container_width=True)

    # Tabela Consolidada por Evento
    st.markdown("#### 📋 Tabela Consolidada por Evento")
    if modo_fin:
        df_tabela = df_eventos[[
            "nome_evento", "data_evento", "porte_estimado",
            "status_pontualidade", "status_entrega_estrutura",
            "nota_estrutura", "nota_equipe_tecnica", "nota_satisfacao_geral",
            "nps_nota", "classificacao_nps",
            "receita_evento", "custo_total_evento", "saldo_liquido_evento",
            "comentario_cliente"
        ]].copy()
        df_tabela.columns = [
            "Evento", "Data", "Porte Estimado",
            "Pontualidade", "Estrutura",
            "Nota Estrutura", "Nota Equipe", "Satisfação Geral",
            "NPS", "Perfil NPS",
            "Receita (R$)", "Custo Insumos (R$)", "Saldo Líquido (R$)",
            "Feedback do Cliente"
        ]
    else:
        df_tabela = df_eventos[[
            "nome_evento", "data_evento", "porte_estimado",
            "status_pontualidade", "status_entrega_estrutura",
            "nota_estrutura", "nota_equipe_tecnica", "nota_satisfacao_geral",
            "nps_nota", "classificacao_nps", "comentario_cliente"
        ]].copy()
        df_tabela.columns = [
            "Evento", "Data", "Porte Estimado",
            "Pontualidade", "Estrutura",
            "Nota Estrutura", "Nota Equipe", "Satisfação Geral",
            "NPS", "Perfil NPS", "Feedback do Cliente"
        ]
    st.dataframe(df_tabela, use_container_width=True, hide_index=True)

    # Diagnóstico e Plano de Melhoria
    st.markdown("#### 💡 Diagnóstico e Recomendações para a Gestão")
    if modo_fin:
        st.write(f"**Análise Financeira:** {rel.diagnostico_financeiro}")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**⚠️ Problemas Identificados**")
        for p in rel.problemas_identificados:
            st.write(f"- {p}")
    with c2:
        st.markdown("**🎯 Ações Recomendadas**")
        for r in rel.acoes_recomendadas:
            st.write(f"- {r}")

    # Exportação Excel
    df_resumo_geral = pd.DataFrame([{
        "Eventos Analisados": rel.total_eventos,
        "Indice Pontualidade (%)": round(rel.indice_pontualidade_percentual, 2),
        "Conformidade Estrutura (%)": round(rel.conformidade_infraestrutura_percentual, 2),
        "Satisfacao Media (1-5)": round(rel.media_satisfacao_geral, 2),
        "NPS Medio (0-10)": round(rel.media_nps, 2),
        "Parecer Executivo": rel.resumo_executivo
    }])

    abas_excel = {
        "Consolidado_Por_Evento": df_tabela,
        "Resumo_Gerencial": df_resumo_geral
    }

    if modo_fin:
        df_custos_detalhe = df_eventos[[
            "nome_evento", "data_evento", "receita_evento",
            "custo_agua", "custo_papel", "custo_limpeza", "outros_insumos",
            "custo_total_evento", "saldo_liquido_evento"
        ]].copy()
        df_custos_detalhe.columns = [
            "Evento", "Data", "Receita (R$)",
            "Agua Mineral (R$)", "Papel Hig./Toalha (R$)", "Material Limpeza (R$)", "Outros Insumos (R$)",
            "Custo Total (R$)", "Saldo Liquido (R$)"
        ]
        abas_excel["Custos_Detalhados_Evento"] = df_custos_detalhe

    excel_completo = gerar_excel_bytes(abas_excel)

    st.download_button(
        label="📥 Baixar Relatório Gerencial Completo (.xlsx)",
        data=excel_completo,        file_name="Relatorio_Gerencial_Eventos.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
