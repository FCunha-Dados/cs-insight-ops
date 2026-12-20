# 📊 CS Insight — Copiloto Analítico de Onboarding e Retenção

Aplicação web desenvolvida em Python e Streamlit para apoiar operações de **Customer Success (CS Ops)** no monitoramento de SLA de Onboarding, análise de Churn e geração de planos de ação baseados em dados.

🔗 **Acesse o aplicativo ao vivo:** [cs-insight-ops.streamlit.app](https://cs-insight-ops.streamlit.app)

---

## 🎯 Problema Resolvido
Em operações de CS, indicadores quantitativos (prazo de ativação, cancelamentos e receita) costumam ficar isolados em planilhas, enquanto o contexto qualitativo (atas de reunião, relatórios e playbooks) fica disperso em documentos de texto. O **CS Insight** consolida essas duas frentes em um fluxo único, rápido e seguro.

## ⚙️ Funcionalidades Principais
* **Mapeamento Dinâmico de Colunas:** Permite conectar planilhas (`.csv` ou `.xlsx`) de diferentes formatos sem necessidade de tratamento manual prévio.
* **Cálculos Determinísticos (Python/Pandas):** Métricas financeiras e operacionais — como *Time-to-Value (TTV)*, *Backlog de SLA*, *Logo Churn*, *Revenue Churn* e *Análise de Coorte* — são calculadas via código para garantir precisão matemática absoluta.
* **Governança e Proteção LGPD:** Antes de qualquer dado qualitativo ser enviado à IA, o sistema aplica higienização automática via Regex (mascarando CPFs, CNPJs, RGs, e-mails, telefones, valores monetários, IDs e dados bancários/PIX) combinada com um filtro customizável de nomes próprios.
* **Diagnóstico Executivo & Plano 5W2H:** Integração com Google Gemini para cruzar métricas e documentos internos, gerando diagnósticos acionáveis e exportação direta para Excel (`.xlsx`).

## 🛠️ Tecnologias Utilizadas
* **Interface & Visualização:** Streamlit, Plotly
* **Processamento de Dados:** Python, Pandas
* **Inteligência Artificial:** Google GenAI SDK (Gemini)
* **Leitura & Exportação de Arquivos:** PyPDF, python-docx, OpenPyXL
