import pandas as pd
import streamlit as st
from collections import Counter
from datetime import datetime
from engine import audit_file, make_pdf_report, APP_VERSION

# ---------------------------- Interface ----------------------------
st.set_page_config(page_title="Auditor 5x2", page_icon="📋", layout="wide")
st.markdown("""
<style>
.block-container{padding-top:1.8rem;max-width:1450px}
.hero{background:linear-gradient(135deg,#101827,#263449);padding:26px 30px;border-radius:18px;color:#fff;margin-bottom:18px}
.hero h1{color:#fff;margin:0;font-size:2rem}.hero p{color:#cbd5e1;margin:7px 0 0}
div[data-testid="stMetric"]{background:#f8fafc;border:1px solid #e2e8f0;padding:13px;border-radius:12px}
</style>
""", unsafe_allow_html=True)
st.markdown('<div class="hero"><h1>📋 AUDITOR 5x2</h1><p>Auditoria de escalas • análise individual • ciclo completo • versão '+APP_VERSION+'</p></div>', unsafe_allow_html=True)
st.write("Importe a planilha padrão. O sistema mantém a aba original, destaca os apontamentos e acrescenta **AUDITORIA - CORREÇÕES**.")
with st.sidebar:
    st.header("Parâmetros")
    weekly_limit = st.number_input("Limite semanal (horas)", min_value=1, max_value=60, value=42)
    max_consecutive = st.number_input("Máximo de dias consecutivos no 5x2", min_value=1, max_value=10, value=5)
    transition_limit = st.number_input("Máximo na transição 6x1", min_value=1, max_value=10, value=6)
    sunday_hours = st.number_input("Domingo efetivamente trabalhado (horas)", min_value=0, max_value=12, value=6)
    apprentice_daily = st.number_input("Referência diária do aprendiz (horas)", min_value=1, max_value=8, value=4)
    holidays = st.text_input("Fechamentos adicionais (dd/mm/aaaa; separados por vírgula)", "")
    st.caption("Os dias com 'FECHADO' no cabeçalho são reconhecidos automaticamente. Não altere parâmetros sem validar as regras da unidade.")

uploaded = st.file_uploader("Planilha de escala (.xlsx)", type=["xlsx"])
if uploaded:
    st.success(f"Arquivo carregado: {uploaded.name}")
    if st.button("Executar auditoria", type="primary", use_container_width=True):
        extra = set()
        for raw in holidays.split(","):
            try:
                extra.add(datetime.strptime(raw.strip(), "%d/%m/%Y").date())
            except Exception:
                if raw.strip(): st.warning(f"Data ignorada por formato inválido: {raw.strip()}")
        try:
            with st.spinner("Conferindo colaboradores, folgas, jornadas e semanas consecutivas..."):
                excel_bytes, issues, meta = audit_file(uploaded.getvalue(), weekly_limit, max_consecutive, transition_limit, sunday_hours, apprentice_daily, extra)
                pdf_bytes = make_pdf_report(issues, meta, uploaded.name)
            st.session_state["result"] = {"excel":excel_bytes,"pdf":pdf_bytes,"issues":issues,"meta":meta,"filename":uploaded.name}
        except Exception as exc:
            st.error(f"Falha na auditoria: {exc}")

if "result" in st.session_state:
    result=st.session_state["result"]
    issues=result["issues"]
    errors=sum(x["classification"]=="ERRO" for x in issues)
    alerts=sum(x["classification"]=="ATENÇÃO" for x in issues)
    a,b,c,d=st.columns(4)
    a.metric("Colaboradores",result["meta"]["employees"])
    b.metric("Erros",errors)
    c.metric("Atenções",alerts)
    d.metric("Apontamentos",len(issues))
    if errors: st.error(f"{errors} ocorrências classificadas como ERRO.")
    elif alerts: st.warning("Nenhum erro automático identificado; há pontos que exigem conferência.")
    else: st.success("Nenhuma inconsistência identificada pelas regras executadas.")
    x,y=st.columns(2)
    x.download_button("Baixar Excel auditado",result["excel"],"ESCALA_AUDITADA_5X2.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary",use_container_width=True)
    y.download_button("Baixar relatório PDF",result["pdf"],"RELATORIO_AUDITORIA_5X2.pdf","application/pdf",use_container_width=True)
    if issues:
        frame=pd.DataFrame([{k:v for k,v in x.items() if k!="_key"} for x in issues])
        st.subheader("Apontamentos encontrados")
        st.dataframe(frame,hide_index=True,use_container_width=True)
        st.download_button("Baixar apontamentos CSV",frame.to_csv(index=False).encode("utf-8-sig"),"APONTAMENTOS_5X2.csv","text/csv")
    else:
        st.success("Checklist executado sem apontamentos.")
    st.caption("Ferramenta de apoio à conferência. A classificação automatizada não substitui a validação humana nem a análise de contrato, CCT/ACT e regras específicas da unidade.")
else:
    st.info("Aguardando planilha. Modelo reconhecido: aba 'Escala 5x2', código e colaborador nas colunas A/B, datas na linha 6 e quatro semanas em N:T, V:AB, AD:AJ e AL:AR.")
st.divider()
st.caption("AUDITOR 5x2 • Processamento em memória • Sem banco de dados ou armazenamento permanente de planilhas nesta versão.")
