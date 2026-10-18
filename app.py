"""Automação de Conferência de Escalas 2.1 — executar com streamlit run app.py"""
from datetime import date, timedelta
from hashlib import sha256
import re

import streamlit as st
from core import Config, process_files, export_xlsx

st.set_page_config(page_title="Automação de Conferência de Escalas", page_icon="📋", layout="wide")
st.title("📋 Automação de Conferência de Escalas")
st.caption("Escala da Unidade • Banco oficial como fonte da verdade • Planilha modelo com fórmulas preservadas")

with st.sidebar:
    st.subheader("Parâmetros")
    st.text_input("Escala da Unidade", value="Identificada automaticamente no arquivo", disabled=True)
    competencia = st.text_input("Competência (AAAA-MM)", value="2026-10", help="Mês ao qual pertencem os plantões da escala")
    valido = bool(re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])", competencia))
    if not valido:
        st.error("Use competência no formato AAAA-MM (exemplo: 2026-10).")
    if valido:
        year,month=map(int,competencia.split("-"))
        previous=date(year-1,12,20) if month==1 else date(year,month-1,20)
        st.caption(f"Referência prevista pelo modelo: {previous:%d/%m/%Y}")
    else:
        previous=date.today()
    data_banco=st.date_input("Data de referência do banco",value=previous,format="DD/MM/YYYY")
    divergence= valido and data_banco!=previous
    if divergence:
        st.warning("Data-base diferente da orientação do modelo (dia 20 do mês anterior).")
        accept=st.checkbox("Confirmo o uso desta versão do banco mesmo com data diferente", value=False)
    else:
        accept=True
    st.info("A conferência de carga horária é feita apenas para profissionais ATIVOS no banco. Licenças e outros status continuam na conferência cadastral.")

st.subheader("1. Importar arquivos")
a,b,c=st.columns(3)
with a:
    banco=st.file_uploader("Banco de dados oficial", type=["xlsx"],key="bank")
with b:
    escala=st.file_uploader("Escala da Unidade",type=["xlsx","xlsm"],key="scale",help="HECC: aba CONSOLIDADO. Outros formatos aceitos: ESCALA - GERAL ou ESCALA padronizada.")
with c:
    modelo=st.file_uploader("Planilha modelo de conferência",type=["xlsx"],key="template",help="Arquivo fixo com abas CH, ESCALA e VERIFICAÇÕES.")

if "resultado" in st.session_state:
    previous_state=st.session_state["resultado"]["parametros"]
    changed=previous_state["COMPETENCIA"]!=competencia or previous_state.get("DATA_BANCO_DECLARADA")!=data_banco.isoformat()
    if all((banco,escala,modelo)):
        changed=changed or any(sha256(upload.getvalue()).hexdigest()!=previous_state.get(field) for upload,field in [(banco,"SHA256_BANCO"),(escala,"SHA256_ESCALA"),(modelo,"SHA256_MODELO")])
    else:changed=True
    if changed:
        st.session_state.pop("resultado",None)
        st.info("Arquivos ou parâmetros alterados: execute novamente a conferência.")

if st.button("▶ Processar conferência",type="primary",use_container_width=True,disabled=not(all((banco,escala,modelo)) and valido)):
    if not accept:
        st.error("Confirme a data-base divergente na barra lateral.")
    else:
        try:
            with st.spinner("Importando, reconciliando cadastros e conferindo carga horária..."):
                out=process_files(banco.getvalue(),escala.getvalue(),modelo.getvalue(),Config(competencia=competencia))
                out["parametros"].update({"DATA_BANCO_DECLARADA":data_banco.isoformat(),"DATA_BANCO_ESPERADA":previous.isoformat(),
                                         "DATA_CONFORME_MODELO":"SIM" if not divergence else "NAO"})
                st.session_state["resultado"]=out
        except (ValueError,TypeError) as exc:
            st.session_state.pop("resultado",None)
            st.error(f"Falha na validação dos arquivos: {exc}")
        except Exception as exc:
            st.session_state.pop("resultado",None)
            st.exception(exc)
            st.error("Falha inesperada. Não altere o modelo para contornar o erro; contate o responsável técnico.")

if "resultado" not in st.session_state:
    st.info("Selecione os três arquivos. Nenhum documento original será alterado. Após o processamento, revise CH e ocorrências antes de exportar.")
    st.stop()

result=st.session_state["resultado"]
st.success(f"Unidade identificada: {result['unidade']} • Escala processada")
summary=result["resumo"]
main=st.tabs(["📊 Visão geral","🕒 CH dos ativos","⚠️ Inconsistências","🛠️ Correções realizadas","🧾 Auditoria","⬇️ Exportação"])
with main[0]:
    st.subheader("2. Resultado geral")
    kpis=st.columns(5)
    for col,label,value in zip(kpis,["Linhas da escala","Ativos no banco","Correções registradas","CH fora da tolerância","Ocorrências"],
        [summary.get("LINHAS_ESCALA",0),summary.get("CADASTROS_ATIVOS",0),summary.get("CORRECOES_REGISTRADAS",0),summary.get("VERIFICAR_CH",0)+summary.get("VERIFICAR_CH_COM_OBSERVACAO",0),summary.get("OCORRENCIAS_UNICAS",0)]):
        col.metric(label,value)
    st.dataframe([{"INDICADOR":key,"QUANTIDADE":value} for key,value in summary.items()],hide_index=True,use_container_width=True)
    st.caption("Dados cadastrais são corrigidos apenas quando dois sinais de identidade coincidem e o vínculo é inequívoco.")
with main[1]:
    st.subheader("3. Carga horária — funcionários ATIVOS")
    st.caption("CH contratual e ajustada em horas por semana. Análise considera K (OBSERVAÇÃO), L (ESCALA) e marcadores de ausência; valor positivo = acima, negativo = abaixo. A justificativa não equivale à aprovação da divergência.")
    statuses=sorted({r["RESULTADO"] for r in result["ch"]})
    chosen=st.multiselect("Filtrar por resultado",statuses,default=statuses)
    filtered=[r for r in result["ch"] if r["RESULTADO"] in chosen]
    st.dataframe(filtered,hide_index=True,use_container_width=True,height=540)
    st.warning("RDC sem percentual explícito exige confirmação. COMPL/COMP. indicam possível complementação/compensação, mas não criam horas no cálculo. Férias e licenças contextualizam a ausência, mas não abonam automaticamente a CH.")
    st.caption("A coluna APURACAO_COL_AB reproduz o motivo para a aba VERIFICAÇÕES!AB. No Excel, AB também acompanha o recálculo da fórmula Z.")
with main[2]:
    st.subheader("4. Divergências e pendências")
    severity=st.selectbox("Gravidade",["TODAS","ALTA","MEDIA","BAIXA"])
    masked=st.checkbox("Mascarar identificadores sensíveis na tela",value=True)
    items=[o.copy() for o in result["ocorrencias"] if severity=="TODAS" or o["GRAVIDADE"]==severity]
    if masked:
        for it in items:
            if it.get("CAMPO")=="CPF":
                for field in ("RECEBIDO","REFERENCIA"):
                    s=str(it.get(field, "")); it[field]="***"+s[-4:] if s else ""
    st.dataframe(items,hide_index=True,use_container_width=True,height=520)
with main[3]:
    st.subheader("5. Alterações efetivamente aplicadas")
    st.dataframe(result["correcoes"],hide_index=True,use_container_width=True,height=500)
    st.caption("Correções são aplicadas apenas à cópia exportada. A origem nunca é modificada.")
with main[4]:
    st.subheader("6. Parâmetros e rastreabilidade")
    st.dataframe([{"PARAMETRO":k,"VALOR":v} for k,v in result["parametros"].items()],hide_index=True,use_container_width=True)
    st.warning("O modelo exportado contém fórmulas do Excel, cujo resultado é recalculado quando o arquivo for aberto em editor de planilhas compatível. A aba CH_ANALISE já contém a análise em horas calculada pelo Python.")
with main[5]:
    st.subheader("7. Baixar conferência no modelo original")
    st.write("O Excel mantém as abas CH, ESCALA, VERIFICAÇÕES e OCORRÊNCIAS do modelo, com dados preenchidos nas colunas de entrada. As fórmulas originais (inclusive Z e AA de VERIFICAÇÕES e AB de ESCALA) são preservadas. A coluna VERIFICAÇÕES!AB (STATUS APURAÇÃO) recebe uma fórmula auxiliar de contexto e pendências, com base na análise de K, L e CH.")
    st.write("Inclui também CH_ANALISE, INCONSISTENCIAS_APP, CORRECOES_APP, AUDITORIA_APP e RESUMO_APP.")
    try:
        with st.spinner("Montando cópia da planilha modelo (sem alterar as fórmulas)..."):
            data=export_xlsx(result,modelo.getvalue())
        st.download_button("⬇️ Baixar planilha de conferência preenchida",data=data,
            file_name=f"CONFERENCIA_ESCALAS_{result['unidade']}_{competencia}_MODELO_PREENCHIDO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)
    except Exception as exc:
        st.error(f"Erro ao montar o arquivo de exportação: {exc}")
        st.caption("Confira se o arquivo de modelo é o original e envie a mensagem ao suporte.")
