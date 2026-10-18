"""Automação de Conferência de Escalas 2.1 — reconciliação de escalas e preenchimento do modelo.

Fonte da verdade cadastral: banco de admissoes. Fonte da regra de CH e formulas:
planilha modelo. Este modulo nao grava nem altera os arquivos de entrada.
"""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from hashlib import sha256
from io import BytesIO
from copy import copy
import re
import unicodedata
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils.datetime import from_excel

EXCLUDED = {"DESLIGADO", "ADMISSAO CANCELADA", "INATIVO", "INATIVOS"}
SCALE_COLUMNS = ["UNIDADE", "TIPO_UNIDADE", "CARGO", "SETOR", "NOME", "ID", "MATRICULA", "CPF", "VINCULO", "CONSELHO", "OBSERVACAO", "ESCALA", "HORARIO", "INICIO", "FIM"]
BANK_COLUMNS = ["ID", "NOME", "CARGO", "VINCULO", "MATRICULA", "UNIDADE_SIGRH", "UNIDADE", "STATUS", "ADMISSAO", "DESLIGAMENTO", "MOTIVO", "PIS", "CPF", "RG", "CONSELHO"]
CORRECTABLE = ("ID", "CPF", "MATRICULA", "NOME", "CARGO", "VINCULO", "CONSELHO")
INPUT_COLS = set(range(1, 16))


@dataclass(frozen=True)
class Config:
    competencia: str = "2026-10"
    tolerancia_horas: float = 7.2  # Formula original: 0,3 dia
    limite_plantao_horas: float = 24.0  # Triagem, nao limite legal


def norm_text(value: Any) -> str:
    if value is None:
        return ""
    s = unicodedata.normalize("NFKD", str(value).replace("\u00a0", " "))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().upper()


def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def digits(value: Any) -> str:
    return re.sub(r"\D", "", text(value))


def norm_code(value: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", norm_text(value))


def cpf(value: Any) -> str:
    value = digits(value)
    # CPF armazenado como numero Excel perde zeros iniciais.
    return value.zfill(11) if 9 <= len(value) <= 11 else value


def normalized(row: dict, field: str) -> str:
    if field == "CPF":
        return cpf(row.get(field))
    if field in ("ID", "MATRICULA"):
        return digits(row.get(field))
    if field == "CONSELHO":
        return norm_code(row.get(field))
    return norm_text(row.get(field))


def official_value(rec: dict, field: str) -> str:
    if field == "CPF":
        return cpf(rec.get(field))
    if field in ("MATRICULA", "ID"):
        return digits(rec.get(field))
    if field == "CONSELHO":
        return norm_code(rec.get(field))
    return text(rec.get(field))


def read_bank(blob: bytes) -> list[dict]:
    wb = load_workbook(BytesIO(blob), read_only=True, data_only=True)
    try:
        name = "BANCO DE DADOS CONSOLIDADO"
        if name not in wb.sheetnames:
            raise ValueError(f"Banco: aba obrigatoria '{name}' nao encontrada")
        ws = wb[name]
        header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        checks = {2: "ID FUNCIONAL", 6: "MATRICULA", 8: "UNIDADE", 9: "STATUS", 14: "CPF"}
        for idx, expected in checks.items():
            if norm_text(header[idx]) != expected:
                raise ValueError(f"Banco: cabecalho da coluna {idx+1} mudou (esperado: {expected})")
        rows = []
        for i, cells in enumerate(ws.iter_rows(min_row=2, min_col=3, max_col=17, values_only=True), 2):
            row = dict(zip(BANK_COLUMNS, cells))
            if not (normalized(row, "ID") or normalized(row, "CPF") or normalized(row, "MATRICULA")):
                continue
            row["_linha"] = i
            rows.append(row)
        return rows
    finally:
        wb.close()


def _scale_location(wb):
    candidates = [("CONSOLIDADO", 9), ("ESCALA - GERAL", 1), ("ESCALA", 3), ("ESCALA", 1)]
    for name, hr in candidates:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        header = next(ws.iter_rows(min_row=hr, max_row=hr, max_col=15, values_only=True))
        checkpoints = {0: "UNIDADE", 2: "CARGO", 6: "MATRICULA", 13: "INICIO", 14: "FIM"}
        if all(norm_text(header[i]) == val for i, val in checkpoints.items()):
            return ws, hr
    raise ValueError("Escala sem aba compativel: esperado CONSOLIDADO (linha 9), ESCALA - GERAL (linha 1) ou ESCALA padronizada")


def read_scale(blob: bytes) -> tuple[list[dict], str]:
    wb = load_workbook(BytesIO(blob), read_only=True, data_only=True)
    try:
        ws, hr = _scale_location(wb)
        rows = []
        units = Counter()
        for number, values in enumerate(ws.iter_rows(min_row=hr + 1, max_col=15, values_only=True), hr + 1):
            rec = dict(zip(SCALE_COLUMNS, values))
            if not any(rec.get(k) not in (None, "") for k in ("ID", "CPF", "MATRICULA", "NOME")):
                continue
            rec["_linha"] = number
            rows.append(rec)
            if norm_text(rec.get("UNIDADE")):
                units[norm_text(rec["UNIDADE"])] += 1
        if not rows:
            raise ValueError("Nenhum profissional/plantao encontrado na escala")
        if len(units) != 1:
            raise ValueError("A escala deve ter uma unica unidade; foram encontradas: " + ", ".join(sorted(units)))
        return rows, units.most_common(1)[0][0]
    finally:
        wb.close()


def read_ch(blob: bytes) -> dict[str, float]:
    wb = load_workbook(BytesIO(blob), read_only=True, data_only=True)
    try:
        for s in ("CH", "ESCALA", "VERIFICAÇÕES"):
            if s not in wb.sheetnames:
                raise ValueError(f"Modelo: aba obrigatoria '{s}' nao encontrada")
        result = {}
        ws = wb["CH"]
        for i, (cargo, _, value) in enumerate(ws.iter_rows(min_row=2, min_col=1, max_col=3, values_only=True), 2):
            if not cargo:
                continue
            try:
                hours = value.total_seconds()/3600 if isinstance(value, timedelta) else float(value)*24
                if not 0 < hours <= 168:
                    raise ValueError("fora de 0-168h")
            except (TypeError, ValueError) as exc:
                raise ValueError(f"CH invalida no cargo {cargo}, linha {i}: {value!r}") from exc
            key = norm_text(cargo)
            if key in result and abs(result[key]-hours) > 1e-6:
                raise ValueError(f"CH conflitante para cargo repetido: {cargo}")
            result.setdefault(key, hours)
        return result
    finally:
        wb.close()


def to_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        try:
            result = from_excel(value)
            return result if isinstance(result, datetime) else None
        except (ValueError, TypeError, OverflowError):
            return None
    if isinstance(value, str):
        s=value.strip()
        if re.fullmatch(r"\d{4,6}(?:\.\d+)?", s):
            return to_datetime(float(s))
        for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
            try: return datetime.strptime(s,fmt)
            except ValueError: pass
    return None


def excel_weeknum_sunday(d: date) -> int:
    first=date(d.year,1,1)
    return 1+((d.timetuple().tm_yday-1+(first.weekday()+1)%7)//7)


def build_identity_index(bank: list[dict]):
    indexes={key:defaultdict(list) for key in ("ID","CPF","NOME")}
    for b in bank:
        for field in indexes:
            key=normalized(b,field)
            if key:indexes[field][key].append(b)
    return indexes


def identity_match(row: dict, bank: list[dict], unit: str, indexes=None) -> tuple[dict | None,str, str]:
    """Dois dos tres sinais ID, CPF e NOME; matricula seleciona vinculo, nunca identidade isolada.

    Se a pessoa tem duas matriculas e a escala nao identifica qual delas, bloqueia.
    Nunca corrige dados de cadastro de outra unidade sem confirmacao da lotacao.
    """
    signals = [f for f in ("ID", "CPF", "NOME") if normalized(row, f)]
    if len(signals) < 2:
        return None, "IDENTIDADE_INSUFICIENTE", ""
    if indexes is None:indexes=build_identity_index(bank)
    possible={}
    for field in signals:
        for b in indexes[field].get(normalized(row,field),()):
            possible[id(b)]=b
    candidates=[]
    for b in possible.values():
        matching=tuple(f for f in signals if normalized(b,f) and normalized(b,f)==normalized(row,f))
        if len(matching)>=2:candidates.append((b,matching))
    if not candidates:
        return None, "IDENTIDADE_NAO_LOCALIZADA", ""
    # Melhor desempate: maior numero de campos coincidentes; matricula exata para vinculo.
    best_score=max(len(s) for _,s in candidates)
    candidates=[(b,s) for b,s in candidates if len(s)==best_score]
    matched_mat=digits(row.get("MATRICULA"))
    if matched_mat and any(digits(b.get("MATRICULA"))==matched_mat for b,_ in candidates):
        candidates=[(b,s) for b,s in candidates if digits(b.get("MATRICULA"))==matched_mat]
    in_unit=[(b,s) for b,s in candidates if norm_text(b.get("UNIDADE"))==unit]
    if in_unit:
        candidates=in_unit
    # Repeticoes integrais de cadastro sao equivalentes, mas nao vinculos diferentes.
    keys={(normalized(b,"ID"),normalized(b,"CPF"),digits(b.get("MATRICULA")), norm_text(b.get("UNIDADE")),norm_text(b.get("STATUS")), norm_text(b.get("CARGO"))) for b,_ in candidates}
    if len(keys)!=1:
        return None,"VINCULO_AMBIGUO", "+".join(candidates[0][1])
    b,signs=candidates[0]
    if norm_text(b.get("UNIDADE")) != unit:
        return b,"PROFISSIONAL_OUTRA_UNIDADE", "+".join(signs)
    if norm_text(b.get("STATUS")) in EXCLUDED:
        return b,"STATUS_EXCLUIDO", "+".join(signs)
    return b,"CONFIRMADA", "+".join(signs)


def reduction_info(observations: list[str]) -> tuple[bool, float | None, str]:
    """RDC explicita com percentual aplica; sem percentual apenas sugere e pede confirmacao."""
    rdc=[]
    for item in observations:
        s=norm_text(item)
        if re.search(r"\bRDC\b|REDUCAO.{0,40}CARGA\s+HORARIA|CARGA\s+HORARIA\s+REDUZIDA|REDUCAO\s+CH",s):
            rdc.append(s)
    if not rdc:
        return False,None,""
    found=set()
    for s in rdc:
        found.update(float(m.replace(',','.')) for m in re.findall(r"(\d{1,2}(?:[.,]\d+)?)\s*%",s))
    if len(found)==1 and 0 < next(iter(found)) < 100:
        pct=next(iter(found))
        return True,pct,"RDC com percentual explicito"
    return True,None,"RDC mencionada sem percentual inequivoco; conferir documento (20% e apenas usual)"


def classify_annotations(observations: list[str], escalas: list[str], markers: list[str] | None = None) -> dict:
    """Classifica texto em K (OBSERVAÇÃO), L (ESCALA) e marcadores N/O.

    Encontrar uma explicacao nao equivale a aprovar juridicamente a ausencia
    nem a transformar um texto em horas trabalhadas.
    """
    obs=norm_text(" | ".join(text(x) for x in observations if x))
    escala=norm_text(" | ".join(text(x) for x in escalas if x))
    marker=norm_text(" | ".join(text(x) for x in (markers or []) if x))
    joined=" | ".join((obs,escala,marker))
    reasons=[]
    if re.search(r"\bFERIAS\b|\bFERIA\b",joined):reasons.append("FÉRIAS INFORMADAS")
    if "MATERNIDADE" in joined:reasons.append("LICENÇA-MATERNIDADE INFORMADA")
    if re.search(r"LICENCA\s+(?:MEDICA|POR SAUDE)|\bLTS\b",joined):reasons.append("LICENÇA MÉDICA INFORMADA")
    if re.search(r"\bINSS\b|AFASTAMENTO PREVIDENCIARIO",joined):reasons.append("AFASTAMENTO/INSS INFORMADO")
    if re.search(r"LICENCA (?:ESPECIAL|PREMIO)",joined):reasons.append("LICENÇA INFORMADA")
    if not reasons and re.search(r"\bLICENCA\b|\bAFASTAMENTO\b",joined):reasons.append("AFASTAMENTO INFORMADO")
    reduced=bool(re.search(r"\bRDC\b|REDUCAO.{0,40}CARGA\s+HORARIA|CARGA\s+HORARIA\s+REDUZIDA|REDUCAO\s+CH",joined))
    if reduced:reasons.append("REDUÇÃO DE CH INFORMADA")
    # COMPL e COMP sao abreviacoes locais; a categoria nao pressupoe credito em horas.
    complemented=bool(re.search(r"\bCOMPL\b|\bCOMPLEMENTACAO\b|\bCOMPLEMENTAR\b",joined))
    compensated=bool(re.search(r"\bCOMP\.?\b|\bCOMPENSACAO\b|\bCOMPENSAR\b",joined))
    if complemented:reasons.append("COMPLEMENTAÇÃO INFORMADA")
    if compensated:reasons.append("COMP. INFORMADO (SIGNIFICADO A CONFIRMAR)")
    has_leave=any(rex in reasons for rex in (
        "FÉRIAS INFORMADAS", "LICENÇA-MATERNIDADE INFORMADA", "LICENÇA MÉDICA INFORMADA",
        "AFASTAMENTO/INSS INFORMADO", "LICENÇA INFORMADA", "AFASTAMENTO INFORMADO"))
    return {"MOTIVOS": reasons,"TEXTO": "; ".join(reasons),"AFASTAMENTO":has_leave,
            "REDUCAO":reduced,"COMPLEMENTACAO":complemented or compensated,
            "ORIGEM_K":" | ".join(dict.fromkeys(text(x) for x in observations if text(x) not in ("", "0", "-")))[:1100],
            "ORIGEM_L":" | ".join(dict.fromkeys(text(x) for x in escalas if text(x)))[:1100]}


def justify_info(observations: list[str], status: str) -> str:
    """Compatibilidade retroativa: motivo informado em observacao ou status."""
    classified=classify_annotations(observations,[],[status]);return classified["TEXTO"]


def build_ch_annotation(report: dict) -> str:
    """Texto curto para STATUS APURAÇÃO. Jamais usa 'aprovado' so por anotacao."""
    state=report.get("RESULTADO","")
    notes=report.get("APONTAMENTOS_KL","")
    direction=report.get("SENTIDO","")
    diff=report.get("DIFERENCA_H","")
    if state=="OK":return ""
    if state=="CONFERIR_OCORRENCIA":return "CONFERIR — marcador ou horário anômalo informado"
    if state=="CARGO_SEM_CH":return "PENDENTE — cargo sem CH de referência"
    if state=="MATRICULA_CONFLITANTE":return "PENDENTE — matrícula/vínculo conflitante"
    if state=="ATIVO_NAO_ESCALADO":return "PENDENTE — ativo não escalado, sem justificativa na escala"
    if state=="SEM_PLANTAO_VALIDO":return "PENDENTE — sem plantão válido e sem justificativa"
    if state=="SEM_PLANTAO_VALIDO_COM_JUSTIFICATIVA":return (notes or "AFASTAMENTO INFORMADO")+" — confirmar período"
    if state=="RDC_CONFIRMAR_PERCENTUAL":return "REDUÇÃO DE CH INFORMADA — confirmar percentual"
    if state=="VERIFICAR_CH_COM_OBSERVACAO":
        return (notes or "JUSTIFICATIVA INFORMADA")+" — conferir período/horas"
    if state=="VERIFICAR_CH":
        return ("PENDENTE — CH " + ("abaixo" if direction=="ABAIXO" else "acima" if direction=="ACIMA" else "divergente")
                + (f" {abs(float(diff)):g}h da referência" if isinstance(diff,(int,float)) else ""))
    return "PENDENTE — "+state.replace("_"," ")


def analyze(bank: list[dict], shifts: list[dict], ch: dict[str,float],cfg:Config,unidade:str) -> dict:
    try: year,month=map(int,cfg.competencia.split('-'))
    except (ValueError,TypeError): raise ValueError("Competencia invalida. Utilize AAAA-MM")
    if year < 2000 or not 1<=month<=12: raise ValueError("Competencia invalida. Utilize AAAA-MM")
    scoped=[b for b in bank if norm_text(b.get("UNIDADE"))==unidade and norm_text(b.get("STATUS")) not in EXCLUDED]
    if not scoped:
        raise ValueError(f"Nenhum registro elegivel no banco para a unidade {unidade}")
    id_index=build_identity_index(bank)
    reviewed=[]; issues={}; corrections=[]
    hours=defaultdict(float); weeks=defaultdict(set); markers=defaultdict(Counter)
    valid=Counter(); scaled=set(); observations=defaultdict(list); schedules=defaultdict(list); abnormal=Counter(); linked=defaultdict(set)

    def issue(rec,code,field="",old="",ref="",severity="ALTA",auto=False,note=""):
        key=(text(rec.get("MATRICULA")),code,field,text(old),text(ref),note)
        if key not in issues:
            issues[key]={"MATRICULA":text(rec.get("MATRICULA")),"NOME":text(rec.get("NOME")),"OCORRENCIA":code,"CAMPO":field,"RECEBIDO":text(old),"REFERENCIA":text(ref),"GRAVIDADE":severity,"CORRECAO_AUTOMATICA":"SIM" if auto else "NAO","NOTA":note,"LINHAS_ORIGEM":[],"QUANTIDADE_LINHAS":0}
        o=issues[key]; o["QUANTIDADE_LINHAS"]+=1
        if len(o["LINHAS_ORIGEM"])<40:o["LINHAS_ORIGEM"].append(rec.get("_linha"))

    for raw in shifts:
        rec={k:raw.get(k) for k in SCALE_COLUMNS}
        rec.update({"_linha":raw.get("_linha"),"_identidade":"", "_criterio":"", "_status_banco":"", "_acao":"SEM_CORRECAO", "_ch_horas":None,"_status_plantao":"SEM_APURACAO"})
        initial={k:raw.get(k) for k in CORRECTABLE}
        # Normalizacao em memoria mesmo se nao acharmos o profissional, sem inventar dados.
        for k in ("CPF","ID","MATRICULA","CONSELHO"):
            val=official_value(rec,k)
            if val!=text(rec.get(k)):
                corrections.append({"LINHA_ORIGEM":rec["_linha"],"CAMPO":k,"ANTES":text(rec.get(k)),"DEPOIS":val,"MOTIVO":"NORMALIZACAO_DE_FORMATO"})
                rec[k]=val
                rec["_acao"]="NORMALIZADO"
        if norm_text(raw.get("UNIDADE"))!=unidade:
            issue(rec,"UNIDADE_DIVERGENTE","UNIDADE",raw.get("UNIDADE"),unidade)
            rec["_identidade"]="UNIDADE_DIVERGENTE"; reviewed.append(rec); continue
        official,confidence,reason=identity_match(rec,bank,unidade,id_index)
        rec["_identidade"]=confidence;rec["_criterio"]=reason
        if official is None:
            issue(rec,confidence,note="Sem correcoes cadastrais; conferir com RH")
            reviewed.append(rec);continue
        status=norm_text(official.get("STATUS"));rec["_status_banco"]=status
        if confidence != "CONFIRMADA":
            issue(rec,confidence,"UNIDADE" if confidence=="PROFISSIONAL_OUTRA_UNIDADE" else "STATUS", "", official.get("UNIDADE") if confidence=="PROFISSIONAL_OUTRA_UNIDADE" else status, note="Confirme lotacao/status antes da correção")
        # Ajustar todos os campos contratualmente previstos apenas com identidade e vinculo inequivocos.
        if confidence == "CONFIRMADA":
            for field in CORRECTABLE:
                desired=official_value(official,field)
                old=text(rec.get(field))
                if not desired:continue
                if old != desired:
                    issue(rec,"DADO_CORRIGIDO",field,old,desired,"BAIXA",True,reason)
                    corrections.append({"LINHA_ORIGEM":rec["_linha"],"CAMPO":field,"ANTES":old,"DEPOIS":desired,"MOTIVO":"BANCO_OFICIAL / "+reason})
                    rec[field]=desired
                    rec["_acao"]="CORRIGIDO_AUTOMATICAMENTE"
            mat=digits(rec.get("MATRICULA"))
            identity=(normalized(official,"ID"),normalized(official,"CPF"),mat)
            linked[mat].add(identity)
            scaled.add(mat)
            obs=text(raw.get("OBSERVACAO"))
            if obs and obs not in ("0","-"): observations[mat].append(obs)
            schedule_label=text(raw.get("ESCALA"))
            if schedule_label: schedules[mat].append(schedule_label)
            ini=to_datetime(raw.get("INICIO")); fim=to_datetime(raw.get("FIM"))
            if status!="ATIVO":
                rec["_status_plantao"]="CH_NAO_APLICAVEL"; reviewed.append(rec);continue
            if ini is None or fim is None:
                marker=norm_text(raw.get("INICIO"));marker2=norm_text(raw.get("FIM"))
                row_annotation=classify_annotations([obs],[schedule_label],[marker,marker2])
                if marker and marker==marker2 and marker in {"FERIAS","L","LICENCA","INSS"}:
                    markers[mat][marker]+=1;rec["_status_plantao"]="MARCADOR_SEM_HORARIO"
                    observations[mat].append(marker)
                elif ini is None and fim is None and row_annotation["AFASTAMENTO"]:
                    markers[mat]["AFASTAMENTO_OBSERVADO"]+=1
                    rec["_status_plantao"]="AFASTAMENTO_SEM_HORARIO"
                else:
                    rec["_status_plantao"]="DATA_INVALIDA"; abnormal[mat]+=1
                    code="PLANTAO_SEM_HORARIO" if "PLANTAO" in norm_text(schedule_label) and ini is None and fim is None else "DATA_INVALIDA"
                    issue(rec,code,"INICIO/FIM", f"{text(raw.get('INICIO'))} / {text(raw.get('FIM'))}",note="Não inferir 24h pelo nome do plantão")
            elif (ini.year,ini.month)!=(year,month):
                rec["_status_plantao"]="FORA_COMPETENCIA";abnormal[mat]+=1
                issue(rec,"FORA_COMPETENCIA","INICIO",ini.strftime('%d/%m/%Y %H:%M'),cfg.competencia)
            else:
                delta=(fim-ini).total_seconds()/3600
                if delta<=0 or delta>cfg.limite_plantao_horas:
                    rec["_status_plantao"]="DURACAO_ATIPICA";abnormal[mat]+=1
                    issue(rec,"DURACAO_ATIPICA","HORAS",round(delta,3),f"0 < duracao <= {cfg.limite_plantao_horas}h")
                else:
                    hours[mat]+=delta;weeks[mat].add((ini.year,excel_weeknum_sunday(ini.date())))
                    valid[mat]+=1;rec["_ch_horas"]=round(delta,3);rec["_status_plantao"]="VALIDO"
        reviewed.append(rec)

    reports=[]; seen=set()
    for b in scoped:
        mat=digits(b.get("MATRICULA")); uniq=(normalized(b,"ID"),normalized(b,"CPF"),mat,norm_text(b.get("STATUS")))
        if uniq in seen:continue
        seen.add(uniq)
        if norm_text(b.get("STATUS"))!="ATIVO":continue
        expected=24.0 if norm_text(b.get("VINCULO"))=="NAO CEDIDO" else ch.get(norm_text(b.get("CARGO")))
        obs=observations[mat]
        esc=schedules[mat]
        marker_labels=list(markers[mat])
        annotation=classify_annotations(obs,esc,marker_labels)
        # K e L sao informacoes da escala, nao da base: nao justificam automaticamente CH.
        has_reduction,pct,rdc_note=reduction_info(obs+esc)
        adjusted=expected*(1-pct/100) if expected is not None and pct is not None else expected
        weeks_count=len(weeks[mat]);total=hours[mat];avg=total/weeks_count if weeks_count else None
        diff=round(avg-adjusted,3) if avg is not None and adjusted is not None else None
        direction="ACIMA" if diff is not None and diff>0.01 else "ABAIXO" if diff is not None and diff<-0.01 else "IGUAL" if diff is not None else "NAO_APURADO"
        if len(linked[mat])>1:
            state="MATRICULA_CONFLITANTE"
        elif expected is None:
            state="CARGO_SEM_CH"
        elif mat not in scaled:
            state="ATIVO_NAO_ESCALADO"
        elif not weeks_count:
            state="SEM_PLANTAO_VALIDO_COM_JUSTIFICATIVA" if annotation["AFASTAMENTO"] else "SEM_PLANTAO_VALIDO"
        elif has_reduction and pct is None:
            state="RDC_CONFIRMAR_PERCENTUAL"
        elif abs(diff)>=cfg.tolerancia_horas-1e-9:
            state="VERIFICAR_CH"
        else:
            state="OK"
        justify=annotation["TEXTO"]
        if state=="VERIFICAR_CH" and (annotation["AFASTAMENTO"] or has_reduction or annotation["COMPLEMENTACAO"]):
            state="VERIFICAR_CH_COM_OBSERVACAO"
        if state=="OK" and (markers[mat] or abnormal[mat]): state="CONFERIR_OCORRENCIA"
        if has_reduction and pct is None:
            issue({"MATRICULA":mat,"NOME":b.get("NOME"),"_linha":""},"RDC_CONFIRMAR_PERCENTUAL","OBSERVACAO","; ".join(obs),"percentual documentado",note=rdc_note)
        report={"MATRICULA":mat,"ID":official_value(b,"ID"),"NOME":text(b.get("NOME")),"CARGO":text(b.get("CARGO")),
                        "CH_REFERENCIA_H":round(expected,3) if expected is not None else "", "RDC_IDENTIFICADA":"SIM" if has_reduction else "NAO",
                        "RDC_PERCENTUAL":pct if pct is not None else "", "CH_AJUSTADA_H":round(adjusted,3) if adjusted is not None else "",
                        "TOTAL_ESCALADO_H":round(total,3),"SEMANAS_ESCALADAS":weeks_count,
                        "MEDIA_SEMANAL_H":round(avg,3) if avg is not None else "", "DIFERENCA_H":diff if diff is not None else "",
                        "SENTIDO":direction,"PLANTOES_VALIDOS":valid[mat],"PLANTOES_INVALIDOS":abnormal[mat],
                        "MARCADORES":"; ".join(f"{key}:{count}" for key,count in markers[mat].items()),
                        "OBSERVACOES_ESCALA":annotation["ORIGEM_K"],"TEXTO_ESCALA_L":annotation["ORIGEM_L"],
                        "APONTAMENTOS_KL":justify,"AFASTAMENTO_INFORMADO":"SIM" if annotation["AFASTAMENTO"] else "NAO",
                        "COMPLEMENTACAO_INFORMADA":"SIM" if annotation["COMPLEMENTACAO"] else "NAO",
                        "JUSTIFICATIVA_POSSIVEL":justify,"NOTA_RDC":rdc_note,"RESULTADO":state}
        report["APURACAO_COL_AB"]=build_ch_annotation(report)
        reports.append(report)
    for o in issues.values():o["LINHAS_ORIGEM"]=", ".join(str(x) for x in o["LINHAS_ORIGEM"] if x)
    issues_sorted=sorted(issues.values(),key=lambda r:(r["GRAVIDADE"],r["MATRICULA"],r["OCORRENCIA"]))
    counts=Counter(r["RESULTADO"] for r in reports)
    counts.update({"LINHAS_ESCALA":len(shifts),"CADASTROS_ATIVOS":len(reports),"CADASTROS_UNIDADE_ELEGIVEIS":len(scoped),
                   "OCORRENCIAS_UNICAS":len(issues_sorted),"CORRECOES_REGISTRADAS":len(corrections),
                   "LINHAS_CORRIGIDAS":sum(x["_acao"]=="CORRIGIDO_AUTOMATICAMENTE" for x in reviewed)})
    return {"unidade":unidade,"plantao":reviewed,"banco_unidade":scoped,"ocorrencias":issues_sorted,"correcoes":corrections,"ch":reports,"resumo":dict(counts)}


def process_files(bank_bytes:bytes,escala_bytes:bytes,modelo_bytes:bytes,cfg:Config)->dict:
    bank=read_bank(bank_bytes)
    scale,unit=read_scale(escala_bytes)
    lookup=read_ch(modelo_bytes)
    result=analyze(bank,scale,lookup,cfg,unit)
    result["parametros"]={"UNIDADE_IDENTIFICADA":unit,"COMPETENCIA":cfg.competencia,
       "CH_APENAS_ATIVOS":"SIM","TOLERANCIA_CH_H":cfg.tolerancia_horas,
       "DURACAO_MAXIMA_TRIAGEM_H":cfg.limite_plantao_horas,"REGRA_SEMANAS":"Excel WEEKNUM(...,1) domingo",
       "RDC":"Observacoes K e escala L; percentual explicito aplica, sem percentual pede confirmacao",
       "STATUS_APURACAO_AB":"Fórmula auxiliar referencia Z (BATE CH) e nunca altera o resultado da CH",
       "RECALCULO_FORMULAS":"Excel deve recalcular ao abrir arquivo exportado",
       "BANCO_REGISTROS_GLOBAL":len(bank),"BANCO_REGISTROS_UNIDADE":len(result["banco_unidade"]),
       "SHA256_BANCO":sha256(bank_bytes).hexdigest(),"SHA256_ESCALA":sha256(escala_bytes).hexdigest(),
       "SHA256_MODELO":sha256(modelo_bytes).hexdigest()}
    return result


def _safe(value:Any):
    if value is None:return None
    if isinstance(value,(datetime,date,int,float,timedelta)):return value
    if str(value).lstrip().startswith(("=","+","-","@")):
        return "'"+str(value)
    return str(value)


def _write_input(ws, start: int, rows: list[dict], fields: list[str], protected_from: int, copy_formula_cols=()):
    """Nunca sobrescrever formulas existentes. Estender formulas SOMENTE para novas linhas."""
    template_last=ws.max_row
    for i,rec in enumerate(rows,start):
        if i>template_last:
            for cidx in copy_formula_cols:
                source=ws.cell(start,cidx);dest=ws.cell(i,cidx)
                if source.data_type=="f":
                    if isinstance(source.value,ArrayFormula):
                        translated=Translator(source.value.text,origin=source.coordinate).translate_formula(dest.coordinate)
                        dest.value=ArrayFormula(dest.coordinate,text=translated)
                    else:
                        dest.value=Translator(source.value,origin=source.coordinate).translate_formula(dest.coordinate)
                if source.has_style:dest._style=copy(source._style)
        for col,field in enumerate(fields,1):
            cell=ws.cell(i,col)
            if cell.data_type=="f":
                raise ValueError(f"O modelo contem formula em celula reservada para entrada: {ws.title}!{cell.coordinate}")
            value=rec.get(field)
            if field in ("ID","CPF","MATRICULA","CONSELHO","PIS","RG"):
                value=official_value(rec,field) if field in ("ID","CPF","MATRICULA","CONSELHO") else digits(value)
                cell.number_format="@"
            if field in ("INICIO","FIM"):
                parsed=to_datetime(value)
                if parsed is not None:
                    value=parsed; cell.number_format="dd/mm/yyyy hh:mm"
            cell.value=_safe(value)
    # Todas as outras colunas (amarelas ou nao) permanecem exatamente como no modelo.


def _annotate_verifications(ws, bank_rows: list[dict], report_rows: list[dict]) -> None:
    """Preenche AB STATUS APURAÇÃO; Z e AA continuam intactas.

    A formula em AB reage ao resultado de Z recalculado no Excel. Em caso
    de divergencia entre a CH Python e Z, mostra pendencia de reconciliacao.
    O texto e deliberadamente conservador: explicacao nao e aprovacao.
    """
    official_reports={}
    for r in report_rows:
        official_reports[(digits(r.get("MATRICULA")),digits(r.get("ID")))]=r
    for excel_row,bank in enumerate(bank_rows,4):
        target=ws.cell(excel_row,28)  # AB livre no modelo original
        if target.data_type=="f" or (target.value not in (None,"")):
            raise ValueError(f"Modelo: VERIFICAÇÕES!AB{excel_row} não está livre para a apuração")
        if norm_text(bank.get("STATUS"))!="ATIVO":continue
        key=(digits(bank.get("MATRICULA")),digits(bank.get("ID")))
        report=official_reports.get(key)
        annotation=build_ch_annotation(report) if report else "PENDENTE — vínculo não apurado no aplicativo"
        if report:
            state=report["RESULTADO"]
            if state=="OK":
                if_legacy_ok='""'
            else:
                # Se o resultado da planilha divergente do APP, nao esconder a pendencia.
                if_legacy_ok='"'+(annotation+" — verificar CH_ANALISE").replace('"','""')+'"'
            if_legacy_diff='"'+((annotation or "PENDENTE — CH divergente no Excel; conferir CH_ANALISE")).replace('"','""')+'"'
        else:
            if_legacy_ok='"PENDENTE — vínculo não apurado no aplicativo"'
            if_legacy_diff=if_legacy_ok
        target.value=(f'=IF(H{excel_row}<>"ATIVO","",'
                      f'IF(Z{excel_row}="VERIFICAR CH",{if_legacy_diff},'
                      f'IF(Q{excel_row}="MATRICULA NÃO ESCALADA",'
                      f'"PENDENTE — matrícula não escalada no Excel",{if_legacy_ok})))')
        target.alignment=Alignment(wrap_text=True,vertical="top")
    ws.column_dimensions["AB"].width=57


def _append_sheet(wb,name:str,rows:list[dict],columns:list[str]):
    ws=wb.create_sheet(name)
    ws.append(columns)
    for item in rows:ws.append([_safe(item.get(k)) for k in columns])
    ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
    for cell in ws[1]:
        cell.fill=PatternFill("solid",fgColor="1E3A5F")
        cell.font=Font(bold=True,color="FFFFFF")
        cell.alignment=Alignment(wrap_text=True)
    for col_idx,name in enumerate(columns,1):
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(col_idx)].width=min(45,max(16,len(name)+2))
        if any(k in name for k in ("CPF","MATRICULA","CONSELHO","ID")):
            for i in range(2,ws.max_row+1):ws.cell(i,col_idx).number_format="@"


def export_xlsx(result:dict,modelo_bytes:bytes)->bytes:
    """Replica modelo integral, preenchendo SOMENTE entradas ESCALA A:O e VERIFICACOES A:O.

    Formulas existentes nunca sao reescritas. Para linhas novas, replica formulas traduzidas.
    openpyxl nao calcula formulas: Excel/LibreOffice deve recalcular apos abertura.
    """
    wb=load_workbook(BytesIO(modelo_bytes))
    try:
        for name in ("ESCALA","VERIFICAÇÕES","CH"):
            if name not in wb.sheetnames:raise ValueError(f"Modelo sem aba obrigatoria {name}")
        shifts=result["plantao"]; bank=result["banco_unidade"]
        # A formula de semanas do modelo consulta somente ESCALA!G4:G9994.
        if len(shifts)>9991:
            raise ValueError("Escala com mais de 9.991 linhas de entrada: as formulas fixas do modelo so cobrem ate a linha 9994. Solicite atualizacao autorizada do modelo.")
        ws=wb["ESCALA"]
        _write_input(ws,4,shifts,SCALE_COLUMNS,16,(16,28))
        ws=wb["VERIFICAÇÕES"]
        _write_input(ws,4,bank,BANK_COLUMNS,16,tuple(range(16,28)))
        _annotate_verifications(ws,bank,result["ch"])
        _append_sheet(wb,"CH_ANALISE",result["ch"], ["MATRICULA","ID","NOME","CARGO","CH_REFERENCIA_H","RDC_IDENTIFICADA","RDC_PERCENTUAL","CH_AJUSTADA_H","TOTAL_ESCALADO_H","SEMANAS_ESCALADAS","MEDIA_SEMANAL_H","DIFERENCA_H","SENTIDO","PLANTOES_VALIDOS","PLANTOES_INVALIDOS","MARCADORES","OBSERVACOES_ESCALA","TEXTO_ESCALA_L","APONTAMENTOS_KL","AFASTAMENTO_INFORMADO","COMPLEMENTACAO_INFORMADA","JUSTIFICATIVA_POSSIVEL","NOTA_RDC","RESULTADO","APURACAO_COL_AB"])
        _append_sheet(wb,"INCONSISTENCIAS_APP",result["ocorrencias"],["MATRICULA","NOME","OCORRENCIA","CAMPO","RECEBIDO","REFERENCIA","GRAVIDADE","CORRECAO_AUTOMATICA","NOTA","QUANTIDADE_LINHAS","LINHAS_ORIGEM"])
        _append_sheet(wb,"CORRECOES_APP",result["correcoes"],["LINHA_ORIGEM","CAMPO","ANTES","DEPOIS","MOTIVO"])
        _append_sheet(wb,"AUDITORIA_APP",[{"PARAMETRO":k,"VALOR":v} for k,v in result["parametros"].items()],["PARAMETRO","VALOR"])
        _append_sheet(wb,"RESUMO_APP",[{"INDICADOR":k,"VALOR":v} for k,v in result["resumo"].items()],["INDICADOR","VALOR"])
        try:
            from openpyxl.workbook.properties import CalcProperties
            wb.calculation=CalcProperties(calcMode="auto",fullCalcOnLoad=True,forceFullCalc=True)
        except (ImportError,AttributeError):pass
        out=BytesIO();wb.save(out);return out.getvalue()
    finally: wb.close()
