import sys
import unittest
from datetime import datetime,timedelta,date
from io import BytesIO
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from core import Config,analyze,cpf,identity_match,read_ch,read_scale,export_xlsx,reduction_info,excel_weeknum_sunday
from openpyxl import Workbook,load_workbook


def bank(**kwargs):
    out=dict(_linha=2,UNIDADE='HECC',STATUS='ATIVO',MATRICULA='00123',ID='444',CPF='01234567890',NOME='MARIA DA SILVA',CARGO='ENFERMEIRO - ENFERMAGEM GERAL',VINCULO='CLT',CONSELHO='COREN/123')
    out.update(kwargs);return out


def shift(**kwargs):
    out=dict(_linha=10,UNIDADE='HECC',MATRICULA='00123',ID='444',CPF='012.345.678-90',NOME='MARIA DA SILVA',CARGO='ENFERMEIRO - ENFERMAGEM GERAL',VINCULO='CLT',CONSELHO='COREN 123',OBSERVACAO='',INICIO=datetime(2026,10,5,7),FIM=datetime(2026,10,5,19))
    out.update(kwargs);return out


class Tests(unittest.TestCase):
    def test_cpf_mask_and_leading_zero(self):
        self.assertEqual(cpf('012.345.678-90'),'01234567890')
        self.assertEqual(cpf(1234567890),'01234567890')
    def test_person_with_two_matriculas(self):
        b=[bank(MATRICULA='123'),bank(MATRICULA='456')]
        rec=shift(MATRICULA='456')
        selected,state,_=identity_match(rec,b,'HECC')
        self.assertEqual(state,'CONFIRMADA');self.assertEqual(selected['MATRICULA'],'456')
    def test_ambiguous_vinculo_blocks_correction(self):
        b=[bank(MATRICULA='123'),bank(MATRICULA='456')]
        selected,state,_=identity_match(shift(MATRICULA='999'),b,'HECC')
        self.assertIsNone(selected);self.assertEqual(state,'VINCULO_AMBIGUO')
    def test_2_of_3_id_cpf_fix_name_matricula(self):
        x=shift(NOME='NOME ERRADO',MATRICULA='555')
        out=analyze([bank()], [x], {'ENFERMEIRO - ENFERMAGEM GERAL':30.0},Config(),'HECC')
        self.assertEqual(out['plantao'][0]['NOME'],'MARIA DA SILVA')
        self.assertEqual(out['plantao'][0]['MATRICULA'],'00123')
        self.assertTrue(any(c['CAMPO']=='MATRICULA' for c in out['correcoes']))
    def test_2_of_3_name_cpf_fix_id(self):
        out=analyze([bank()], [shift(ID='999')], {'ENFERMEIRO - ENFERMAGEM GERAL':30.0},Config(),'HECC')
        self.assertEqual(out['plantao'][0]['ID'],'444')
    def test_only_one_id_is_not_enough(self):
        sel,status,_=identity_match(shift(CPF='99999999999',NOME='INCONHECIDO'),[bank()],'HECC')
        self.assertIsNone(sel)
    def test_person_other_unit_is_flagged(self):
        sel,status,_=identity_match(shift(),[bank(UNIDADE='HEMORIO')],'HECC')
        self.assertEqual(status,'PROFISSIONAL_OUTRA_UNIDADE')
    def test_weeknum_excel(self):
        self.assertEqual(excel_weeknum_sunday(date(2026,10,4)),41)
    def test_ch_above_below(self):
        base={'ENFERMEIRO - ENFERMAGEM GERAL':30.0}
        below=analyze([bank()],[shift()],base,Config(),'HECC')['ch'][0]
        above=analyze([bank()],[shift(FIM=datetime(2026,10,6,7))],{'ENFERMEIRO - ENFERMAGEM GERAL':12.0},Config(),'HECC')['ch'][0]
        self.assertEqual(below['SENTIDO'],'ABAIXO'); self.assertEqual(above['SENTIDO'],'ACIMA')
    def test_only_active_ch(self):
        self.assertEqual(len(analyze([bank(STATUS='LICENCA INSS')],[shift()],{},Config(),'HECC')['ch']),0)
    def test_rdc_explicit_and_unspecified(self):
        self.assertEqual(reduction_info(['RDC 20%'])[1],20.0)
        self.assertIsNone(reduction_info(['RDC'])[1])
        data=analyze([bank()],[shift(OBSERVACAO='RDC 20%',FIM=datetime(2026,10,6,7))],{'ENFERMEIRO - ENFERMAGEM GERAL':30.0},Config(),'HECC')['ch'][0]
        self.assertEqual(data['CH_AJUSTADA_H'],24.0)
    def test_ch_excel_duration(self):
        wb=Workbook();ws=wb.active;ws.title='CH';ws.append(['CARGO','NIVEL','CH']);ws.append(['ASSISTENTE SOCIAL','SUPERIOR',timedelta(days=1)])
        ws['C2'].number_format='[h]:mm:ss';b=BytesIO();wb.save(b)
        # modelo precisa ter demais abas para passar validacao
        wb.create_sheet('ESCALA');wb.create_sheet('VERIFICAÇÕES');b=BytesIO();wb.save(b)
        self.assertEqual(read_ch(b.getvalue())['ASSISTENTE SOCIAL'],24)
    def test_export_preserves_formula_and_template(self):
        wb=Workbook();esc=wb.active;esc.title='ESCALA'
        conf=wb.create_sheet('VERIFICAÇÕES');wb.create_sheet('CH');wb.create_sheet('OCORRÊNCIAS')
        esc['P4']='=IFERROR(O4-N4,0)';esc['AB4']='=IFERROR(WEEKNUM(N4),0)'
        conf['P4']='=IF(A4=ESCALA!F4,"OK","DIVERGENTE")';conf['W4']='=VLOOKUP(C4,CH!$A$1:$C$200,3,0)'
        data=BytesIO();wb.save(data)
        out=analyze([bank()],[shift()],{'ENFERMEIRO - ENFERMAGEM GERAL':30.0},Config(),'HECC')
        out['parametros']={'TESTE':'SIM'}
        output=load_workbook(BytesIO(export_xlsx(out,data.getvalue())))
        self.assertEqual(output['ESCALA']['P4'].value,'=IFERROR(O4-N4,0)')
        self.assertEqual(output['ESCALA']['AB4'].value,'=IFERROR(WEEKNUM(N4),0)')
        self.assertEqual(output['VERIFICAÇÕES']['P4'].value,'=IF(A4=ESCALA!F4,"OK","DIVERGENTE")')
        self.assertEqual(output['ESCALA']['H4'].value,'01234567890')
        self.assertEqual(output['ESCALA']['N4'].number_format,'dd/mm/yyyy hh:mm')
        self.assertIn('CH_ANALISE',output.sheetnames)
    def test_anomalous_duration(self):
        out=analyze([bank()],[shift(FIM=datetime(2026,10,6,19))],{'ENFERMEIRO - ENFERMAGEM GERAL':30},Config(),'HECC')
        self.assertEqual(out['ch'][0]['RESULTADO'],'SEM_PLANTAO_VALIDO')



class ExtensionTests(unittest.TestCase):
    def test_formula_translation_only_when_extending_rows(self):
        from core import _write_input
        wb=Workbook();ws=wb.active;ws.title='ESCALA'
        ws['P4']='=IFERROR(O4-N4,0)';ws['AB4']='=IFERROR(WEEKNUM(N4),0)'
        _write_input(ws,4,[shift(),shift(_linha=11)], ["UNIDADE","TIPO_UNIDADE","CARGO","SETOR","NOME","ID","MATRICULA","CPF","VINCULO","CONSELHO","OBSERVACAO","ESCALA","HORARIO","INICIO","FIM"],16,(16,28))
        self.assertEqual(ws['P4'].value,'=IFERROR(O4-N4,0)')
        self.assertEqual(ws['P5'].value,'=IFERROR(O5-N5,0)')
        self.assertEqual(ws['AB5'].value,'=IFERROR(WEEKNUM(N5),0)')


class ArrayFormulaTests(unittest.TestCase):
    def test_extend_model_array_formula(self):
        from core import _write_input, BANK_COLUMNS
        from openpyxl.worksheet.formula import ArrayFormula
        wb=Workbook();ws=wb.active;ws.title='VERIFICAÇÕES'
        ws['X4']=ArrayFormula('X4',text='=IFERROR(SUM(IF(ESCALA!G$4:G$9994=E4,1,0)),0)')
        _write_input(ws,4,[bank(),bank()],BANK_COLUMNS,16,tuple(range(16,28)))
        x5=ws['X5'].value
        self.assertIsInstance(x5,ArrayFormula)
        self.assertIn('=E5',x5.text)


class AnnotationTests(unittest.TestCase):
    def test_reduced_and_complement_scale_column_l(self):
        from core import classify_annotations,reduction_info
        x=classify_annotations([],['QUA/ CARGA HORARIA REDUZIDA','SEG / QUA + COMPL.','QUINTA + COMP. DOM'])
        self.assertTrue(x['REDUCAO']);self.assertTrue(x['COMPLEMENTACAO'])
        self.assertEqual(reduction_info(['QUA/ CARGA HORARIA REDUZIDA'])[0],True)
        self.assertEqual(reduction_info(['REDUCAO 50% CARGA HORARIA'])[1],50)
    def test_ch_shortage_without_annotation_remains_pending(self):
        out=analyze([bank()],[shift(FIM=datetime(2026,10,5,19))],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')
        rep=out['ch'][0]
        self.assertEqual(rep['RESULTADO'],'VERIFICAR_CH');self.assertIn('PENDENTE',rep['APURACAO_COL_AB'])
    def test_ch_shortage_with_vacation_context(self):
        out=analyze([bank()],[shift(OBSERVACAO='FÉRIAS de 01/10 a 30/10')],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')
        rep=out['ch'][0]
        self.assertEqual(rep['RESULTADO'],'VERIFICAR_CH_COM_OBSERVACAO')
        self.assertIn('FÉRIAS',rep['APURACAO_COL_AB'])
    def test_zero_shifts_with_medical_leave_has_context(self):
        out=analyze([bank()],[shift(OBSERVACAO='LICENÇA MÉDICA',INICIO=None,FIM=None)],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')
        rep=out['ch'][0]
        self.assertEqual(rep['RESULTADO'],'SEM_PLANTAO_VALIDO_COM_JUSTIFICATIVA')
        self.assertIn('MÉDICA',rep['APURACAO_COL_AB'])
    def test_plantao_d_24h_with_dates_is_counted_without_guessing(self):
        out=analyze([bank()],[shift(ESCALA='PLANTÃO D',INICIO=datetime(2026,10,5,7),FIM=datetime(2026,10,6,7))],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')
        self.assertEqual(out['ch'][0]['TOTAL_ESCALADO_H'],24)
        out2=analyze([bank()],[shift(ESCALA='PLANTÃO D',INICIO=None,FIM=None)],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')
        self.assertEqual(out2['ch'][0]['TOTAL_ESCALADO_H'],0)
        self.assertTrue(any(x['OCORRENCIA']=='PLANTAO_SEM_HORARIO' for x in out2['ocorrencias']))
    def test_verificacoes_ab_written_z_unchanged(self):
        from core import _annotate_verifications
        from openpyxl import Workbook
        wb=Workbook();ws=wb.active
        ws['Z4']='=IF(H4="ATIVO","VERIFICAR CH","OK")'
        ws['AA4']='=IF(Z4="OK","OK","VERIFICAR")'
        rep=analyze([bank()],[shift(OBSERVACAO='LICENÇA MÉDICA')],{'ENFERMEIRO - ENFERMAGEM GERAL':24.0},Config(),'HECC')['ch']
        _annotate_verifications(ws,[bank()],rep)
        self.assertEqual(ws['Z4'].value,'=IF(H4="ATIVO","VERIFICAR CH","OK")')
        self.assertEqual(ws['AA4'].value,'=IF(Z4="OK","OK","VERIFICAR")')
        self.assertIn('LICENÇA MÉDICA',ws['AB4'].value)
        self.assertIn('Z4="VERIFICAR CH"',ws['AB4'].value)

if __name__ == "__main__":
    unittest.main()
