# Automação de Conferência de Escalas

Aplicação local desenvolvida em **Python e Streamlit** para conferir escalas de trabalho, reconciliar informações cadastrais com o banco de dados oficial e identificar divergências de carga horária (CH). O resultado é uma **cópia preenchida da planilha modelo institucional**, com as fórmulas originais preservadas, mais abas de análise e auditoria.

**Versão:** 2.1 · **Situação:** protótipo funcional em homologação · **Interface:** português (Brasil).

> **Atenção:** o resultado não substitui aprovação administrativa. Ocorrências de férias, licenças, complementação de jornada e redução de CH são informações para conferência, não justificativas automaticamente homologadas.

## Funcionalidades

- Identificação automática da unidade a partir da escala importada.
- Leitura da planilha de banco oficial, da escala da unidade e do modelo institucional fixo.
- Normalização de CPF, ID, matrícula e conselho (remoção de pontuação e espaços), sem sobrescrever arquivos recebidos.
- Reconciliação por pares de evidências: `ID + CPF`, `ID + nome` ou `CPF + nome`; respeito a múltiplas matrículas por profissional.
- Correções cadastrais na **cópia de saída** somente quando a identidade e o vínculo forem inequívocos.
- Apuração de CH **apenas de profissionais com status ATIVO**, em horas semanais, comparando plantões válidos com a tabela `CH` do modelo.
- Indicação de CH acima ou abaixo da referência, com tolerância atual de **7,2 horas semanais** conforme a regra legada.
- Identificação de observações nas colunas `K` (`OBSERVAÇÃO`) e `L` (`ESCALA`): férias, licença, INSS, redução de CH, RDC, complementação e compensação.
- Tratamento conservador de plantões como `PLANTÃO D`: a duração é obtida de `INICIO` e `FIM`, não do nome do plantão.
- Preenchimento de `VERIFICAÇÕES!AB` (`STATUS APURAÇÃO`) para facilitar a triagem, **sem alterar** as fórmulas originais de conferência.
- Exportação em Excel com correções, inconsistências, análise de CH e auditoria.

## Requisitos

- Python **3.11 ou superior**.
- Windows, Linux ou macOS.
- Dependências em [`requirements.txt`](requirements.txt), principalmente Streamlit e openpyxl.
- Arquivos Excel de entrada disponibilizados por pessoa autorizada.
- Microsoft Excel (ou aplicativo plenamente compatível) para **recalcular** as fórmulas na planilha exportada.

## Instalação e execução

Clone o repositório ou extraia os arquivos do projeto e execute os comandos **na pasta que contém `app.py`**.

**Windows — PowerShell**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py --server.address 127.0.0.1
```

**Linux/macOS**

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m streamlit run app.py --server.address 127.0.0.1
```

Acesse **http://localhost:8501** no navegador. Para interromper, pressione `Ctrl+C` no terminal. O endereço `127.0.0.1` mantém o servidor acessível somente na máquina local.

## Arquivos necessários

| Arquivo | Formato e estrutura esperados | Papel |
| --- | --- | --- |
| Banco de dados oficial | `.xlsx`, aba `BANCO DE DADOS CONSOLIDADO`, cabeçalho na linha 1, campos em `C:Q` | Fonte de verdade para dados cadastrais e status |
| Escala da unidade | `.xlsx` ou `.xlsm`; formatos reconhecidos: `CONSOLIDADO` (cabeçalho na linha 9), `ESCALA - GERAL` (linha 1) ou `ESCALA` padronizada (linha 1 ou 3) | Registros de profissionais e plantões |
| Modelo de conferência | `.xlsx`, com abas `CH`, `ESCALA`, `VERIFICAÇÕES`; pode incluir `OCORRÊNCIAS` | Regras, fórmulas e layout da saída |

A unidade é reconhecida pelo conteúdo da escala. **Uma importação deve conter apenas uma unidade.** O banco e a escala podem variar a cada competência; o modelo de conferência é a referência fixa que precisa ser mantida sob controle de versão.

### Fluxo de utilização

1. Abra a aplicação Streamlit.
2. Informe a **competência** em `AAAA-MM` e a **data de referência do banco**.
3. Carregue os três arquivos nos campos indicados.
4. Clique em **Processar conferência**.
5. Revise **Visão geral**, **CH dos ativos**, **Inconsistências**, **Correções realizadas** e **Auditoria**.
6. Na aba **Exportação**, selecione **Baixar planilha de conferência preenchida**.
7. Abra o Excel gerado, aguarde o recálculo das fórmulas e confira a coluna `VERIFICAÇÕES!AB` e a aba `CH_ANALISE`.

Consulte o [Manual do usuário](MANUAL_DO_USUARIO.md) para o procedimento detalhado e soluções de erros comuns.

## Regras principais de conferência

### Reconciliação cadastral

O banco oficial é a fonte de verdade. O programa normaliza textos e identificadores para comparação; exige coincidência de **ao menos duas evidências independentes** entre ID, CPF e nome. Matrículas não são necessariamente únicas por pessoa. Se uma pessoa possuir múltiplos vínculos e o vínculo correto não for inequívoco, nenhuma alteração desse vínculo será aplicada automaticamente.

Uma identidade não encontrada, uma matrícula ambígua ou um profissional possivelmente vinculado a outra unidade gera ocorrência para validação humana. **Não há correspondência aproximada automática por similaridade textual** nem atualização do banco oficial.

### Carga horária

- Apenas registros com `STATUS = ATIVO` participam da apuração de CH.
- A CH de referência é lida da aba `CH` e convertida para **horas semanais**; a exceção legada `NAO CEDIDO` usa referência de 24 horas.
- A CH apurada é a duração dos plantões válidos (`FIM - INICIO`) dividida pelas semanas com plantão válido, respeitando a convenção de semanas da planilha original (domingo como início da semana).
- `DIFERENCA_H = MEDIA_SEMANAL_H - CH_AJUSTADA_H`: negativo = abaixo; positivo = acima. O alerta principal é acionado para diferença absoluta de **7,2 horas ou mais**.
- `RDC` com percentual explícito, por exemplo `RDC 20%`, permite apresentar uma referência ajustada **na análise Python**; menção a RDC sem percentual é marcada para confirmação.
- Férias, licenças e códigos em campos de data/hora não se tornam automaticamente horas trabalhadas ou afastamentos aprovados.
- `COMPL` e `COMP.` são tratados como indícios de complementação/compensação, **sem acrescentar ou descontar horas** sem confirmação.
- Plantões com duração não positiva ou superior a 24 horas são sinalizados e desconsiderados na análise Python conservadora. Esse critério é uma triagem sujeita à homologação.

**Compatibilidade das regras:** a aba `CH_ANALISE` oferece a interpretação calculada em Python. Já as abas originais continuam utilizando as **fórmulas legadas do Excel**, que podem chegar a resultados diferentes em casos de RDC, afastamentos e durações atípicas. Essas diferenças devem ser avaliadas pelo responsável pelo processo.

## Resultado da exportação

O Excel baixado utiliza o nome `CONFERENCIA_ESCALAS_<UNIDADE>_<AAAA-MM>_MODELO_PREENCHIDO.xlsx` e preserva as abas originais do modelo, incluindo seus estilos.

| Aba | Conteúdo |
| --- | --- |
| `CH` | Tabela de referência de carga horária original |
| `ESCALA` | Escala normalizada e corrigida nas colunas de entrada (`A:O`), mantendo as fórmulas da planilha |
| `VERIFICAÇÕES` | Cadastros elegíveis da unidade (`A:O`), fórmulas originais e anotações auxiliares em `AB` |
| `OCORRÊNCIAS` | Aba original do modelo, quando existente |
| `CH_ANALISE` | Comparativo em horas: referência, realizado, diferença, direção e possíveis justificativas |
| `INCONSISTENCIAS_APP` | Ocorrências que exigem revisão ou atenção |
| `CORRECOES_APP` | Alterações realizadas na cópia, com histórico |
| `AUDITORIA_APP` | Parâmetros e identificação dos arquivos utilizados |
| `RESUMO_APP` | Indicadores agregados da execução |

As fórmulas existentes, incluindo `ESCALA!P`, `ESCALA!AB` e `VERIFICAÇÕES!P:AA`, são preservadas. A coluna `VERIFICAÇÕES!AB` recebe fórmulas auxiliares de triagem, que dependem do recálculo no Excel.

> O Python **não calcula fórmulas Excel**. Abra o XLSX em Excel com cálculo automático habilitado. Se necessário, use `Ctrl + Alt + F9` para recalcular completamente.

**Limite conhecido:** o modelo atualmente contém fórmulas que referenciam até a linha 9.994 da aba `ESCALA`. A exportação impede escalas com mais de **9.991 linhas de plantões**, até que o modelo seja formalmente ampliado.

## Estrutura do projeto

```text
automacao_conferencia_escalas/
├── app.py                 # Interface Streamlit
├── core.py                # Leitura, reconciliação, CH e exportação
├── requirements.txt       # Dependências
├── README.md              # Visão técnica e instalação
├── MANUAL_DO_USUARIO.md   # Operação e solução de problemas
├── .gitignore             # Proteção contra arquivos locais/sensíveis
└── tests/
    └── test_core.py       # Testes automatizados
```

Execute os testes com:

```bash
python -m unittest discover -s tests -v
```

## Limitações e pontos pendentes de homologação

1. Significado institucional de `L`, `COMPL`, `COMP.` e documentação comprobatória para afastamento, compensação e RDC.
2. Regras para múltiplas matrículas, transferência entre unidades e profissionais recém-admitidos ausentes no banco de referência.
3. Validação da tolerância de CH e das diferenças entre fórmulas legadas e análise Python.
4. Duração máxima aceita por plantão e forma correta de contabilizar períodos de afastamento e semanas sem plantões.
5. Ampliação para formatos de escala que ainda não possuam um importador específico.

## Privacidade e publicação do repositório

Este código processa informações pessoais e funcionais, incluindo CPF e situações de afastamento. **Não publique escalas reais, banco de dados, planilhas de conferência preenchidas, arquivos de teste com dados verdadeiros ou capturas de tela com identificadores.** O `.gitignore` fornecido bloqueia por padrão arquivos Excel, mas isso não substitui uma revisão manual do repositório e do histórico Git.

Utilize o aplicativo somente em ambientes autorizados. A execução local não equivale automaticamente a conformidade com a LGPD; acesso, armazenamento temporário, descarte e compartilhamento de exportações devem observar as políticas da instituição.

---

**Documentação complementar:** [Manual do usuário](MANUAL_DO_USUARIO.md).
