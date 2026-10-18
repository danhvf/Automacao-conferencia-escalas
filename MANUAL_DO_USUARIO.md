# Manual do usuário — Automação de Conferência de Escalas

**Versão 2.1 | Guia operacional**

## 1. Objetivo

Conferir escalas mensais recebidas das unidades, confrontar os dados cadastrais com o banco oficial e identificar diferenças de carga horária. O sistema aplica **correções cadastrais seguras apenas na cópia exportada**, preserva os arquivos originais e destaca situações que dependem de análise do operador ou retorno da unidade.

**Atenção:** uma justificativa encontrada na escala (férias, licença, redução de CH, compensação etc.) **não significa que a diferença foi aprovada**. Ela explica uma possível causa para facilitar a conferência humana.

## 2. Preparação dos arquivos

Tenha disponíveis:

1. **Banco de dados oficial** (`.xlsx`), com os registros válidos para o período.
2. **Escala da unidade** (`.xlsx` ou `.xlsm`), com profissionais e plantões.
3. **Planilha modelo de conferência** (`.xlsx`), arquivo de referência fixo com as abas `CH`, `ESCALA` e `VERIFICAÇÕES`.

Não modifique cabeçalhos, fórmulas ou nomes de abas para tentar corrigir alertas. A aplicação gera um novo arquivo ao final. Evite versões antigas e temporárias dos documentos (por exemplo, arquivos iniciados por `~$`).

## 3. Passo a passo na aplicação

**Passo 1 — Acessar:** abra o link informado pelo responsável técnico. Na execução local, utilize normalmente `http://localhost:8501`.

**Passo 2 — Informar a competência:** na barra lateral, digite `AAAA-MM` (por exemplo, `2026-10`). A unidade é identificada automaticamente a partir da escala; não é necessário selecioná-la.

**Passo 3 — Conferir a data-base do banco:** indique a data real da versão utilizada. O modelo prevê o **dia 20 do mês anterior** (por exemplo, `20/09/2026` para a competência `2026-10`). Se a data for diferente, confirme o uso somente quando autorizado.

**Passo 4 — Anexar os arquivos:** faça upload de **Banco de dados oficial**, **Escala da Unidade** e **Planilha modelo de conferência**, cada um no respectivo campo.

**Passo 5 — Processar:** clique em **Processar conferência**. Aguarde a leitura dos dados, a reconciliação e o cálculo da CH. Se surgir uma mensagem de erro, consulte a seção 8.

**Passo 6 — Verificar o resumo:** na aba **Visão geral**, observe quantidade de linhas, ativos, correções realizadas, ocorrências e alertas de CH.

**Passo 7 — Analisar CH dos ativos:** filtre os resultados e examine, sobretudo, `RESULTADO`, `CH_REFERENCIA_H`, `CH_AJUSTADA_H`, `MEDIA_SEMANAL_H`, `DIFERENCA_H`, `SENTIDO`, `OBSERVACOES_ESCALA` e `JUSTIFICATIVA_POSSIVEL`. Todos os valores de CH são apresentados em **horas semanais**.

**Passo 8 — Analisar inconsistências:** priorize os casos de identidade ou vínculo não confirmados e ocorrências de plantões inválidos. O sistema não deve resolver esses casos por suposição.

**Passo 9 — Conferir correções:** em **Correções realizadas**, consulte quais campos foram modificados na cópia, comparando valor recebido e valor oficial.

**Passo 10 — Baixar a planilha:** na aba **Exportação**, clique em **Baixar planilha de conferência preenchida**.

**Passo 11 — Recalcular no Excel:** abra o arquivo baixado, habilite o cálculo automático e aguarde o recálculo. Caso os alertas de fórmula não apareçam, pressione `Ctrl + Alt + F9` no Excel para forçar o recálculo completo.

**Passo 12 — Concluir a conferência:** consulte `VERIFICAÇÕES!AB` (`STATUS APURAÇÃO`), `CH_ANALISE` e `INCONSISTENCIAS_APP`. Encaminhe à unidade somente as situações que permanecem sem explicação suficiente ou que exigem validação administrativa.

## 4. O que é corrigido automaticamente?

O aplicativo padroniza pontos, traços e espaços de identificadores (CPF, ID, matrícula e conselho). Ao encontrar **duas evidências consistentes entre ID, CPF e nome** e um **vínculo inequívoco**, utiliza a informação oficial do banco para corrigir, na cópia de saída, os dados cadastrais de nome, identificadores, matrícula, cargo, vínculo e conselho.

Não são corrigidos automaticamente:

- Plantões, datas e horários para fazer a CH coincidir com a referência.
- Matrículas/vínculos quando há mais de uma possibilidade e nenhuma correspondência segura.
- Profissionais ausentes do banco ou possivelmente vinculados a outra unidade.
- O próprio banco de dados oficial.

Portanto, **não é necessário corrigir a planilha recebida para executar a conferência**. Quando existir erro real na fonte, a unidade ou o responsável pelo cadastro deverá providenciar sua regularização.

## 5. Como interpretar a CH

A CH de referência vem da aba `CH` da planilha modelo. O sistema apura a média de horas dos plantões válidos e calcula:

`DIFERENCA_H = MEDIA_SEMANAL_H - CH_AJUSTADA_H`

- **Negativo:** horas abaixo do esperado.
- **Positivo:** horas acima do esperado.
- **Alerta principal:** diferença absoluta de pelo menos **7,2 horas por semana**, conforme a regra configurada a partir do modelo.

| Resultado | Interpretação | Providência |
| --- | --- | --- |
| `OK` | Dentro da tolerância aplicada, sem outra ocorrência bloqueadora | Verificar conferência geral |
| `VERIFICAR_CH` | CH acima/abaixo da referência além da tolerância, sem justificativa reconhecida | Solicitar esclarecimento à unidade |
| `VERIFICAR_CH_COM_OBSERVACAO` | CH divergente com possível justificativa em K/L | Confirmar se a observação cobre o período e a diferença |
| `RDC_CONFIRMAR_PERCENTUAL` | Redução informada sem percentual inequívoco | Confirmar percentual autorizado |
| `SEM_PLANTAO_VALIDO` | Nenhum plantão válido e sem justificativa reconhecida | Verificar lançamento ou ausência |
| `SEM_PLANTAO_VALIDO_COM_JUSTIFICATIVA` | Sem plantão válido, com férias/licença/afastamento informado | Conferir período e documentação |
| `ATIVO_NAO_ESCALADO` | Cadastro ativo sem escala correspondente | Questionar necessidade de escala |
| `CONFERIR_OCORRENCIA` | CH dentro da tolerância, mas com outra ocorrência relevante | Revisar a ocorrência |
| `CARGO_SEM_CH` | Cargo ausente da tabela de CH | Encaminhar ao responsável pelo modelo |
| `MATRICULA_CONFLITANTE` | Vínculos não podem ser agregados com segurança | Solicitar conferência cadastral |

**Exemplo:** referência de 24h e média de 12h gera `DIFERENCA_H = -12h`, indicando **12 horas abaixo**. Sem justificativa, deve permanecer como pendência.

### Observações e códigos da escala

- **Coluna K (`OBSERVAÇÃO`) e coluna L (`ESCALA`):** são usadas para contextualizar ausências, RDC, férias, licença, INSS e menções a complementação/compensação.
- **Escala zerada com licença ou férias:** o sistema registra possível justificativa, mas não considera a ausência automaticamente homologada.
- **`PLANTÃO D` e similares:** a designação não define, por si só, 24h. O cálculo usa horários e datas efetivamente informados em `INICIO` e `FIM`.
- **`COMPL` e `COMP.`:** indicam provável complementação/compensação; a interpretação exata precisa ser confirmada com a unidade. Não acrescentam horas automaticamente.
- **`RDC`:** quando há percentual explícito, a análise Python calcula uma referência ajustada; sem percentual, registra pendência de confirmação.
- **`L` em início/fim:** marcador que não equivale a data/hora; não gera horas trabalhadas. A interpretação administrativa deve ser confirmada.

## 6. O que verificar no Excel exportado

| Aba | Para que serve |
| --- | --- |
| `ESCALA` | Dados recebidos, normalizados e corrigidos de forma segura; fórmulas do modelo preservadas |
| `VERIFICAÇÕES` | Cruzamento com o banco oficial e alertas das fórmulas legadas |
| `CH` | Referência institucional de CH por cargo |
| `OCORRÊNCIAS` | Aba do modelo preservada quando existente |
| `CH_ANALISE` | Horas previstas, realizadas, diferença e justificativas possíveis |
| `INCONSISTENCIAS_APP` | Casos não resolvidos ou que exigem atenção |
| `CORRECOES_APP` | Histórico dos ajustes aplicados |
| `AUDITORIA_APP` | Identificação dos arquivos e parâmetros da execução |
| `RESUMO_APP` | Indicadores gerais |

A coluna **`VERIFICAÇÕES!AB`** é o **STATUS APURAÇÃO**. Ela contém uma fórmula auxiliar de triagem relacionada aos alertas de CH e a possíveis justificativas. Não substitui a análise de horas em `CH_ANALISE` nem aprova automaticamente uma ocorrência.

| Cenário | Indicação esperada em AB |
| --- | --- |
| 24h previstas e 12h realizadas, sem observação | `PENDENTE` — CH abaixo da referência |
| Divergência acompanhada de férias em K | Férias informadas — conferir período/horas |
| Escala zerada com licença médica em K | Licença médica informada — confirmar período |
| RDC ou carga horária reduzida em L | Redução informada — confirmar percentual quando necessário |
| `SEG / QUA + COMPL.` em L | Complementação informada — conferir horas |
| `QUINTA + COMP. DOM` em L | Compensação informada — confirmar significado local |

**Importante:** as fórmulas originais da planilha podem não considerar todas as justificativas que aparecem na análise Python. Quando houver divergência entre `VERIFICAÇÕES` e `CH_ANALISE`, encaminhe o caso para homologação da regra, sem apagar ou alterar a fórmula.

## 7. Como encaminhar uma pendência

Antes de contactar a unidade, reúna: competência, unidade, identificação do vínculo por meio autorizado, CH esperada, CH apurada, diferença em horas e eventual observação em K/L. Confirme se o cadastro oficial está atualizado e se a ocorrência depende de esclarecimento de jornada, autorização de redução ou comprovação de afastamento.

Nunca modifique artificialmente horários de plantão apenas para eliminar o alerta.

## 8. Resolução de problemas

| Mensagem ou sintoma | Possível causa | Ação recomendada |
| --- | --- | --- |
| `CH invalida no cargo ...` | Modelo incompatível ou leitor antigo de duração Excel | Confirme se está utilizando a versão atual; não altere a tabela CH para contornar |
| `Escala sem aba compativel` | Estrutura fora dos formatos suportados | Confirme nomes de abas; solicite suporte para novo importador |
| `A escala deve ter uma unica unidade` | Mais de uma unidade no mesmo arquivo | Separe por unidade e processe novamente |
| `Banco: aba obrigatoria ... nao encontrada` | Banco incorreto ou aba renomeada | Utilize o banco oficial esperado |
| `Banco: cabecalho ... mudou` | Colunas de cadastro modificadas | Solicite validação da versão e ajuste do importador |
| `Modelo: aba obrigatoria ... nao encontrada` | Modelo errado ou incompleto | Recarregue o modelo institucional fixo |
| `VINCULO_AMBIGUO` | Mesmo profissional com mais de uma matrícula possível | Conferir o vínculo no banco/RH |
| `IDENTIDADE_INSUFICIENTE` | Não há duas evidências independentes utilizáveis | Verificar ID, CPF e nome no banco |
| `IDENTIDADE_NAO_LOCALIZADA` | Pessoa ausente do snapshot ou dados incompatíveis | Investigar nova admissão ou erro cadastral |
| `PROFISSIONAL_OUTRA_UNIDADE` | Pessoa localizada em outra unidade no banco | Conferir lotação ou transferência |
| `STATUS_EXCLUIDO` | Registro desligado/inativo ou admissão cancelada | Conferir se deveria constar na escala |
| `RDC_CONFIRMAR_PERCENTUAL` | RDC sem porcentagem clara | Confirmar percentual e autorização |
| `DURACAO_ATIPICA` | Plantão não positivo ou acima do limite de triagem | Conferir início/fim do plantão |
| `DATA_INVALIDA` | Formato de data/hora não reconhecido | Conferir padrão `DD/MM/AAAA HH:MM` e códigos de ausência |
| Botão de processamento desabilitado | Arquivo obrigatório ausente ou competência inválida | Conferir três uploads e `AAAA-MM` |
| Nenhum resultado nas colunas de fórmula | O Excel ainda não recalculou as fórmulas | Habilitar cálculo automático; usar `Ctrl + Alt + F9` |
| Falha ao montar exportação | Modelo incompatível ou limite de linhas excedido | Usar o modelo correto e comunicar ao suporte |
| Aplicativo não abre em `localhost:8501` | Servidor não iniciado, erro no terminal ou porta ocupada | Executar o comando Streamlit e verificar o terminal |

## 9. Suporte e privacidade

Ao abrir um chamado, informe: **mensagem exata do erro, etapa, competência, versão da aplicação e nomes das abas**. Sempre que possível, envie um exemplo **com dados fictícios** que reproduza o problema.

**Não compartilhe CPF, dados de afastamento, banco oficial ou planilhas de conferência preenchidas em repositórios públicos, conversas ou canais não autorizados.**
