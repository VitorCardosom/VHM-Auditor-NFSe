# 3. Tabela de referência: atualizar ou trocar

O programa **já vem com a tabela oficial** da Reforma Tributária, gerada diretamente dos dados públicos da Receita Federal
(repositório `ReceitaFederal/calculadora-rtc-regime-regular`, licença MIT). Não é preciso baixar nem comprar nada.

![Configurações](img/tela-configuracoes.png)

Em **Configurações** você vê a tabela em uso, quantas regras ela tem, a data de vigência e o commit da Receita de onde veio.

## Atualizar quando a Receita publicar dados novos
1. **Configurações → Atualizar tabela da Receita**.
2. Confirme. O programa baixa os dados públicos (cerca de 5 MB), monta a base oficial e gera a tabela nova. Leva cerca de um minuto.
3. A tabela nova só substitui a atual depois de conferida; se algo falhar, a atual continua em uso.

Precisa de internet. Nenhum dado seu ou dos seus clientes é enviado. Para voltar à tabela original do programa, clique em
**Voltar à tabela que veio com o programa**.

> Depois de atualizar, confira o `mapa_cnae_servico.csv`: se a Receita mudar uma combinação de NBS, a linha do mapa que a usa
> deixa de ser reconhecida e o CNAE aparece como "sem mapeamento" ([04](04-mapa-de-cnae.md)).

## Usar outra planilha
Se você tem uma planilha própria no mesmo formato, clique em **Escolher planilha...**. O programa **confere o formato** antes de
aceitar; se houver erro, mostra o que falta e **não troca nada**.

## Formato exigido
Arquivo `.xlsx` (não `.xls` nem `.csv`) com **estas 3 abas**, com os nomes exatos. A **linha 1 é o cabeçalho** e os dados começam na linha 2.
Outras abas e colunas extras são permitidas e ignoradas.

### Aba `CST IBS-CBS`
| Coluna | Cabeçalho |
|---|---|
| A | CST |
| B | Descrição |

### Aba `cClassTrib IBS-CBS`
| Coluna | Cabeçalho (começa com) | Conteúdo |
|---|---|---|
| A | CST | 3 dígitos (ex.: `000`) |
| B | Situação | texto |
| C | cClassTrib | 6 dígitos (ex.: `000001`) |
| D | Descrição | texto |
| E | Tipo de alíquota | texto |
| F | % redução CBS | número de 0 a 1 (ex.: `0,6` = 60%) |
| G | % redução IBS | número de 0 a 1 |
| H | Comprador toma crédito | Sim/Não |
| M | Base legal | texto |
| R | Simples | tipo de receita (tpRBSN) |

### Aba `Serviços (LC 116)`
| Coluna | Cabeçalho (começa com) | Conteúdo |
|---|---|---|
| A | Item LC 116 | ex.: `17.02` |
| B | Serviço | descrição do item |
| C | NBS | 9 dígitos, ex.: `118064000` |
| D | Descrição NBS | texto |
| E | cIndOp | 6 dígitos, ex.: `100301` |
| F | Local de incidência | texto |
| G | CST | 3 dígitos |
| H | cClassTrib | 6 dígitos |
| I | Descrição cClassTrib | texto |
| J | Prestação onerosa | Sim/Não |
| K | Comprador no exterior | Sim/Não |
| L | Vale a partir de | data |
| M | Confira | observação (pode ficar em branco) |

Cada linha desta aba é uma combinação válida **item da LC 116 + NBS** com o CST, o cClassTrib e o cIndOp dela.
A comparação dos cabeçalhos ignora maiúsculas e acentos.

## Mensagens de erro e como resolver
| Mensagem | Causa | Solução |
|---|---|---|
| "Falta a aba '...'" | Nome da aba diferente ou ausente | Renomeie a aba exatamente como acima |
| "a coluna C deveria se chamar 'NBS' (está '...')" | Colunas em outra ordem | Reordene as colunas conforme as tabelas acima |
| "está sem dados abaixo do cabeçalho" | Aba vazia | Confira se copiou os dados |
| "não parece uma planilha do Excel (.xlsx) válida" | Arquivo corrompido, de outro formato ou aberto no Excel | Salve como `.xlsx`, feche o Excel e tente de novo |

## Para quem usa pelo código
A mesma atualização pode ser feita com `python tabela_receita.py` ([06](06-para-desenvolvedores.md)).
Para testes, a variável de ambiente `AUDITOR_PLANILHA` indica outra planilha.
