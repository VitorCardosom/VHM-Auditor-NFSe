# 3. Escolher ou atualizar a planilha de referência

O programa usa uma planilha `.xlsx` com as tabelas oficiais da Reforma Tributária. Ela **não vem junto** com o programa.

## Escolher (primeira vez) ou trocar por uma mais nova
1. Abra **Configurações**.
2. Clique em **Escolher planilha...** e selecione o arquivo `.xlsx`.
3. O programa **confere o formato** antes de aceitar. Se estiver certo, carrega e mostra quantas regras leu
   (ex.: *1598 regras de serviços e 173 classificações*). Se estiver errado, mostra o que falta e **não troca nada**.
4. Para voltar à planilha padrão (a que estiver na pasta `REF.T`), clique em **Voltar à planilha padrão**.

![Configurações](img/tela-configuracoes.png)

A escolha fica salva; não precisa repeti-la.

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

## Atualizar quando a Receita publicar uma versão nova
1. Obtenha a planilha atualizada (do seu fornecedor, ou monte-a a partir dos dados públicos da Receita no repositório
   `github.com/ReceitaFederal/calculadora-rtc-regime-regular`).
2. Mantenha os nomes das abas e a ordem das colunas descritos acima. A forma mais simples é **copiar a planilha atual e substituir as linhas**.
3. Em **Configurações → Escolher planilha...**, selecione o arquivo novo.
4. Rode a auditoria de uma nota conhecida e confira o resultado. Depois, rode os testes, se você for desenvolvedor ([06](06-para-desenvolvedores.md)).

> Os dados brutos publicados pela Receita não estão, necessariamente, neste formato de planilha; por isso pode ser preciso montá-la.
> Depois de trocar a planilha, confira o `mapa_cnae_servico.csv`: se a Receita alterar uma combinação de NBS, a linha do mapa que a usa
> deixa de ser reconhecida ([04](04-mapa-de-cnae.md)).

## Para deixar a planilha "padrão"
Copie o arquivo para a pasta `REF.T` ao lado do programa com o nome `Tabela-cClassTrib-CST-IBS-CBS-Servicos.xlsx`.
Para testes, também vale a variável de ambiente `AUDITOR_PLANILHA` com o caminho do arquivo.
