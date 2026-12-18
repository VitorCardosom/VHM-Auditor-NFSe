# 4. Mapa de CNAE → serviço

É o arquivo que define **qual código recomendar para cada CNAE**. Você pode ajustá-lo sem mexer em código.

## Como editar
1. **Configurações → Editar mapa de CNAE (abre no Excel)**.
   Na primeira vez, o programa cria uma cópia em `%LOCALAPPDATA%\Auditor_NFSe\mapa_cnae_servico.csv` e a abre.
2. Altere, **salve como CSV** (separador `;`) e rode a auditoria de novo. Não precisa reiniciar.
3. A cópia editada vale mais que a que vem com o programa. Para voltar ao padrão, apague essa cópia.

## Colunas
| Coluna | Significado |
|---|---|
| `cnae` | CNAE de 7 dígitos, sem pontuação (ex.: `8211300`) |
| `atividade` | Nome, só para você se orientar |
| `item_lc116` | Item da lista de serviços (ex.: `17.02`) |
| `nbs` | NBS de 9 dígitos, sem pontos |
| `cclasstrib` | 6 dígitos. Use `000001` salvo regra específica (ex.: `200046` construção, `200052` profissões regulamentadas, `200029` saúde) |
| `revisar` | `sim` marca o CNAE como "confirmar com o escritório"; deixe em branco se não houver dúvida |
| `observacao` | Aparece no relatório quando `revisar` = `sim` |

## Regras do mapa
- Pode haver **várias linhas para o mesmo CNAE**. A **primeira é o padrão**; as demais são combinações também aceitas (se a nota já usa uma delas, ela é considerada certa).
- A combinação `item + nbs + cclasstrib` **precisa existir na planilha de referência**. Se não existir, a linha é ignorada.
- CNAE de comércio e indústria não entram: o programa só recomenda para atividades de serviço.
- Um CNAE de serviço que **não está no mapa** aparece no relatório como "CNAE sem mapeamento"; nenhum código é presumido para ele.

## Exemplo
```
cnae;atividade;item_lc116;nbs;cclasstrib;revisar;observacao
8211300;Serviços de escritório e apoio administrativo;17.02;118064000;000001;;
4120400;Construção de edifícios;7.02;101011100;200046;;NBS padrão: edificação residencial
4120400;Construção de edifícios;7.02;101012200;200046;;
```

## Dicas
- O Excel remove zeros à esquerda ao salvar CSV (`0161003` vira `161003`). O programa recompõe, mas confira.
- Escolha o NBS pelo que a empresa **realmente presta**; a planilha de referência lista as opções válidas de cada item.
