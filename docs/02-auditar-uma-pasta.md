# 2. Auditar notas

Para treinar com segurança, use a nota fictícia `exemplos/nota_exemplo.xml` (fica na pasta do programa).

## Primeira vez
1. Abra o VHM. A tabela oficial da Receita já vem carregada (o rodapé mostra quantas regras foram lidas).
2. Em **Escritório**, configure a marca d'água ([05](05-escritorio-marca-dagua.md)). É opcional, mas deixa os PDFs com a sua cara.

## Auditar uma nota só
1. Menu **Auditoria** → **Selecionar XML...** e escolha o arquivo.
2. A auditoria roda sozinha. A tabela mostra, linha a linha, o que está na nota e o que deveria estar:
   - **IDEAL**: está certo. **AJUSTE**: precisa corrigir. **ALERTA**: atenção, confirme.
3. Clique **Gerar PDF para o Cliente**. O PDF vai para a pasta `Relatorios_PDF`.

![Tela de auditoria](img/tela-auditoria.png)

> A caixa **Consultar CNAE do CNPJ online** deve ficar ligada para o programa recomendar pelo CNAE. Desligada, ele só confere os códigos da própria nota.
> A nota de exemplo usa um CNPJ inventado; por isso, com a caixa ligada, o CNAE não será encontrado. Desligue-a para testar com o exemplo.

## Auditar uma pasta inteira (o caso mais comum)
Use **Lote Incorretos (Pasta Raiz)...** e escolha a pasta que contém os XMLs. Ela pode ter subpastas (por exemplo, uma por mês).

O programa:
1. Lê todos os XMLs, de todas as subpastas.
2. Descarta notas **canceladas, substituídas** e arquivos de **evento**.
3. Consulta o CNAE de cada CNPJ (uma vez por empresa).
4. Pula as empresas cujas notas estão todas corretas.
5. Gera **um PDF por empresa** (usando a nota mais recente do serviço que ela mais emite), em ordem alfabética.

Ao terminar, clique **Abrir Pasta dos PDFs**. Dentro da pasta do lote:
- **PDFs na pasta principal**: guias em linguagem simples, para enviar ao cliente.
- **Subpasta `Escritorio`**: relatório técnico com o diagnóstico completo (erro × acerto), para uso interno.

> O botão **Auditar Pasta...** faz o mesmo só para a pasta escolhida, sem subpastas, e salva direto em `Relatorios_PDF`. Para muitas empresas, prefira o lote acima. **Abrir Último PDF** abre o último arquivo gerado.

## Lendo o guia do cliente
![Guia do cliente](img/guia-do-cliente.png)

- **Passo a passo**: os 5 códigos para copiar no Emissor Nacional.
- **O que muda em relação à sua última nota**: só o que estava diferente.
- **Fez outro tipo de serviço?**: se a empresa tem outros CNAEs de serviço, cada um aparece com seus códigos.
- Quando há **aviso amarelo "Antes de emitir, fale com o escritório"**: a nota usa um serviço que não está no CNPJ, ou o CNAE é genérico. Confirme antes de enviar.
- Quando o código é **200052** (redução de 30%), o PDF explica que o direito depende de condições dos sócios (art. 127 da LC 214). Confirme.

## Se algo não sair como esperado
| Sintoma | O que fazer |
|---|---|
| "Falta a planilha de referência" | Em **Configurações**, clique em **Voltar à tabela que veio com o programa** ou **Atualizar tabela da Receita** |
| CNAE não encontrado | Sem internet, CNPJ inexistente ou API fora do ar. Tente de novo; desligue a consulta para conferir só a nota |
| Aviso "CNAE sem mapeamento" | O CNAE ainda não está no mapa. Inclua-o ([04](04-mapa-de-cnae.md)) |
| PDF não abre / nome repetido | O programa cria `(2)`, `(3)`... se o arquivo estiver aberto |
