# 5. Marca d'água e assinatura do escritório

Os PDFs podem sair com a identificação do seu escritório.

![Tela do escritório](img/tela-escritorio.png)

## Configurar
1. Menu **Escritório**.
2. Digite o **CNPJ do escritório** e clique em **Buscar dados**. O programa preenche razão social, nome fantasia, endereço, telefone e e-mail.
   Todos os campos podem ser corrigidos à mão.
3. Em **Nome na marca d'água**, escreva como quer que apareça (por padrão, o nome fantasia).
4. Em **Análise técnica realizada por**, escreva o nome de quem assina a análise.
5. Deixe ligada a chave **Aplicar marca d'água nos PDFs** se quiser a marca grande ao fundo.
6. Clique em **Salvar**. A prévia ao lado mostra como a página ficará. **Só o que foi salvo vale** para os PDFs seguintes.

## O que aparece no PDF
- **Marca d'água** reta e centralizada em todas as páginas, com o nome do escritório (quebrado em linhas equilibradas, se for longo) e o CNPJ.
- **Assinatura na lateral esquerda** de todas as páginas, deitada, em Times:
  *"Documento gerado e análise técnica realizada por: (nome)"*, com os dados do escritório logo abaixo.
- A assinatura só aparece se o campo do nome estiver preenchido. Com tudo em branco, o PDF sai sem nada disso.

## Observações
- A busca usa as mesmas APIs públicas do CNAE (BrasilAPI, CNPJ.ws, ReceitaWS) e precisa de internet. Sem internet, preencha manualmente.
- Os dados ficam em `%LOCALAPPDATA%\Auditor_NFSe\escritorio.json`, só neste computador.
