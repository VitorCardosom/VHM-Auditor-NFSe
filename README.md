# VHM — Auditor de NFS-e (Reforma Tributária)

Programa para Windows que confere as notas fiscais de serviço (NFS-e, padrão nacional) contra a tabela da Reforma Tributária
(IBS/CBS) e gera, para cada cliente, um **guia simples de como preencher a nota** a partir de 01/01/2027.

![Tela de auditoria](docs/img/tela-auditoria.png)

## O que ele faz
- Lê os XMLs das suas notas (um arquivo ou uma pasta inteira, com subpastas) e ignora notas canceladas, substituídas e eventos.
- Consulta o CNAE do CNPJ de cada empresa e **recomenda o código do serviço, o NBS, o CST, o cClassTrib e o cIndOp** com base na atividade.
- Mostra onde a nota está errada e qual é o acerto.
- Gera dois PDFs por empresa: um **guia em linguagem simples para o cliente** e um **relatório técnico para o escritório**.
- Coloca a **marca d'água e a assinatura do seu escritório** (dados puxados pelo CNPJ) em todos os PDFs.

![Guia do cliente](docs/img/guia-do-cliente.png)

## Comece por aqui
| Quero... | Leia |
|---|---|
| Instalar o programa | [docs/01-instalacao.md](docs/01-instalacao.md) |
| Auditar uma nota ou uma pasta de notas | [docs/02-auditar-uma-pasta.md](docs/02-auditar-uma-pasta.md) |
| Trocar/atualizar a planilha de referência | [docs/03-trocar-planilha.md](docs/03-trocar-planilha.md) |
| Ajustar a recomendação por CNAE | [docs/04-mapa-de-cnae.md](docs/04-mapa-de-cnae.md) |
| Configurar a marca d'água do escritório | [docs/05-escritorio-marca-dagua.md](docs/05-escritorio-marca-dagua.md) |
| Rodar pelo código, testar e gerar o instalador | [docs/06-para-desenvolvedores.md](docs/06-para-desenvolvedores.md) |

Quer testar sem usar dados reais? Há uma nota fictícia em [`exemplos/nota_exemplo.xml`](exemplos/nota_exemplo.xml).

## Importante saber
- **A planilha de referência não acompanha o programa.** Você escolhe o arquivo `.xlsx` uma única vez (o programa pede na primeira abertura). Formato exigido: [docs/03-trocar-planilha.md](docs/03-trocar-planilha.md).
- **É uma ferramenta de apoio, não substitui um contador.** A recomendação por CNAE segue o mapa em `REF.T/mapa_cnae_servico.csv`, que tem escolhas de enquadramento; os casos duvidosos saem marcados no PDF para confirmação. Confira a legislação vigente.
- **Privacidade:** para descobrir o CNAE, o programa envia o **CNPJ** das empresas às APIs públicas BrasilAPI, CNPJ.ws e ReceitaWS. Os XMLs e PDFs ficam só no seu computador. Para não consultar, desligue "Consultar CNAE do CNPJ online". Cuide dos PDFs gerados: contêm dados de clientes.

## Licença e autoria
© 2026 **VHM** — Vitor H. Cardoso de Moura.
Qualquer pessoa pode **usar e redistribuir** o programa, **somente de graça**, **idêntico ao original, sem modificações** e mantendo o nome do autor.
**É proibido vender** o programa (ou cobrar por ele). Modificar ou criar versões derivadas exige autorização por escrito. Texto completo em [LICENSE](LICENSE).
Avisos sobre dados e bibliotecas de terceiros: [NOTICES.md](NOTICES.md).

> O código é público para leitura, mas não é "software livre" no sentido estrito, porque a licença não permite modificação.
