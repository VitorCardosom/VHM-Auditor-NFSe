# 6. Para desenvolvedores

> A licença ([LICENSE](../LICENSE)) permite usar e redistribuir o programa **de graça e sem modificação** (venda proibida). Alterar o código ou criar derivados exige autorização do autor.
> Esta página serve para quem for rodar, estudar ou gerar o instalador a partir do código **idêntico ao original**.

## Rodar pelo código
Requisitos: Windows, Python 3.10 ou superior.
```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python auditor_gui.py
```
Pela linha de comando:
```powershell
python auditor_nfse.py exemplos\nota_exemplo.xml --sem-cnpj --saida-pdf saida.pdf
python auditor_nfse.py pasta_com_xmls\
```

## Testes
```powershell
python -m unittest discover -s tests -v
```
Todos os testes rodam com a tabela que vem no repositório (`REF.T/tabela_reforma_receita.xlsx`). Para testar com outra planilha:
```powershell
$env:AUDITOR_PLANILHA = "C:\caminho\outra_planilha.xlsx"
python -m unittest discover -s tests -v
```
O gerador da tabela é testado com uma base mínima montada no próprio teste, sem internet (`test_tabela_receita.py`).

## Regerar a tabela da Receita
```powershell
python tabela_receita.py                      # dados mais recentes, vigência de hoje
python tabela_receita.py --data 2027-01-01    # vigência em outra data
```
O script baixa a pasta `flyway/sql` do repositório `ReceitaFederal/calculadora-rtc-regime-regular`, aplica os scripts na ordem
(como a Receita faz, em SQLite) e grava `REF.T/tabela_reforma_receita.xlsx`. A aba **Leia-me** registra o commit, a data de vigência
e a licença MIT dos dados. O botão **Atualizar tabela da Receita** do programa usa o mesmo código.

## Gerar o executável e o instalador
Instale `pip install -r requirements-dev.txt` e o [Inno Setup 6](https://jrsoftware.org/isinfo.php). Depois:
```powershell
powershell -ExecutionPolicy Bypass -File installer\construir.ps1
```
Isso roda os testes, gera `dist\VHM.exe` (PyInstaller, já com a tabela da Receita) e `dist\VHM-Instalador-1.1.0.exe` (Inno Setup).
Para mudar a versão, edite `sobre.py`, `installer\VHM.iss` e `installer\version_info.txt`.

## Estrutura
| Arquivo | Função |
|---|---|
| `auditor_nfse.py` | Leitura do XML, consulta de CNAE, cruzamento, PDFs |
| `auditor_gui.py` | Interface |
| `tema.py` | Cores, botões e componentes visuais |
| `marca.py` | Marca d'água, assinatura e busca de CNPJ do escritório |
| `sobre.py` | Nome, versão e autoria |
| `tabela_receita.py` | Gera a tabela a partir dos dados públicos da Receita |
| `REF.T/tabela_reforma_receita.xlsx` | Tabela da Receita que acompanha o programa (dados MIT) |
| `REF.T/mapa_cnae_servico.csv` | Mapa CNAE → serviço |
| `recursos/` | Ícone e o script que o gera |
| `installer/` | Script do instalador e do empacotamento |
| `tests/` | Testes automatizados (dados fictícios) |

## Não publique
Nunca coloque no repositório XMLs, PDFs de clientes nem planilhas compradas de terceiros. O `.gitignore` já bloqueia esses arquivos (só a tabela gerada da Receita é liberada).
