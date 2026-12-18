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
Sem a planilha, o programa pede o arquivo ao abrir. Pela linha de comando:
```powershell
python auditor_nfse.py exemplos\nota_exemplo.xml --sem-cnpj --saida-pdf saida.pdf
python auditor_nfse.py pasta_com_xmls\
```

## Testes
```powershell
python -m unittest discover -s tests -v
```
Os testes que dependem da planilha oficial são **pulados** se ela não existir. Para rodá-los, coloque o arquivo em `REF.T\` ou aponte:
```powershell
$env:AUDITOR_PLANILHA = "C:\caminho\Tabela-cClassTrib-CST-IBS-CBS-Servicos.xlsx"
python -m unittest discover -s tests -v
```
Os testes da validação de planilha (`test_planilha.py`) e da marca d'água não precisam dela.

## Gerar o executável e o instalador
Instale `pip install -r requirements-dev.txt` e o [Inno Setup 6](https://jrsoftware.org/isinfo.php). Depois:
```powershell
powershell -ExecutionPolicy Bypass -File installer\construir.ps1
```
Isso roda os testes, gera `dist\VHM.exe` (PyInstaller, **sem** a planilha) e `dist\VHM-Instalador-1.0.0.exe` (Inno Setup).
Para mudar a versão, edite `sobre.py`, `installer\VHM.iss` e `installer\version_info.txt`.

## Estrutura
| Arquivo | Função |
|---|---|
| `auditor_nfse.py` | Leitura do XML, consulta de CNAE, cruzamento, PDFs |
| `auditor_gui.py` | Interface |
| `tema.py` | Cores, botões e componentes visuais |
| `marca.py` | Marca d'água, assinatura e busca de CNPJ do escritório |
| `sobre.py` | Nome, versão e autoria |
| `REF.T/mapa_cnae_servico.csv` | Mapa CNAE → serviço |
| `recursos/` | Ícone e o script que o gera |
| `installer/` | Script do instalador e do empacotamento |
| `tests/` | Testes automatizados (dados fictícios) |

## Não publique
Nunca coloque no repositório XMLs, PDFs de clientes nem a planilha de terceiros. O `.gitignore` já bloqueia esses tipos de arquivo.
