# Avisos de terceiros

Os dados e bibliotecas abaixo têm licenças próprias, que continuam valendo e **não** são alteradas pela licença do VHM.

## Dados tributários (incluídos: `REF.T/tabela_reforma_receita.xlsx`)
As tabelas de CST, cClassTrib e serviços (LC 116 x NBS) são publicadas pela Receita Federal do Brasil no repositório
`github.com/ReceitaFederal/calculadora-rtc-regime-regular`, sob licença MIT (Copyright (c) 2026 Receita Federal do Brasil).

O arquivo `REF.T/tabela_reforma_receita.xlsx` é gerado automaticamente desses dados pelo `tabela_receita.py`, sem alteração de
conteúdo; a aba **Leia-me** traz o commit de origem, a data de vigência e o texto completo da licença MIT. Esse arquivo segue a
licença MIT da Receita (não a do VHM): pode ser usado, copiado e redistribuído livremente, mantido o aviso.
O VHM não tem vínculo com a Receita Federal.

## Bibliotecas usadas
| Biblioteca | Uso | Licença |
|---|---|---|
| openpyxl | leitura da planilha | MIT |
| ReportLab | PDF alternativo | BSD |
| Pillow | geração do ícone (só desenvolvimento) | HPND |
| PyInstaller | empacotamento do .exe (só desenvolvimento) | GPL-2.0 com exceção para programas empacotados |
| Python / Tkinter | linguagem e interface | PSF |
| Inno Setup | criação do instalador (só desenvolvimento) | licença própria, gratuita |

As APIs públicas de consulta de CNPJ (BrasilAPI, CNPJ.ws e ReceitaWS) são serviços de terceiros, com termos próprios.
