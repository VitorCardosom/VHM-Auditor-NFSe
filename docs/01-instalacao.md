# 1. Instalação

## Para usar o programa (sem mexer em código)
1. Baixe **`VHM-Instalador-1.1.0.exe`** na página de *Releases* do projeto.
2. Dê dois cliques no arquivo. Se o Windows avisar que o editor é desconhecido, clique em **Mais informações → Executar assim mesmo**
   (o instalador ainda não tem assinatura digital paga).
3. Siga o assistente, sempre em **Avançar**:

| Tela | O que fazer |
|---|---|
| Para quem instalar | Escolha **somente para mim** (não pede senha de administrador) ou **todos os usuários**. |
| Licença | Leia e marque **Aceito o acordo**. |
| Pasta de destino | Aceite a sugerida ou clique em **Procurar...** para escolher outra. |
| Pasta do Menu Iniciar | Aceite ou escolha outro nome de pasta. |
| Tarefas adicionais | Marque se quer o **ícone na Área de Trabalho** e/ou os **atalhos do Menu Iniciar**. Ambos são opcionais. |
| Resumo | Clique em **Instalar**. |
| Concluir | Deixe marcado **Abrir o VHM agora** se quiser começar já. |

4. Pronto. O programa já vem com a tabela oficial da Receita; não é preciso baixar nem escolher planilha nenhuma. Para atualizá-la no futuro, veja [03-trocar-planilha.md](03-trocar-planilha.md).

## Onde ficam as coisas
| O quê | Onde |
|---|---|
| Programa | A pasta que você escolheu na instalação |
| PDFs gerados | Pasta `Relatorios_PDF` dentro da pasta do programa; se ela não for gravável, `Documentos\Auditor_NFSe_Relatorios` |
| Dados do escritório, tabela atualizada, planilha escolhida, mapa de CNAE editado, cache de CNPJ | `%LOCALAPPDATA%\Auditor_NFSe` |

## Desinstalar
**Configurações do Windows → Aplicativos → VHM Auditor NFS-e → Desinstalar** (ou o atalho *Desinstalar VHM* no Menu Iniciar).
A desinstalação **não apaga** os seus PDFs nem as suas configurações. Para removê-los, apague a pasta `Auditor_NFSe` em `%LOCALAPPDATA%`
e a pasta `Relatorios_PDF`.
