# PolicyTech Downloader

Automação em **PowerShell + Windows Forms** para pesquisar documentos no PolicyTech, selecionar resultados quando existem várias correspondências, baixar os arquivos em PDF e atualizar a base Excel do PolicyTech.

> Este projeto foi desenvolvido para uso em ambiente Windows corporativo. A automação utiliza Microsoft Edge, Excel, Windows Forms e coordenadas fixas de tela. Antes de utilizar em outro computador, revise as configurações e calibre as coordenadas.

## Funcionalidades

| Recurso | Descrição |
| --- | --- |
| Interface gráfica | Janela Windows Forms para pesquisar, baixar e acompanhar o status da tarefa. |
| Pesquisa por código ou palavra-chave | A busca normaliza acentos, diferenciação entre maiúsculas/minúsculas e espaços. |
| Vários documentos | Permite adicionar vários códigos ou palavras-chave a uma lista e processá-los em sequência. |
| Seleção de resultados | Quando uma pesquisa retorna vários documentos, exibe uma lista com rolagem e filtro textual. |
| Arquivos já salvos | Permite abrir um arquivo existente ou pesquisar novamente. |
| Filtro por formato | Na janela de arquivos existentes, filtra entre todos os tipos, PDF, Excel e Word. |
| Atualização da base | Baixa uma nova base Excel e substitui o `BD - PolicyTech.xlsx` existente. |
| Fechamento automático | Fecha a aba do PolicyTech depois do salvamento e encerra a janela ao terminar a tarefa. |
| Atalhos | Enter adiciona item, Delete remove item, Ctrl+Enter inicia a busca e Ctrl+F foca filtros. |
| Abertura automática | Abre o Microsoft Edge e acessa o PolicyTech sem exigir abertura manual prévia. |

## Estrutura do projeto

```
PolicyTechDownloader/
├── PolicyTechDownloader.ps1   # Aplicação principal
├── coordenadas.ps1            # Capturador de coordenadas do mouse
└── README.md                  # Documentação do projeto
```

## Requisitos

O programa deve ser executado em um computador Windows com os seguintes componentes disponíveis:

| Requisito | Finalidade |
| --- | --- |
| Windows PowerShell 5.1 | Execução do script e compatibilidade com Windows Forms. |
| Microsoft Edge | Acesso automático ao PolicyTech. |
| Microsoft Excel | Leitura da base e atualização do arquivo Excel. |
| Acesso ao PolicyTech | Pesquisa e download dos documentos. |
| .NET Framework/Windows Forms | Interface gráfica e caixas de diálogo. |
| Permissão para gravar arquivos | Salvamento da base e dos PDFs. |

O script utiliza `Add-Type -AssemblyName System.Windows.Forms` e `Add-Type -AssemblyName System.Drawing`, portanto não é um script genérico para Linux ou macOS.

## Configuração obrigatória

Abra `PolicyTechDownloader.ps1` em um editor de texto e revise principalmente o bloco `CONFIGURACAO` no início do arquivo:

```
$PastaPrincipal = "C:\Caminho\Da\Pasta\PolicyTech"
$ArquivoBase = Join-Path $PastaPrincipal "BD - PolicyTech.xlsx"
$PastaDownloads = Join-Path $env:USERPROFILE "Downloads"
$PolicyTechUrl = "https://adm.policytech.com/"
```

A variável `$PastaPrincipal` deve apontar para a pasta que contém a base `BD - PolicyTech.xlsx` e onde os documentos serão armazenados. Não mantenha no GitHub um caminho corporativo específico, nome de usuário ou informação interna se o repositório for público.

O script cria uma subpasta para cada código ou palavra-chave pesquisada. Caracteres inválidos para nomes de arquivos e pastas são substituídos por `_`.

## Como executar o script

Abra o Windows PowerShell e vá até a pasta do projeto:

```
cd "C:\Caminho\PolicyTechDownloader"
```

Se a política de execução impedir scripts locais, a forma menos invasiva de liberar apenas esta execução é:

```
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

Depois execute:

```
.\PolicyTechDownloader.ps1
```

O script abre a janela gráfica e inicia no modo de um documento.

## Como pesquisar um documento

No modo **1 documento**, digite um código ou palavra-chave e clique em **Pesquisar e Baixar**. O programa abre o Edge, acessa o PolicyTech, seleciona o site configurado, pesquisa o documento e salva o PDF na pasta correspondente.

Quando mais de um documento corresponder à pesquisa, uma janela de seleção será exibida. Essa janela possui uma lista rolável, contador de resultados e campo para filtrar por título ou idioma. Selecione o documento desejado e clique em **Baixar documento selecionado**. Também é possível dar duplo clique no resultado.

A busca normaliza acentos e caixa de texto. Por exemplo, `laranja`, `LARANJA` e `laranjá` são tratados de forma equivalente durante a pesquisa textual.

## Como usar vários documentos

Selecione **Vários documentos**. Em vez de usar um campo multilinear, a interface possui um campo de entrada individual e uma lista controlada:

1. Digite um código ou palavra-chave.

1. Clique em **Adicionar**.

1. Repita o processo para os demais itens.

1. Use **Remover selecionado** se precisar retirar um item.

1. Clique em **Pesquisar e Baixar**.

Itens vazios e duplicados são ignorados. Os documentos são processados na ordem em que foram adicionados.

### Atalhos de teclado

| Atalho | Ação |
| --- | --- |
| Enter no campo de item | Adiciona o item à lista. |
| Delete com um item selecionado | Remove o item selecionado. |
| Ctrl+Enter | Inicia a pesquisa e o download. |
| Ctrl+F na janela de resultados | Foca a barra de filtro. |
| Duplo clique em um resultado | Seleciona o documento. |

## Atualização da base Excel

Marque **Desejo atualizar a base do PolicyTech** e confirme a operação. O script abre o PolicyTech, executa a rotina de atualização, procura o novo download em `Downloads` e reconhece arquivos `.xlsx`, `.xlsm` e `.xls`.

A base baixada é movida para um nome temporário e depois instalada como:

```
BD - PolicyTech.xlsx
```

O arquivo antigo é removido sem pedir confirmação. Se o arquivo antigo estiver aberto no Excel ou bloqueado por outro processo, o script preserva o novo arquivo com nome temporário em `Downloads` e informa que o Excel deve ser fechado.

## Abertura automática do Edge

A função `Abrir-PolicyTech` executa:

```
Start-Process `
    -FilePath "msedge.exe" `
    -ArgumentList $PolicyTechUrl
```

Portanto, o Edge não precisa estar aberto antes. O script inicia o navegador, aguarda o carregamento da página e tenta trazer a janela para frente. Se o Edge estiver instalado em um caminho fora do padrão e `msedge.exe` não for localizado, ajuste a função para usar o caminho completo do executável.

## Como a automação funciona

O fluxo principal é dividido em etapas:

1. A interface coleta um ou mais códigos/palavras-chave.

1. O script verifica se já existem arquivos na pasta do item.

1. O Edge é aberto automaticamente no PolicyTech.

1. A automação seleciona o site e o SA configurados usando coordenadas de mouse.

1. O campo de busca do PolicyTech é preenchido.

1. A base Excel é lida por automação COM do Excel.

1. Os títulos correspondentes são filtrados.

1. O usuário escolhe um resultado quando há mais de uma correspondência.

1. O documento é aberto e salvo em PDF.

1. A aba do PolicyTech é fechada com `Ctrl+W` depois que o arquivo é salvo.

1. Ao fim da lista, a janela principal é encerrada automaticamente.

## Coordenadas de tela

A automação depende de coordenadas como `$X_Find`, `$Y_Find`, `$X_Salvar` e outras variáveis no bloco `COORDENADAS - POLICYTECH`. Essas coordenadas foram definidas para uma combinação específica de resolução, escala do Windows, posição da janela e layout do PolicyTech.

O arquivo `coordenadas.ps1` é um capturador auxiliar. Execute-o no Windows para capturar coordenadas do mouse:

```
.\coordenadas.ps1
```

Clique com o botão esquerdo para registrar `X` e `Y`. Pressione **Esc** para encerrar. Depois substitua os valores correspondentes no script principal.

## Segurança e privacidade

O script pode conter caminhos de rede, nomes de usuários, URLs internas e lógica específica do ambiente corporativo. Antes de publicar o repositório, revise e remova:

- caminhos absolutos contendo nomes de usuários ou empresas;

- credenciais, tokens, cookies ou senhas;

- URLs internas que não deveriam ser públicas;

- bases Excel reais ou documentos baixados;

- logs que contenham títulos, nomes ou informações corporativas.

O PS2EXE não protege o código-fonte. Um executável PowerShell pode ser analisado e o script empacotado pode ser extraído. Não inclua segredos no `.ps1` ou no `.exe`.

## Transformar o script em EXE

A forma mais prática é usar o PS2EXE em um computador Windows. Quando a rede corporativa bloquear o PowerShell Gallery, o EXE pode ser gerado em outro computador e transferido por um meio aprovado pela empresa.

Com o módulo PS2EXE instalado:

```
Install-Module ps2exe -Scope CurrentUser
Import-Module ps2exe
```

Gere o executável como aplicação Windows Forms:

```
Invoke-ps2exe `
  -InputFile ".\PolicyTechDownloader.ps1" `
  -OutputFile ".\PolicyTechDownloader.exe" `
  -NoConsole `
  -STA `
  -DPIAware
```

A opção `-NoConsole` remove a janela preta do console. A opção `-STA` é importante para aplicações Windows Forms e automações COM. A opção `-DPIAware` ajuda a lidar com escala de exibição do Windows.

O EXE ainda depende do Edge, Excel, PolicyTech, caminhos configurados e coordenadas compatíveis no computador onde será executado.

## Solução de problemas

### O PowerShell não permite executar o script

Use uma liberação temporária para a sessão atual:

```
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

### O Edge não abre

Confirme se o Microsoft Edge está instalado e teste:

```
Start-Process msedge.exe -ArgumentList "https://adm.policytech.com/"
```

Se o comando falhar, configure o caminho completo do Edge na função `Abrir-PolicyTech`.

### O PDF é salvo no lugar errado

Revise as coordenadas `$X_PDF_Menu`, `$X_PDF`, `$X_CampoNome` e `$X_Salvar`. Verifique também se a escala de exibição do Windows é a mesma usada durante a calibração.

### A busca não encontra todos os documentos

Confirme os nomes das colunas da base Excel, especialmente `Title`, `Language` e a coluna que contém o link. Verifique também se o idioma está sendo filtrado. A busca por palavra-chave compara o texto normalizado do título.

### A base não é substituída

Feche o arquivo `BD - PolicyTech.xlsx` no Excel e tente novamente. O arquivo não pode estar aberto ou bloqueado por outro processo durante a substituição.

### O EXE abre, mas a automação falha

Execute primeiro o `.ps1` no mesmo computador para separar problemas de empacotamento de problemas de ambiente. Depois confira resolução, escala, posição das janelas, versão do Edge, sessão autenticada e coordenadas.

## Publicação no GitHub

Crie um repositório privado se o código contiver detalhes de ambiente corporativo:

```bash
gh repo create PolicyTechDownloader --private --source . --remote origin --push
```

Ou crie o repositório pela interface do GitHub e execute:

```bash
git init
git add README.md PolicyTechDownloader.ps1 coordenadas.ps1
git commit -m "Documenta o PolicyTech Downloader"
git branch -M main
git remote add origin https://github.com/SEU_USUARIO/PolicyTechDownloader.git
git push -u origin main
```

Antes do `git add`, confirme que nenhum BD, PDF, log ou arquivo com informação corporativa está no diretório. Para um projeto interno, mantenha o repositório privado e siga as regras da empresa.

## Licença

Este projeto é destinado exclusivamente para uso corporativo interno e pessoal no computador do usuário, utilizando recursos e acessos disponibilizados pela Archer Daniels Midland Company (ADM).

O código e seus respectivos componentes são disponibilizados para fins de demonstração, referência e exemplo, especialmente para usuários que não possuem acesso ao ambiente corporativo necessário para executar ou utilizar diretamente a solução.

O projeto não deve ser redistribuído, publicado ou utilizado fora do ambiente e das finalidades autorizadas pela organização. O acesso, utilização, reprodução ou modificação do código deve respeitar as políticas internas, normas de segurança da informação e demais diretrizes aplicáveis da ADM.
