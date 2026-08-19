Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ============================================================
# CONFIGURACAO
# ============================================================

$PastaPrincipal = "C:\Users\i205995\OneDrive - Archer Daniels Midland Company\FICHA TECNICA - POLICY TECH"

$ArquivoBase = Join-Path $PastaPrincipal "BD - PolicyTech.xlsx"

$PastaDownloads = Join-Path $env:USERPROFILE "Downloads"

$PolicyTechUrl = "https://adm.policytech.com/"


# ============================================================
# TEMPOS
# ============================================================

$TempoEsperaPolicyTech = 8

$TempoEsperaAtualizacaoBase = 4000

$TempoEntreCliques = 500

$TempoEsperaDocumento = 6

# TEMPO PARA ABRIR A JANELA "SALVAR COMO"
$TempoEsperaSalvarComo = 4

# TEMPO DEPOIS DE CLICAR EM SALVAR
$TempoDepoisSalvar = 4


# ============================================================
# COORDENADAS - POLICYTECH
# ============================================================

$X_AbrirSites = 307
$Y_AbrirSites = 183

$X_SA = 515
$Y_SA = 275

$X_OK = 835
$Y_OK = 315

$X_Find = 811
$Y_Find = 175


# ============================================================
# COORDENADAS - DOWNLOAD DA BASE
# ============================================================

$X_Base1 = 1247
$Y_Base1 = 215

$X_Base2 = 1201
$Y_Base2 = 357


# ============================================================
# COORDENADAS - SALVAR DOCUMENTO COMO PDF
# ============================================================

# 1 - Abrir menu de PDF
$X_PDF_Menu = 1210
$Y_PDF_Menu = 227

# 2 - Selecionar PDF
$X_PDF = 632
$Y_PDF = 448

# 3 - Campo/area do nome
# NAO ALTERA O NOME.
# Apenas coloca o foco na janela.
$X_CampoNome = 91
$Y_CampoNome = 608

# 4 - Botao SALVAR
$X_Salvar = 1101
$Y_Salvar = 556


# ============================================================
# FUNCAO - LIMPAR NOME
# ============================================================

function Limpar-Nome {

    param (
        [string]$Nome
    )

    if ([string]::IsNullOrWhiteSpace($Nome)) {
        return "Documento"
    }

    $CaracteresInvalidos = [System.IO.Path]::GetInvalidFileNameChars()

    foreach ($Caractere in $CaracteresInvalidos) {

        $Nome = $Nome.Replace(
            $Caractere,
            "_"
        )
    }

    return $Nome.Trim()
}


# ============================================================
# FUNCAO - NORMALIZAR TEXTO
# ============================================================

function Normalizar-Texto {

    param (
        [string]$Texto
    )

    if ([string]::IsNullOrWhiteSpace($Texto)) {
        return ""
    }

    $Texto = $Texto.ToString().Normalize(
        [System.Text.NormalizationForm]::FormD
    )

    $StringBuilder = New-Object System.Text.StringBuilder

    foreach ($Caractere in $Texto.ToCharArray()) {

        $Categoria = [Globalization.CharUnicodeInfo]::GetUnicodeCategory(
            $Caractere
        )

        if (
            $Categoria -ne
            [Globalization.UnicodeCategory]::NonSpacingMark
        ) {

            [void]$StringBuilder.Append($Caractere)
        }
    }

    $Texto = $StringBuilder.ToString()

    $Texto = $Texto.ToLowerInvariant()

    $Texto = $Texto -replace '[^a-z0-9]+', ' '

    $Texto = $Texto -replace '\s+', ' '

    return $Texto.Trim()
}


# ============================================================
# FUNCAO - OBTER PALAVRAS DA PESQUISA
# ============================================================

function Obter-PalavrasPesquisa {

    param (
        [string]$Texto
    )

    $TextoNormalizado = Normalizar-Texto $Texto

    if ([string]::IsNullOrWhiteSpace($TextoNormalizado)) {
        return @()
    }

    return @(
        $TextoNormalizado -split ' ' |
        Where-Object {
            -not [string]::IsNullOrWhiteSpace($_)
        }
    )
}


# ============================================================
# FUNCAO - VERIFICAR CORRESPONDENCIA TITLE
# ============================================================

function Testar-CorrespondenciaTitle {

    param (
        [string]$Title,
        [string]$Pesquisa
    )

    $TitleNormalizado = Normalizar-Texto $Title

    $Palavras = Obter-PalavrasPesquisa $Pesquisa

    if ($Palavras.Count -eq 0) {
        return $false
    }

    foreach ($Palavra in $Palavras) {

        if (-not $TitleNormalizado.Contains($Palavra)) {
            return $false
        }
    }

    return $true
}


# ============================================================
# FUNCAO - OBTER PASTA DO DOCUMENTO
# ============================================================

function Obter-PastaDocumento {

    param (
        [string]$Codigo
    )

    $NomePasta = Limpar-Nome $Codigo

    return Join-Path `
        $PastaPrincipal `
        $NomePasta
}


# ============================================================
# FUNCAO - CRIAR PASTA DO DOCUMENTO
# ============================================================

function Criar-PastaDocumento {

    param (
        [string]$Codigo
    )

    $PastaDocumento = Obter-PastaDocumento $Codigo

    if (-not (Test-Path $PastaDocumento)) {

        New-Item `
            -ItemType Directory `
            -Path $PastaDocumento `
            -Force | Out-Null
    }

    return $PastaDocumento
}


# ============================================================
# FUNCAO - OBTER ARQUIVOS EXISTENTES
# ============================================================

function Obter-ArquivosExistentes {

    param (
        [string]$PastaDocumento
    )

    if (-not (Test-Path $PastaDocumento)) {
        return @()
    }

    $Arquivos = Get-ChildItem `
        -Path $PastaDocumento `
        -File `
        -ErrorAction SilentlyContinue

    return @($Arquivos)
}


# ============================================================
# FUNCAO - MOSTRAR ARQUIVOS EXISTENTES
# ============================================================

function Mostrar-ArquivosExistentes {

    param (
        [string]$Codigo,
        [string]$PastaDocumento,
        [array]$Arquivos
    )

    $janela = New-Object System.Windows.Forms.Form

    $janela.Text = "Documento ja salvo"

    $janela.Size = New-Object System.Drawing.Size(
        600,
        430
    )

    $janela.StartPosition = "CenterScreen"

    $janela.FormBorderStyle = "FixedSingle"

    $janela.MaximizeBox = $false


    $titulo = New-Object System.Windows.Forms.Label

    $titulo.Text = "Documento ja encontrado!"

    $titulo.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        16,
        [System.Drawing.FontStyle]::Bold
    )

    $titulo.AutoSize = $true

    $titulo.Location = New-Object System.Drawing.Point(
        25,
        20
    )

    $janela.Controls.Add($titulo)


    $info = New-Object System.Windows.Forms.Label

    $info.Text = "O codigo '$Codigo' ja possui arquivos salvos.`nEscolha um arquivo para abrir ou pesquise novamente."

    $info.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $info.AutoSize = $true

    $info.Location = New-Object System.Drawing.Point(
        25,
        65
    )

    $janela.Controls.Add($info)


    $labelFiltroTipo = New-Object System.Windows.Forms.Label

    $labelFiltroTipo.Text = "Filtrar tipo:"

    $labelFiltroTipo.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )

    $labelFiltroTipo.AutoSize = $true

    $labelFiltroTipo.Location = New-Object System.Drawing.Point(
        25,
        112
    )

    $janela.Controls.Add($labelFiltroTipo)


    $comboFiltroTipo = New-Object System.Windows.Forms.ComboBox

    $comboFiltroTipo.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

    $comboFiltroTipo.Size = New-Object System.Drawing.Size(
        180,
        28
    )

    $comboFiltroTipo.Location = New-Object System.Drawing.Point(
        105,
        108
    )

    $comboFiltroTipo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    foreach ($Opcao in @(
        "Todos os tipos",
        "PDF",
        "Excel",
        "Word"
    )) {

        [void]$comboFiltroTipo.Items.Add($Opcao)
    }

    $comboFiltroTipo.SelectedIndex = 0

    $janela.Controls.Add($comboFiltroTipo)


    $lista = New-Object System.Windows.Forms.ListBox

    $lista.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $lista.Size = New-Object System.Drawing.Size(
        520,
        150
    )

    $lista.Location = New-Object System.Drawing.Point(
        25,
        145
    )

    $lista.HorizontalScrollbar = $true

    $janela.Controls.Add($lista)


    $EstadoArquivos = @{
        Visiveis = @()
    }


    $AtualizarArquivos = {

        $Filtro = $comboFiltroTipo.SelectedItem.ToString()

        $EstadoArquivos.Visiveis = @(
            $Arquivos | Where-Object {

                $Ext = $_.Extension.ToLowerInvariant()

                $Filtro -eq "Todos os tipos" -or
                ($Filtro -eq "PDF" -and $Ext -eq ".pdf") -or
                ($Filtro -eq "Excel" -and $Ext -in @(
                    ".xlsx",
                    ".xlsm",
                    ".xls"
                )) -or
                ($Filtro -eq "Word" -and $Ext -in @(
                    ".docx",
                    ".doc"
                ))
            }
        )

        $lista.Items.Clear()

        foreach ($ArquivoVisivel in $EstadoArquivos.Visiveis) {

            [void]$lista.Items.Add($ArquivoVisivel.Name)
        }

        if ($lista.Items.Count -gt 0) {
            $lista.SelectedIndex = 0
        }
    }


    $comboFiltroTipo.Add_SelectedIndexChanged(
        $AtualizarArquivos
    )


    $janela.KeyPreview = $true

    $janela.Add_KeyDown({

        if (
            $_.Control -and
            $_.KeyCode -eq [System.Windows.Forms.Keys]::F
        ) {

            $_.SuppressKeyPress = $true
            $_.Handled = $true

            $comboFiltroTipo.Focus()
        }
    })


    & $AtualizarArquivos


    $btnAbrir = New-Object System.Windows.Forms.Button

    $btnAbrir.Text = "Abrir arquivo"

    $btnAbrir.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10,
        [System.Drawing.FontStyle]::Bold
    )

    $btnAbrir.Size = New-Object System.Drawing.Size(
        180,
        45
    )

    $btnAbrir.Location = New-Object System.Drawing.Point(
        90,
        325
    )

    $janela.Controls.Add($btnAbrir)


    $btnPesquisarNovamente = New-Object System.Windows.Forms.Button

    $btnPesquisarNovamente.Text = "Pesquisar novamente"

    $btnPesquisarNovamente.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $btnPesquisarNovamente.Size = New-Object System.Drawing.Size(
        180,
        45
    )

    $btnPesquisarNovamente.Location = New-Object System.Drawing.Point(
        300,
        325
    )

    $janela.Controls.Add($btnPesquisarNovamente)


    $btnAbrir.Add_Click({

        if ($lista.SelectedIndex -lt 0) {

            [System.Windows.Forms.MessageBox]::Show(
                "Selecione um arquivo primeiro.",
                "Atencao"
            )

            return
        }

        $NomeArquivo = $lista.SelectedItem.ToString()

        $ArquivoSelecionado = Join-Path `
            $PastaDocumento `
            $NomeArquivo

        if (Test-Path $ArquivoSelecionado) {

            Start-Process `
                -FilePath $ArquivoSelecionado

            $janela.Close()
        }

        else {

            [System.Windows.Forms.MessageBox]::Show(
                "O arquivo nao foi encontrado.",
                "Erro"
            )
        }
    })


    $btnPesquisarNovamente.Add_Click({

        $janela.Tag = "PESQUISAR"

        $janela.Close()
    })


    [void]$janela.ShowDialog()

    return $janela.Tag
}


# ============================================================
# FUNCAO - MOSTRAR MULTIPLOS RESULTADOS
# ============================================================

function Mostrar-MultiplosResultados {

    param (
        [array]$Resultados,
        [string]$Pesquisa
    )

    $janela = New-Object System.Windows.Forms.Form

    $janela.Text = "Selecione o documento"

    $janela.Size = New-Object System.Drawing.Size(
        850,
        520
    )

    $janela.StartPosition = "CenterScreen"

    $janela.FormBorderStyle = "FixedSingle"

    $janela.MaximizeBox = $false


    $titulo = New-Object System.Windows.Forms.Label

    $titulo.Text = "Mais de um documento encontrado"

    $titulo.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        16,
        [System.Drawing.FontStyle]::Bold
    )

    $titulo.AutoSize = $true

    $titulo.Location = New-Object System.Drawing.Point(
        25,
        20
    )

    $janela.Controls.Add($titulo)


    $info = New-Object System.Windows.Forms.Label

    $info.Text = "Pesquisa: '$Pesquisa'`nSelecione exatamente o documento que deseja baixar."

    $info.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $info.AutoSize = $true

    $info.Location = New-Object System.Drawing.Point(
        25,
        65
    )

    $janela.Controls.Add($info)


    # ========================================================
    # FILTRO DOS RESULTADOS
    # ========================================================

    $txtFiltro = New-Object System.Windows.Forms.TextBox

    $txtFiltro.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $txtFiltro.Size = New-Object System.Drawing.Size(
        780,
        30
    )

    $txtFiltro.Location = New-Object System.Drawing.Point(
        25,
        112
    )

    $txtFiltro.Text = ""

    $janela.Controls.Add($txtFiltro)


    $contador = New-Object System.Windows.Forms.Label

    $contador.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )

    $contador.AutoSize = $true

    $contador.Location = New-Object System.Drawing.Point(
        25,
        148
    )

    $janela.Controls.Add($contador)


    $lista = New-Object System.Windows.Forms.ListBox

    $lista.Font = New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

    $lista.Size = New-Object System.Drawing.Size(
        780,
        260
    )

    $lista.Location = New-Object System.Drawing.Point(
        25,
        170
    )

    $lista.HorizontalScrollbar = $true

    $lista.IntegralHeight = $false

    $janela.Controls.Add($lista)


    $Estado = @{
        ResultadosVisiveis = @()
    }


    $AtualizarLista = {

        $Termo = Normalizar-Texto $txtFiltro.Text

        $Estado.ResultadosVisiveis = @(
            $Resultados | Where-Object {

                $TextoBusca = Normalizar-Texto "$($_.Title) $($_.Language)"

                [string]::IsNullOrWhiteSpace($Termo) -or
                $TextoBusca.Contains($Termo)
            }
        )


        $lista.BeginUpdate()

        try {

            $lista.Items.Clear()

            foreach ($ResultadoAtual in $Estado.ResultadosVisiveis) {

                [void]$lista.Items.Add(
                    "$($ResultadoAtual.Title)    |    $($ResultadoAtual.Language)"
                )
            }

            $contador.Text =
                "$($Estado.ResultadosVisiveis.Count) resultado(s) exibido(s) de $($Resultados.Count)"

            if ($lista.Items.Count -gt 0) {
                $lista.SelectedIndex = 0
            }
        }

        finally {
            $lista.EndUpdate()
        }
    }


    $txtFiltro.Add_TextChanged(
        $AtualizarLista
    )


    $janela.KeyPreview = $true

    $janela.Add_KeyDown({

        if (
            $_.Control -and
            $_.KeyCode -eq [System.Windows.Forms.Keys]::F
        ) {

            $_.SuppressKeyPress = $true
            $_.Handled = $true

            $txtFiltro.Focus()
            $txtFiltro.SelectAll()
        }
    })


    & $AtualizarLista


    $btnSelecionar =
        New-Object System.Windows.Forms.Button

    $btnSelecionar.Text =
        "Baixar documento selecionado"

    $btnSelecionar.Font =
        New-Object System.Drawing.Font(
            "Segoe UI",
            10,
            [System.Drawing.FontStyle]::Bold
        )

    $btnSelecionar.Size =
        New-Object System.Drawing.Size(
            250,
            50
        )

    $btnSelecionar.Location =
        New-Object System.Drawing.Point(
            290,
            450
        )

    $janela.Controls.Add($btnSelecionar)


    $btnCancelar =
        New-Object System.Windows.Forms.Button

    $btnCancelar.Text =
        "Cancelar"

    $btnCancelar.Font =
        New-Object System.Drawing.Font(
            "Segoe UI",
            10
        )

    $btnCancelar.Size =
        New-Object System.Drawing.Size(
            120,
            50
        )

    $btnCancelar.Location =
        New-Object System.Drawing.Point(
            560,
            450
        )

    $janela.Controls.Add($btnCancelar)


    $btnSelecionar.Add_Click({

        if ($lista.SelectedIndex -lt 0) {

            [System.Windows.Forms.MessageBox]::Show(
                "Selecione um documento primeiro.",
                "Atencao"
            )

            return
        }

        $janela.Tag =
            $Estado.ResultadosVisiveis[
                $lista.SelectedIndex
            ]

        $janela.Close()
    })


    $lista.Add_DoubleClick({

        if ($lista.SelectedIndex -ge 0) {

            $janela.Tag =
                $Estado.ResultadosVisiveis[
                    $lista.SelectedIndex
                ]

            $janela.Close()
        }
    })


    $btnCancelar.Add_Click({

        $janela.Tag = $null

        $janela.Close()
    })


    [void]$janela.ShowDialog()

    return $janela.Tag
}


# ============================================================
# FUNCAO - AGUARDAR POLICYTECH
# ============================================================

function Aguardar-PolicyTech {

    param (
        [int]$Segundos
    )

    for ($i = $Segundos; $i -gt 0; $i--) {

        $status.Text = "Aguardando PolicyTech... $i segundos"

        [System.Windows.Forms.Application]::DoEvents()

        Start-Sleep -Seconds 1
    }
}


# ============================================================
# FUNCAO - FOCAR EDGE
# ============================================================

function Focar-Edge {

    $wshell = New-Object -ComObject WScript.Shell

    Start-Sleep -Milliseconds 1000

    for ($Tentativa = 1; $Tentativa -le 6; $Tentativa++) {

        $ProcessosEdge = Get-Process `
            -Name "msedge" `
            -ErrorAction SilentlyContinue

        if ($null -ne $ProcessosEdge) {

            foreach ($Processo in $ProcessosEdge) {

                try {

                    if (-not [string]::IsNullOrWhiteSpace(
                        $Processo.MainWindowTitle
                    )) {

                        $Resultado = $wshell.AppActivate(
                            $Processo.Id
                        )

                        if ($Resultado) {

                            Start-Sleep -Milliseconds 500

                            return $wshell
                        }
                    }
                }
                catch {
                }
            }
        }

        Start-Sleep -Milliseconds 500
    }

    try {

        $Resultado = $wshell.AppActivate(
            "Microsoft Edge"
        )

        if ($Resultado) {

            Start-Sleep -Milliseconds 500

            return $wshell
        }
    }
    catch {
    }

    throw "Nao foi possivel localizar o Microsoft Edge."
}


# ============================================================
# FUNCAO - FECHAR ABA DO POLICYTECH
# ============================================================

function Fechar-AbaPolicyTech {

    try {

        $status.Text = "Fechando aba do PolicyTech..."

        [System.Windows.Forms.Application]::DoEvents()

        # MESMA LOGICA ORIGINAL DO SCRIPT
        $wshell = Focar-Edge

        Start-Sleep -Milliseconds 300

        # Fecha SOMENTE a aba atualmente ativa
        $wshell.SendKeys("^w")

        Start-Sleep -Milliseconds 700
    }

    catch {

        # Fechar a aba nunca deve interromper o download.
    }
}


# ============================================================
# FUNCAO - CLICAR
# ============================================================

function Clicar-Coordenada {

    param (
        [int]$X,
        [int]$Y
    )

    [MouseControl]::Click(
        $X,
        $Y
    )

    Start-Sleep -Milliseconds $TempoEntreCliques
}


# ============================================================
# FUNCAO - SELECIONAR SA
# ============================================================

function Selecionar-SiteSA {

    $status.Text = "Abrindo selecao de sites..."

    [System.Windows.Forms.Application]::DoEvents()

    Clicar-Coordenada `
        -X $X_AbrirSites `
        -Y $Y_AbrirSites


    $status.Text = "Selecionando SA - WFSI..."

    [System.Windows.Forms.Application]::DoEvents()

    Clicar-Coordenada `
        -X $X_SA `
        -Y $Y_SA


    $status.Text = "Confirmando SA - WFSI..."

    [System.Windows.Forms.Application]::DoEvents()

    Clicar-Coordenada `
        -X $X_OK `
        -Y $Y_OK


    Start-Sleep -Milliseconds 1000
}


# ============================================================
# FUNCAO - CLICAR FIND
# ============================================================

function Clicar-NoFind {

    $status.Text = "Clicando no campo Find..."

    [System.Windows.Forms.Application]::DoEvents()

    Clicar-Coordenada `
        -X $X_Find `
        -Y $Y_Find
}


# ============================================================
# FUNCAO - ABRIR POLICYTECH
# ============================================================

function Abrir-PolicyTech {

    # VOLTOU EXATAMENTE PARA A LOGICA ORIGINAL

    Start-Process `
        -FilePath "msedge.exe" `
        -ArgumentList $PolicyTechUrl

    Aguardar-PolicyTech `
        -Segundos $TempoEsperaPolicyTech

    Focar-Edge
}


# ============================================================
# FUNCAO - PREPARAR POLICYTECH
# ============================================================

function Preparar-PolicyTech {

    Selecionar-SiteSA

    Clicar-NoFind
}


# ============================================================
# FUNCAO - LOCALIZAR NOVO DOWNLOAD
# ============================================================

function Localizar-NovoDownload {

    param (
        [array]$ArquivosAntes
    )

    $status.Text = "Localizando novo arquivo em Downloads..."

    [System.Windows.Forms.Application]::DoEvents()


    for ($Tentativa = 1; $Tentativa -le 20; $Tentativa++) {

        $ArquivosDepois = @(
            Get-ChildItem `
                -Path $PastaDownloads `
                -File `
                -ErrorAction SilentlyContinue
        )


        $Novos = @(
            $ArquivosDepois | Where-Object {

                $CaminhoAtual = $_.FullName

                -not (
                    $ArquivosAntes.FullName -contains $CaminhoAtual
                )
            }
        )


        $Novos = @(
            $Novos | Where-Object {

                $_.Extension -in @(
                    ".xlsx",
                    ".xlsm",
                    ".xls"
                )
            }
        )


        if ($Novos.Count -gt 0) {

            $ArquivoNovo =
                $Novos |
                Sort-Object LastWriteTime -Descending |
                Select-Object -First 1


            $TamanhoInicial = $ArquivoNovo.Length

            Start-Sleep -Seconds 1


            if (Test-Path $ArquivoNovo.FullName) {

                $ArquivoAtualizado =
                    Get-Item `
                        -Path $ArquivoNovo.FullName `
                        -ErrorAction SilentlyContinue


                if ($null -ne $ArquivoAtualizado) {

                    $TamanhoFinal = $ArquivoAtualizado.Length


                    if (
                        $TamanhoInicial -eq $TamanhoFinal -and
                        $TamanhoFinal -gt 0
                    ) {

                        return $ArquivoAtualizado
                    }
                }
            }
        }


        Start-Sleep -Seconds 1
    }


    return $null
}


# ============================================================
# FUNCAO - ATUALIZAR BASE
# ============================================================

function Atualizar-BasePolicyTech {

    $status.Text = "Preparando atualizacao da base..."

    [System.Windows.Forms.Application]::DoEvents()


    if (-not (Test-Path $PastaPrincipal)) {

        New-Item `
            -ItemType Directory `
            -Path $PastaPrincipal `
            -Force | Out-Null
    }


    $ArquivosAntes = @()

    if (Test-Path $PastaDownloads) {

        $ArquivosAntes = @(
            Get-ChildItem `
                -Path $PastaDownloads `
                -File `
                -ErrorAction SilentlyContinue
        )
    }


    $status.Text = "Abrindo PolicyTech..."

    [System.Windows.Forms.Application]::DoEvents()

    Abrir-PolicyTech


    $status.Text = "Selecionando SA - WFSI..."

    [System.Windows.Forms.Application]::DoEvents()

    Preparar-PolicyTech


    $status.Text = "Executando pesquisa da base..."

    [System.Windows.Forms.Application]::DoEvents()

    [System.Windows.Forms.SendKeys]::SendWait(
        "{ENTER}"
    )


    $status.Text = "Aguardando atualizacao da base..."

    [System.Windows.Forms.Application]::DoEvents()

    Start-Sleep `
        -Milliseconds $TempoEsperaAtualizacaoBase


    $status.Text = "Baixando nova base..."

    [System.Windows.Forms.Application]::DoEvents()

    Clicar-Coordenada `
        -X $X_Base1 `
        -Y $Y_Base1


    Clicar-Coordenada `
        -X $X_Base2 `
        -Y $Y_Base2


    $ArquivoNovo =
        Localizar-NovoDownload `
            -ArquivosAntes $ArquivosAntes


    if ($null -eq $ArquivoNovo) {

        throw "A nova base nao foi encontrada na pasta Downloads."
    }


    $DestinoBase =
        Join-Path `
            $PastaPrincipal `
            "BD - PolicyTech.xlsx"


    $DestinoTemporario =
        Join-Path `
            $PastaPrincipal `
            "BD - PolicyTech.__novo.xlsx"


    $status.Text = "Substituindo base antiga..."

    [System.Windows.Forms.Application]::DoEvents()


    $status.Text = "Preparando substituicao da base..."

    [System.Windows.Forms.Application]::DoEvents()


    try {

        if (Test-Path $DestinoTemporario) {

            Remove-Item `
                -Path $DestinoTemporario `
                -Force `
                -ErrorAction Stop
        }

        Move-Item `
            -Path $ArquivoNovo.FullName `
            -Destination $DestinoTemporario `
            -Force `
            -ErrorAction Stop
    }

    catch {

        throw "Nao foi possivel preparar a nova base baixada.`n`nVerifique se o arquivo foi concluido em Downloads.`n`nErro: $($_.Exception.Message)"
    }


    try {

        if (Test-Path $DestinoBase) {

            Remove-Item `
                -Path $DestinoBase `
                -Force `
                -Confirm:$false `
                -ErrorAction Stop
        }


        Move-Item `
            -Path $DestinoTemporario `
            -Destination $DestinoBase `
            -Force `
            -Confirm:$false `
            -ErrorAction Stop
    }

    catch {

        if (Test-Path $DestinoTemporario) {

            $CopiaSegura =
                Join-Path `
                    $PastaDownloads `
                    "BD - PolicyTech.__novo.xlsx"

            try {

                Move-Item `
                    -Path $DestinoTemporario `
                    -Destination $CopiaSegura `
                    -Force `
                    -ErrorAction SilentlyContinue
            }

            catch {
            }
        }


        throw "Nao foi possivel substituir o BD antigo.`n`nFeche o arquivo BD - PolicyTech.xlsx no Excel e tente novamente.`n`nErro: $($_.Exception.Message)"
    }


    if (-not (Test-Path $DestinoBase)) {

        throw "A base foi movida, mas nao foi encontrada no destino final."
    }


    # Fecha a aba normalmente, como no fluxo original.
    Fechar-AbaPolicyTech


    $status.Text = "Base atualizada com sucesso!"

    [System.Windows.Forms.Application]::DoEvents()


    [System.Windows.Forms.MessageBox]::Show(
        "Base atualizada com sucesso!`n`nA nova base foi baixada e salva em:`n`n$DestinoBase",
        "Base atualizada",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )


    # NAO FECHA O DOWNLOADER
    try {

        $form.Show()
        $form.WindowState = "Normal"
        $form.Activate()
        $form.BringToFront()

    }
    catch {
    }


    $status.Text =
        "Base atualizada. Pronto para nova pesquisa."

    [System.Windows.Forms.Application]::DoEvents()
}


# ============================================================
# FUNCAO - VERIFICAR BASE
# ============================================================

function Obter-BasePolicyTech {

    if (-not (Test-Path $ArquivoBase)) {

        throw "A base BD - PolicyTech.xlsx nao foi encontrada.`n`nMarque a opcao de atualizar a base primeiro."
    }

    return $ArquivoBase
}


# ============================================================
# FUNCAO - OBTER LINK DA CELULA
# ============================================================

function Obter-LinkCelula {

    param (
        $Celula
    )

    try {

        if ($Celula.Hyperlinks.Count -gt 0) {

            $Hyperlink =
                $Celula.Hyperlinks.Item(1)

            $Address =
                $Hyperlink.Address

            $SubAddress =
                $Hyperlink.SubAddress


            if (
                -not [string]::IsNullOrWhiteSpace($Address) -and
                -not [string]::IsNullOrWhiteSpace($SubAddress)
            ) {

                return "$Address#$SubAddress"
            }


            if (
                -not [string]::IsNullOrWhiteSpace($Address)
            ) {

                return $Address
            }


            if (
                -not [string]::IsNullOrWhiteSpace($SubAddress)
            ) {

                return $SubAddress
            }
        }
    }

    catch {
    }


    return $null
}


# ============================================================
# FUNCAO - VERIFICAR LANGUAGE PORTUGUES
# ============================================================

function Testar-LanguagePortugues {

    param (
        [string]$Language
    )

    if ([string]::IsNullOrWhiteSpace($Language)) {
        return $false
    }

    $Idioma = Normalizar-Texto $Language


    if (
        $Idioma.Contains("portugues") -or
        $Idioma.Contains("portuguese")
    ) {

        return $true
    }

    return $false
}


# ============================================================
# FUNCAO - PROCURAR DOCUMENTOS NA BASE
# ============================================================

function Procurar-DocumentoNaBase {

    param (
        [string]$Codigo
    )


    $status.Text =
        "Abrindo BD - PolicyTech..."

    [System.Windows.Forms.Application]::DoEvents()


    $CaminhoBase =
        Obter-BasePolicyTech


    $Excel = $null
    $Workbook = $null
    $Worksheet = $null


    try {

        $Excel =
            New-Object -ComObject Excel.Application

        $Excel.Visible = $false

        $Excel.DisplayAlerts = $false


        $Workbook =
            $Excel.Workbooks.Open(
                $CaminhoBase,
                $false,
                $true
            )


        $Worksheet =
            $Workbook.Worksheets.Item(1)

        $UsedRange =
            $Worksheet.UsedRange

        $NumeroColunas =
            $UsedRange.Columns.Count

        $ColunaTitle = $null

        $ColunaLanguage = $null


        for (
            $Col = 1;
            $Col -le $NumeroColunas;
            $Col++
        ) {

            $NomeCabecalho =
                $Worksheet.Cells.Item(
                    1,
                    $Col
                ).Text.ToString().Trim()


            $CabecalhoNormalizado =
                Normalizar-Texto $NomeCabecalho


            if ($CabecalhoNormalizado -eq "title") {
                $ColunaTitle = $Col
            }


            if ($CabecalhoNormalizado -eq "language") {
                $ColunaLanguage = $Col
            }
        }


        if ($null -eq $ColunaTitle) {
            throw "A coluna Title nao foi encontrada na base."
        }


        if ($null -eq $ColunaLanguage) {
            throw "A coluna Language nao foi encontrada na base."
        }


        $NumeroLinhas =
            $UsedRange.Rows.Count

        $Resultados = @()


        $status.Text =
            "Pesquisando '$Codigo' na coluna Title..."

        [System.Windows.Forms.Application]::DoEvents()


        for (
            $Linha = 2;
            $Linha -le $NumeroLinhas;
            $Linha++
        ) {

            $ValorTitle =
                $Worksheet.Cells.Item(
                    $Linha,
                    $ColunaTitle
                ).Text.ToString().Trim()


            if (
                [string]::IsNullOrWhiteSpace(
                    $ValorTitle
                )
            ) {
                continue
            }


            $Corresponde =
                Testar-CorrespondenciaTitle `
                    -Title $ValorTitle `
                    -Pesquisa $Codigo


            if (-not $Corresponde) {
                continue
            }


            $ValorLanguage =
                $Worksheet.Cells.Item(
                    $Linha,
                    $ColunaLanguage
                ).Text.ToString().Trim()


            if (
                -not (
                    Testar-LanguagePortugues `
                        $ValorLanguage
                )
            ) {
                continue
            }


            $CelulaTitle =
                $Worksheet.Cells.Item(
                    $Linha,
                    $ColunaTitle
                )


            $Link =
                Obter-LinkCelula `
                    -Celula $CelulaTitle


            if (
                [string]::IsNullOrWhiteSpace($Link)
            ) {

                $TextoCelula =
                    $CelulaTitle.Text.ToString().Trim()


                if (
                    $TextoCelula.StartsWith("http://") -or
                    $TextoCelula.StartsWith("https://")
                ) {

                    $Link = $TextoCelula
                }
            }


            if (
                -not [string]::IsNullOrWhiteSpace($Link)
            ) {

                $Resultados += [PSCustomObject]@{

                    Linha    = $Linha

                    Codigo   = $Codigo

                    Title    = $ValorTitle

                    Language = $ValorLanguage

                    Link     = $Link
                }
            }
        }


        $Workbook.Close($false)

        $Excel.Quit()


        if ($null -ne $Worksheet) {

            [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                $Worksheet
            ) | Out-Null
        }


        if ($null -ne $Workbook) {

            [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                $Workbook
            ) | Out-Null
        }


        if ($null -ne $Excel) {

            [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                $Excel
            ) | Out-Null
        }


        [GC]::Collect()

        [GC]::WaitForPendingFinalizers()


        return @($Resultados)
    }


    catch {

        try {

            if ($null -ne $Workbook) {
                $Workbook.Close($false)
            }

        }
        catch {
        }


        try {

            if ($null -ne $Excel) {
                $Excel.Quit()
            }

        }
        catch {
        }


        throw $_
    }
}


# ============================================================
# FUNCAO - ABRIR LINK
# ============================================================

function Abrir-LinkDocumento {

    param (
        [string]$Link
    )


    $status.Text =
        "Abrindo documento pelo link..."

    [System.Windows.Forms.Application]::DoEvents()


    # LOGICA ORIGINAL
    Start-Process `
        -FilePath "msedge.exe" `
        -ArgumentList $Link


    Start-Sleep -Seconds $TempoEsperaDocumento


    Focar-Edge
}


# ============================================================
# FUNCAO - LOCALIZAR PDF EM DOWNLOADS
# ============================================================

function Localizar-PDFDownload {

    param (
        [array]$ArquivosAntes
    )


    $status.Text =
        "Procurando PDF em Downloads..."

    [System.Windows.Forms.Application]::DoEvents()


    for ($Tentativa = 1; $Tentativa -le 30; $Tentativa++) {

        $ArquivosDepois = @(
            Get-ChildItem `
                -Path $PastaDownloads `
                -File `
                -ErrorAction SilentlyContinue
        )


        # ====================================================
        # PROCURAR PDF NOVO
        # ====================================================

        $Novos = @(
            $ArquivosDepois | Where-Object {

                $_.Extension -ieq ".pdf" -and

                -not (
                    $ArquivosAntes.FullName -contains
                    $_.FullName
                )
            }
        )


        if ($Novos.Count -gt 0) {

            $Arquivo =
                $Novos |
                Sort-Object LastWriteTime -Descending |
                Select-Object -First 1


            if ($null -ne $Arquivo) {

                Start-Sleep -Seconds 1


                if (Test-Path $Arquivo.FullName) {

                    $ArquivoAtualizado =
                        Get-Item `
                            -Path $Arquivo.FullName `
                            -ErrorAction SilentlyContinue


                    if ($null -ne $ArquivoAtualizado) {

                        if ($ArquivoAtualizado.Length -gt 0) {

                            $Tamanho1 =
                                $ArquivoAtualizado.Length

                            Start-Sleep -Seconds 1


                            $ArquivoFinal =
                                Get-Item `
                                    -Path $ArquivoAtualizado.FullName `
                                    -ErrorAction SilentlyContinue


                            if ($null -ne $ArquivoFinal) {

                                if (
                                    $ArquivoFinal.Length -eq $Tamanho1 -and
                                    $ArquivoFinal.Length -gt 0
                                ) {

                                    return $ArquivoFinal
                                }
                            }
                        }
                    }
                }
            }
        }


        # ====================================================
        # PROCURAR PDF RECENTE
        # ====================================================

        $Recentes = @(
            $ArquivosDepois |
            Where-Object {
                $_.Extension -ieq ".pdf"
            } |
            Sort-Object LastWriteTime -Descending
        )


        if ($Recentes.Count -gt 0) {

            $Candidato =
                $Recentes[0]


            $IdadeSegundos = (
                (Get-Date) -
                $Candidato.LastWriteTime
            ).TotalSeconds


            if (
                $IdadeSegundos -lt 30 -and
                $Candidato.Length -gt 0
            ) {

                $Tamanho1 =
                    $Candidato.Length

                Start-Sleep -Seconds 1


                $CandidatoAtualizado =
                    Get-Item `
                        -Path $Candidato.FullName `
                        -ErrorAction SilentlyContinue


                if ($null -ne $CandidatoAtualizado) {

                    if (
                        $CandidatoAtualizado.Length -eq $Tamanho1 -and
                        $CandidatoAtualizado.Length -gt 0
                    ) {

                        return $CandidatoAtualizado
                    }
                }
            }
        }


        $status.Text =
            "Aguardando PDF... tentativa $Tentativa/30"

        [System.Windows.Forms.Application]::DoEvents()

        Start-Sleep -Seconds 1
    }


    return $null
}


# ============================================================
# FUNCAO - SALVAR DOCUMENTO COMO PDF
# ============================================================

function Salvar-DocumentoComoPDF {

    param (
        [string]$Codigo
    )


    $NomeLimpo =
        Limpar-Nome $Codigo

    $NomeFinal =
        "$NomeLimpo.pdf"


    $PastaDocumento =
        Criar-PastaDocumento `
            -Codigo $Codigo


    $CaminhoFinal =
        Join-Path `
            $PastaDocumento `
            $NomeFinal


    # ========================================================
    # REGISTRAR DOWNLOADS ANTES
    # ========================================================

    $ArquivosAntes = @(
        Get-ChildItem `
            -Path $PastaDownloads `
            -File `
            -ErrorAction SilentlyContinue
    )


    # ========================================================
    # GARANTIR EDGE EM PRIMEIRO PLANO
    # ========================================================

    $status.Text =
        "Preparando salvamento do PDF..."

    [System.Windows.Forms.Application]::DoEvents()

    Focar-Edge


    # ========================================================
    # 1 - ABRIR MENU PDF
    # ========================================================

    $status.Text =
        "Abrindo opcoes do PDF..."

    [System.Windows.Forms.Application]::DoEvents()


    Clicar-Coordenada `
        -X $X_PDF_Menu `
        -Y $Y_PDF_Menu


    # ========================================================
    # 2 - SELECIONAR PDF
    # ========================================================

    $status.Text =
        "Selecionando PDF..."

    [System.Windows.Forms.Application]::DoEvents()


    Clicar-Coordenada `
        -X $X_PDF `
        -Y $Y_PDF


    # ========================================================
    # 3 - ESPERAR JANELA SALVAR COMO
    # ========================================================

    $status.Text =
        "Aguardando janela Salvar como... 2 segundos"

    [System.Windows.Forms.Application]::DoEvents()


    Start-Sleep `
        -Seconds $TempoEsperaSalvarComo


    # ========================================================
    # 4 - CLICAR NA AREA DO NOME
    #
    # NAO DIGITAR.
    # NAO USAR CTRL+A.
    # NAO ALTERAR O NOME.
    # ========================================================

    $status.Text =
        "Mantendo nome original do documento..."

    [System.Windows.Forms.Application]::DoEvents()


    Clicar-Coordenada `
        -X $X_CampoNome `
        -Y $Y_CampoNome


    Start-Sleep -Milliseconds 500


    # ========================================================
    # 5 - CLICAR EM SALVAR
    # ========================================================

    $status.Text =
        "Clicando em SALVAR..."

    [System.Windows.Forms.Application]::DoEvents()


    Clicar-Coordenada `
        -X $X_Salvar `
        -Y $Y_Salvar


    # ========================================================
    # 6 - ESPERAR DOWNLOAD
    # ========================================================

    $status.Text =
        "Salvando PDF em Downloads..."

    [System.Windows.Forms.Application]::DoEvents()


    Start-Sleep `
        -Seconds $TempoDepoisSalvar


    # ========================================================
    # LOCALIZAR PDF
    # ========================================================

    $ArquivoDownload =
        Localizar-PDFDownload `
            -ArquivosAntes $ArquivosAntes


    if ($null -eq $ArquivoDownload) {

        throw "O PDF nao foi encontrado em Downloads depois de clicar em Salvar."
    }


    # ========================================================
    # NOME ORIGINAL
    # ========================================================

    $NomeOriginal =
        $ArquivoDownload.Name


    $status.Text =
        "PDF encontrado: $NomeOriginal"

    [System.Windows.Forms.Application]::DoEvents()


    Start-Sleep -Milliseconds 500


    # ========================================================
    # CAMINHO RENOMEADO EM DOWNLOADS
    # ========================================================

    $CaminhoRenomeado =
        Join-Path `
            $PastaDownloads `
            $NomeFinal


    # ========================================================
    # RENOMEAR PDF EM DOWNLOADS
    # ========================================================

    if (
        $ArquivoDownload.FullName -ne
        $CaminhoRenomeado
    ) {

        if (Test-Path $CaminhoRenomeado) {

            try {

                Remove-Item `
                    -Path $CaminhoRenomeado `
                    -Force `
                    -ErrorAction Stop
            }

            catch {

                throw "Ja existe um PDF com o nome '$NomeFinal' em Downloads e nao foi possivel substitui-lo."
            }
        }


        $status.Text =
            "Renomeando PDF em Downloads..."

        [System.Windows.Forms.Application]::DoEvents()


        try {

            Rename-Item `
                -Path $ArquivoDownload.FullName `
                -NewName $NomeFinal `
                -Force `
                -ErrorAction Stop
        }

        catch {

            throw "O PDF foi salvo em Downloads, mas nao foi possivel renomea-lo.`n`nNome original:`n$NomeOriginal`n`nErro:`n$($_.Exception.Message)"
        }
    }


    # ========================================================
    # VERIFICAR RENOMEADO
    # ========================================================

    if (-not (Test-Path $CaminhoRenomeado)) {

        throw "O PDF foi salvo, mas nao foi encontrado com o novo nome em Downloads."
    }


    # ========================================================
    # MOVER PARA PASTA FINAL
    # ========================================================

    $status.Text =
        "Guardando PDF na pasta do codigo..."

    [System.Windows.Forms.Application]::DoEvents()


    if (Test-Path $CaminhoFinal) {

        try {

            Remove-Item `
                -Path $CaminhoFinal `
                -Force `
                -ErrorAction Stop
        }

        catch {

            throw "Nao foi possivel substituir o PDF existente na pasta final."
        }
    }


    try {

        Move-Item `
            -Path $CaminhoRenomeado `
            -Destination $CaminhoFinal `
            -Force `
            -ErrorAction Stop
    }

    catch {

        throw "O PDF foi renomeado em Downloads, mas nao foi possivel guarda-lo na pasta final.`n`n$PastaDocumento`n`nErro:`n$($_.Exception.Message)"
    }


    # ========================================================
    # VERIFICAR DESTINO
    # ========================================================

    if (-not (Test-Path $CaminhoFinal)) {

        throw "O PDF foi movido, mas nao foi encontrado no destino final."
    }


    # ========================================================
    # SUCESSO
    # ========================================================

    $status.Text =
        "PDF salvo com sucesso!"

    [System.Windows.Forms.Application]::DoEvents()


    return $CaminhoFinal
}


# ============================================================
# FUNCAO - TRAZER APLICATIVO PARA FRENTE
# ============================================================

function TrazerAplicativoParaFrente {

    try {

        $form.Show()

        $form.WindowState = "Normal"

        $form.Activate()

        $form.BringToFront()

        $form.TopMost = $true

        Start-Sleep -Milliseconds 300

        $form.TopMost = $false

        $form.Activate()

        $form.BringToFront()
    }

    catch {
    }
}


# ============================================================
# FUNCAO - PESQUISAR DOCUMENTO
# ============================================================

function Pesquisar-Documento {

    param (
        [string]$Codigo
    )


    $status.Text =
        "Procurando '$Codigo' na base..."

    [System.Windows.Forms.Application]::DoEvents()


    $Documentos =
        Procurar-DocumentoNaBase `
            -Codigo $Codigo


    if ($Documentos.Count -eq 0) {

        $status.Text =
            "Documento nao encontrado."

        TrazerAplicativoParaFrente


        [System.Windows.Forms.MessageBox]::Show(
            "Nenhum documento em portugues foi encontrado para:`n`n$Codigo`n`nA pesquisa foi feita por palavras-chave na coluna Title.",
            "Documento nao encontrado",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )


        TrazerAplicativoParaFrente

        return
    }


    if ($Documentos.Count -gt 1) {

        $status.Text =
            "$($Documentos.Count) documentos encontrados."

        [System.Windows.Forms.Application]::DoEvents()


        $Documento =
            Mostrar-MultiplosResultados `
                -Resultados $Documentos `
                -Pesquisa $Codigo


        if ($null -eq $Documento) {

            $status.Text =
                "Pesquisa cancelada."

            TrazerAplicativoParaFrente

            return
        }
    }

    else {

        $Documento =
            $Documentos[0]

        $status.Text =
            "Um documento encontrado. Abrindo..."

        [System.Windows.Forms.Application]::DoEvents()
    }


    # ========================================================
    # ABRIR DOCUMENTO
    # ========================================================

    $status.Text =
        "Abrindo documento..."

    [System.Windows.Forms.Application]::DoEvents()


    Abrir-LinkDocumento `
        -Link $Documento.Link


    # ========================================================
    # SALVAR PDF
    # ========================================================

    $status.Text =
        "Preparando salvamento do PDF..."

    [System.Windows.Forms.Application]::DoEvents()


    $CaminhoPDF =
        Salvar-DocumentoComoPDF `
            -Codigo $Codigo


    # ========================================================
    # FECHAR ABA DO DOCUMENTO
    # ========================================================

    # IMPORTANTE:
    # O Edge continua usando exatamente a mesma logica original.
    # Apenas fechamos a aba depois que o PDF terminou de salvar.

    Fechar-AbaPolicyTech


    # ========================================================
    # TRAZER APLICATIVO PARA FRENTE
    # ========================================================

    TrazerAplicativoParaFrente


    # ========================================================
    # FINAL
    # ========================================================

    $status.Text =
        "Download concluido com sucesso!"

    [System.Windows.Forms.Application]::DoEvents()


    [System.Windows.Forms.MessageBox]::Show(
        "Documento baixado com sucesso!`n`nTitle:`n$($Documento.Title)`n`nLanguage: $($Documento.Language)`n`nPDF salvo em:`n$CaminhoPDF",
        "Download concluido",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )


    # ========================================================
    # GARANTIR APLICATIVO NA TELA
    # ========================================================

    TrazerAplicativoParaFrente
}


# ============================================================
# JANELA PRINCIPAL
# ============================================================

$form =
    New-Object System.Windows.Forms.Form

$form.Text =
    "PolicyTech Downloader"

$form.Size =
    New-Object System.Drawing.Size(
        600,
        700
    )

$form.StartPosition =
    "CenterScreen"

$form.FormBorderStyle =
    "FixedSingle"

$form.MaximizeBox =
    $false

$form.ShowInTaskbar =
    $true


# ============================================================
# TITULO
# ============================================================

$titulo =
    New-Object System.Windows.Forms.Label

$titulo.Text =
    "PolicyTech Downloader"

$titulo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        18,
        [System.Drawing.FontStyle]::Bold
    )

$titulo.AutoSize =
    $true

$titulo.Location =
    New-Object System.Drawing.Point(
        25,
        20
    )

$form.Controls.Add($titulo)


# ============================================================
# SUBTITULO
# ============================================================

$subtitulo =
    New-Object System.Windows.Forms.Label

$subtitulo.Text =
    "Pesquisar e baixar fichas tecnicas"

$subtitulo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

$subtitulo.AutoSize =
    $true

$subtitulo.Location =
    New-Object System.Drawing.Point(
        28,
        55
    )

$form.Controls.Add($subtitulo)


# ============================================================
# LABEL CODIGO
# ============================================================

$labelCodigo =
    New-Object System.Windows.Forms.Label

$labelCodigo.Text =
    "Codigo ou palavra-chave do documento:"

$labelCodigo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10,
        [System.Drawing.FontStyle]::Bold
    )

$labelCodigo.AutoSize =
    $true

$labelCodigo.Location =
    New-Object System.Drawing.Point(
        25,
        95
    )

$form.Controls.Add($labelCodigo)


# ============================================================
# MODO DE PESQUISA
# ============================================================

$radioUmDocumento =
    New-Object System.Windows.Forms.RadioButton

$radioUmDocumento.Text =
    "1 documento"

$radioUmDocumento.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

$radioUmDocumento.AutoSize =
    $true

$radioUmDocumento.Location =
    New-Object System.Drawing.Point(
        25,
        120
    )

$radioUmDocumento.Checked =
    $true

$form.Controls.Add($radioUmDocumento)


$radioVariosDocumentos =
    New-Object System.Windows.Forms.RadioButton

$radioVariosDocumentos.Text =
    "Varios documentos (um por linha)"

$radioVariosDocumentos.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

$radioVariosDocumentos.AutoSize =
    $true

$radioVariosDocumentos.Location =
    New-Object System.Drawing.Point(
        155,
        120
    )

$form.Controls.Add($radioVariosDocumentos)


# ============================================================
# CAMPO CODIGO
# ============================================================

$txtCodigo =
    New-Object System.Windows.Forms.TextBox

$txtCodigo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

$txtCodigo.Size =
    New-Object System.Drawing.Size(
        520,
        30
    )

$txtCodigo.Location =
    New-Object System.Drawing.Point(
        25,
        155
    )

$form.Controls.Add($txtCodigo)


$txtCodigoLinha =
    New-Object System.Windows.Forms.TextBox

$txtCodigoLinha.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

$txtCodigoLinha.Size =
    New-Object System.Drawing.Size(
        390,
        30
    )

$txtCodigoLinha.Location =
    New-Object System.Drawing.Point(
        25,
        155
    )

$txtCodigoLinha.Visible =
    $false

$form.Controls.Add($txtCodigoLinha)


$btnAdicionarCodigo =
    New-Object System.Windows.Forms.Button

$btnAdicionarCodigo.Text =
    "Adicionar"

$btnAdicionarCodigo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )

$btnAdicionarCodigo.Size =
    New-Object System.Drawing.Size(
        115,
        30
    )

$btnAdicionarCodigo.Location =
    New-Object System.Drawing.Point(
        430,
        155
    )

$btnAdicionarCodigo.Visible =
    $false

$form.Controls.Add($btnAdicionarCodigo)


$listaCodigos =
    New-Object System.Windows.Forms.ListBox

$listaCodigos.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

$listaCodigos.Size =
    New-Object System.Drawing.Size(
        520,
        100
    )

$listaCodigos.Location =
    New-Object System.Drawing.Point(
        25,
        195
    )

$listaCodigos.HorizontalScrollbar =
    $true

$listaCodigos.Visible =
    $false

$form.Controls.Add($listaCodigos)


$btnRemoverCodigo =
    New-Object System.Windows.Forms.Button

$btnRemoverCodigo.Text =
    "Remover selecionado"

$btnRemoverCodigo.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9
    )

$btnRemoverCodigo.Size =
    New-Object System.Drawing.Size(
        150,
        30
    )

$btnRemoverCodigo.Location =
    New-Object System.Drawing.Point(
        25,
        300
    )

$btnRemoverCodigo.Visible =
    $false

$form.Controls.Add($btnRemoverCodigo)


$labelAjuda =
    New-Object System.Windows.Forms.Label

$labelAjuda.Text =
    "Digite um codigo ou palavra-chave."

$labelAjuda.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        8
    )

$labelAjuda.ForeColor =
    [System.Drawing.Color]::Gray

$labelAjuda.AutoSize =
    $true

$labelAjuda.Location =
    New-Object System.Drawing.Point(
        25,
        340
    )

$form.Controls.Add($labelAjuda)


# ============================================================
# CHECKBOX ATUALIZAR BASE
# ============================================================

$chkAtualizarBase =
    New-Object System.Windows.Forms.CheckBox

$chkAtualizarBase.Text =
    "Desejo atualizar a base do PolicyTech"

$chkAtualizarBase.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10,
        [System.Drawing.FontStyle]::Bold
    )

$chkAtualizarBase.AutoSize =
    $true

$chkAtualizarBase.Location =
    New-Object System.Drawing.Point(
        25,
        375
    )

$form.Controls.Add($chkAtualizarBase)


# ============================================================
# BOTAO PESQUISAR
# ============================================================

$btnPesquisar =
    New-Object System.Windows.Forms.Button

$btnPesquisar.Text =
    "Pesquisar e Baixar"

$btnPesquisar.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        11,
        [System.Drawing.FontStyle]::Bold
    )

$btnPesquisar.Size =
    New-Object System.Drawing.Size(
        250,
        50
    )

$btnPesquisar.Location =
    New-Object System.Drawing.Point(
        165,
        410
    )

$form.Controls.Add($btnPesquisar)


# ============================================================
# LABEL STATUS
# ============================================================

$labelStatus =
    New-Object System.Windows.Forms.Label

$labelStatus.Text =
    "Status:"

$labelStatus.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10,
        [System.Drawing.FontStyle]::Bold
    )

$labelStatus.AutoSize =
    $true

$labelStatus.Location =
    New-Object System.Drawing.Point(
        25,
        485
    )

$form.Controls.Add($labelStatus)


# ============================================================
# STATUS
# ============================================================

$status =
    New-Object System.Windows.Forms.Label

$status.Text =
    "Aguardando..."

$status.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        10
    )

$status.AutoSize =
    $false

$status.Size =
    New-Object System.Drawing.Size(
        490,
        40
    )

$status.Location =
    New-Object System.Drawing.Point(
        85,
        485
    )

$form.Controls.Add($status)


# ============================================================
# LABEL BASE
# ============================================================

$labelBase =
    New-Object System.Windows.Forms.Label

$labelBase.Text =
    "Base utilizada:"

$labelBase.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )

$labelBase.AutoSize =
    $true

$labelBase.Location =
    New-Object System.Drawing.Point(
        25,
        530
    )

$form.Controls.Add($labelBase)


# ============================================================
# CAMINHO BASE
# ============================================================

$localBase =
    New-Object System.Windows.Forms.Label

$localBase.Text =
    $ArquivoBase

$localBase.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        8
    )

$localBase.AutoSize =
    $false

$localBase.Size =
    New-Object System.Drawing.Size(
        530,
        45
    )

$localBase.Location =
    New-Object System.Drawing.Point(
        25,
        550
    )

$form.Controls.Add($localBase)


# ============================================================
# LOCAL DOS DOCUMENTOS
# ============================================================

$labelPasta =
    New-Object System.Windows.Forms.Label

$labelPasta.Text =
    "Documentos salvos em:"

$labelPasta.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        9,
        [System.Drawing.FontStyle]::Bold
    )

$labelPasta.AutoSize =
    $true

$labelPasta.Location =
    New-Object System.Drawing.Point(
        25,
        600
    )

$form.Controls.Add($labelPasta)


$localPasta =
    New-Object System.Windows.Forms.Label

$localPasta.Text =
    $PastaPrincipal

$localPasta.Font =
    New-Object System.Drawing.Font(
        "Segoe UI",
        8
    )

$localPasta.AutoSize =
    $false

$localPasta.Size =
    New-Object System.Drawing.Size(
        530,
        40
    )

$localPasta.Location =
    New-Object System.Drawing.Point(
        25,
        620
    )

$form.Controls.Add($localPasta)


# ============================================================
# FUNCOES DO MODO DE PESQUISA
# ============================================================

function Atualizar-ModoPesquisa {

    if ($radioUmDocumento.Checked) {

        $txtCodigo.Visible = $true

        $txtCodigoLinha.Visible = $false

        $btnAdicionarCodigo.Visible = $false

        $listaCodigos.Visible = $false

        $btnRemoverCodigo.Visible = $false

        $labelAjuda.Text =
            "Digite um codigo ou palavra-chave."

        $txtCodigo.Focus()
    }

    else {

        $txtCodigo.Visible = $false

        $txtCodigoLinha.Visible = $true

        $btnAdicionarCodigo.Visible = $true

        $listaCodigos.Visible = $true

        $btnRemoverCodigo.Visible = $true

        $labelAjuda.Text =
            "Digite um item no campo e clique em Adicionar."

        $txtCodigoLinha.Focus()
    }
}


function Obter-CodigosPesquisa {

    if ($radioUmDocumento.Checked) {

        $Texto =
            $txtCodigo.Text.Trim()

        if (
            [string]::IsNullOrWhiteSpace($Texto)
        ) {

            return @()
        }

        return @($Texto)
    }


    $Unicos =
        New-Object System.Collections.Generic.List[string]


    foreach (
        $Item in @($listaCodigos.Items)
    ) {

        $Codigo =
            $Item.ToString().Trim()


        if (
            -not [string]::IsNullOrWhiteSpace($Codigo) -and
            -not ($Unicos -contains $Codigo)
        ) {

            [void]$Unicos.Add($Codigo)
        }
    }


    return @($Unicos)
}


$btnAdicionarCodigo.Add_Click({

    $CodigoNovo =
        $txtCodigoLinha.Text.Trim()


    if (
        [string]::IsNullOrWhiteSpace($CodigoNovo)
    ) {

        $labelAjuda.Text =
            "Digite um codigo ou palavra-chave antes de adicionar."

        $txtCodigoLinha.Focus()

        return
    }


    if (
        -not (
            @($listaCodigos.Items) -contains
            $CodigoNovo
        )
    ) {

        [void]$listaCodigos.Items.Add(
            $CodigoNovo
        )
    }

    else {

        $labelAjuda.Text =
            "Esse item ja foi adicionado."
    }


    $txtCodigoLinha.Clear()

    $txtCodigoLinha.Focus()
})


$btnRemoverCodigo.Add_Click({

    if ($listaCodigos.SelectedIndex -ge 0) {

        $listaCodigos.Items.RemoveAt(
            $listaCodigos.SelectedIndex
        )
    }

    else {

        $labelAjuda.Text =
            "Selecione um item da lista para remover."
    }
})


# Atalhos praticos:
# Enter = adicionar item
# Delete = remover item
# Ctrl+Enter = pesquisar

$txtCodigoLinha.Add_KeyDown({

    if (
        $_.KeyCode -eq
        [System.Windows.Forms.Keys]::Enter
    ) {

        $_.SuppressKeyPress = $true
        $_.Handled = $true

        $btnAdicionarCodigo.PerformClick()
    }
})


$listaCodigos.Add_KeyDown({

    if (
        $_.KeyCode -eq
        [System.Windows.Forms.Keys]::Delete
    ) {

        $_.SuppressKeyPress = $true
        $_.Handled = $true

        $btnRemoverCodigo.PerformClick()
    }
})


$form.KeyPreview = $true


$form.Add_KeyDown({

    if (
        $_.Control -and
        $_.KeyCode -eq
        [System.Windows.Forms.Keys]::Enter
    ) {

        $_.SuppressKeyPress = $true
        $_.Handled = $true

        $btnPesquisar.PerformClick()
    }
})


$radioUmDocumento.Add_CheckedChanged({

    if ($radioUmDocumento.Checked) {

        Atualizar-ModoPesquisa
    }
})


$radioVariosDocumentos.Add_CheckedChanged({

    if ($radioVariosDocumentos.Checked) {

        Atualizar-ModoPesquisa
    }
})


# ============================================================
# ACAO DO BOTAO
# ============================================================

$btnPesquisar.Add_Click({

    try {

        # ====================================================
        # ATUALIZAR BASE
        # ====================================================

        if ($chkAtualizarBase.Checked) {

            $Resultado =
                [System.Windows.Forms.MessageBox]::Show(
                    "Deseja realmente atualizar a base do PolicyTech?`n`nO sistema vai abrir o PolicyTech, baixar a nova base e substituir o arquivo atual.",
                    "Atualizar base",
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question
                )


            if (
                $Resultado -eq
                [System.Windows.Forms.DialogResult]::Yes
            ) {

                Atualizar-BasePolicyTech

                # Desmarca depois da atualização
                $chkAtualizarBase.Checked = $false

                TrazerAplicativoParaFrente

                return
            }


            TrazerAplicativoParaFrente

            return
        }


        # ====================================================
        # CODIGOS
        # ====================================================

        $Codigos =
            Obter-CodigosPesquisa


        if ($Codigos.Count -eq 0) {

            $status.Text =
                "Digite pelo menos um codigo ou palavra-chave."


            [System.Windows.Forms.MessageBox]::Show(
                "Digite pelo menos um codigo ou palavra-chave antes de continuar.",
                "Atencao"
            )


            TrazerAplicativoParaFrente

            Atualizar-ModoPesquisa

            return
        }


        $btnPesquisar.Enabled =
            $false

        $radioUmDocumento.Enabled =
            $false

        $radioVariosDocumentos.Enabled =
            $false

        $chkAtualizarBase.Enabled =
            $false


        foreach ($Codigo in $Codigos) {

            # ====================================================
            # VERIFICAR SE JA EXISTE
            # ====================================================

            $PastaDocumento =
                Obter-PastaDocumento `
                    -Codigo $Codigo


            if (Test-Path $PastaDocumento) {

                $Arquivos =
                    Obter-ArquivosExistentes `
                        -PastaDocumento $PastaDocumento


                if ($Arquivos.Count -gt 0) {

                    $status.Text =
                        "Documento ja salvo."

                    [System.Windows.Forms.Application]::DoEvents()


                    $Resultado =
                        Mostrar-ArquivosExistentes `
                            -Codigo $Codigo `
                            -PastaDocumento $PastaDocumento `
                            -Arquivos $Arquivos


                    if (
                        $Resultado -ne
                        "PESQUISAR"
                    ) {

                        $status.Text =
                            "Arquivo ja salvo."


                        $btnPesquisar.Enabled =
                            $true

                        $radioUmDocumento.Enabled =
                            $true

                        $radioVariosDocumentos.Enabled =
                            $true

                        $chkAtualizarBase.Enabled =
                            $true


                        TrazerAplicativoParaFrente

                        return
                    }
                }
            }


            # ====================================================
            # PESQUISAR
            # ====================================================

            Pesquisar-Documento `
                -Codigo $Codigo
        }


        # ====================================================
        # REATIVAR CONTROLES
        # ====================================================

        $btnPesquisar.Enabled =
            $true

        $radioUmDocumento.Enabled =
            $true

        $radioVariosDocumentos.Enabled =
            $true

        $chkAtualizarBase.Enabled =
            $true


        # ====================================================
        # MANTER DOWNLOADER ABERTO
        # ====================================================

        $status.Text =
            "Tarefa concluida. Pronto para nova pesquisa."

        [System.Windows.Forms.Application]::DoEvents()


        if ($radioUmDocumento.Checked) {

            $txtCodigo.Clear()

            $txtCodigo.Focus()
        }

        else {

            $txtCodigoLinha.Clear()

            $txtCodigoLinha.Focus()
        }


        TrazerAplicativoParaFrente
    }


    catch {

        $status.Text =
            "Erro."


        TrazerAplicativoParaFrente


        [System.Windows.Forms.MessageBox]::Show(
            "Ocorreu um erro:`n`n$($_.Exception.Message)",
            "Erro",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )


        $btnPesquisar.Enabled =
            $true

        $radioUmDocumento.Enabled =
            $true

        $radioVariosDocumentos.Enabled =
            $true

        $chkAtualizarBase.Enabled =
            $true


        TrazerAplicativoParaFrente
    }
})


# ============================================================
# ENTER = PESQUISAR
# ============================================================

$form.AcceptButton =
    $btnPesquisar


# ============================================================
# INICIAR
# ============================================================

Atualizar-ModoPesquisa

[void]$form.ShowDialog()