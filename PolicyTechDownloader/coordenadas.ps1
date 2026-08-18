Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ============================================================
# CAPTURADOR CONTINUO DE COORDENADAS
# ============================================================
# Clique esquerdo = captura coordenada
# ESC = encerra o programa
# ============================================================

Add-Type @"
using System;
using System.Runtime.InteropServices;

public class MouseKeyboardTracker
{
    [DllImport("user32.dll")]
    public static extern short GetAsyncKeyState(int vKey);
}
"@

Write-Host ""
Write-Host "================================================"
Write-Host "       CAPTURADOR DE COORDENADAS"
Write-Host "================================================"
Write-Host ""
Write-Host "Clique com o BOTAO ESQUERDO para capturar."
Write-Host "Pressione ESC para encerrar."
Write-Host ""
Write-Host "------------------------------------------------"
Write-Host ""

$CliqueAnterior = $false
$EscAnterior = $false

while ($true) {

    # ========================================================
    # VERIFICAR ESC
    # ========================================================

    $EstadoEsc = [MouseKeyboardTracker]::GetAsyncKeyState(0x1B)

    $EscPressionado = (($EstadoEsc -band 0x8000) -ne 0)

    if ($EscPressionado -and -not $EscAnterior) {

        Write-Host ""
        Write-Host "================================================"
        Write-Host "Programa encerrado."
        Write-Host "================================================"
        Write-Host ""

        break
    }

    $EscAnterior = $EscPressionado


    # ========================================================
    # VERIFICAR CLIQUE ESQUERDO
    # ========================================================

    $EstadoClique = [MouseKeyboardTracker]::GetAsyncKeyState(0x01)

    $CliquePressionado = (($EstadoClique -band 0x8000) -ne 0)


    # Detecta somente o momento em que o botao foi pressionado
    if ($CliquePressionado -and -not $CliqueAnterior) {

        $Posicao = [System.Windows.Forms.Cursor]::Position

        Write-Host ""
        Write-Host "------------------------------------------------"
        Write-Host "CLIQUE CAPTURADO"
        Write-Host "X = $($Posicao.X)"
        Write-Host "Y = $($Posicao.Y)"
        Write-Host "------------------------------------------------"
    }

    $CliqueAnterior = $CliquePressionado


    # Pequeno intervalo para nao consumir CPU
    Start-Sleep -Milliseconds 30
}