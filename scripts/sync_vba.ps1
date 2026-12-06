<#
.SYNOPSIS
    Sincroniza el codigo VBA de src/DBVMacros.bas y src/FCombinarCorrespondencia.frm
    dentro de Aplicacion/DBVMacrosCombinarCorrespondencia.dotm.

.NOTES
    Requiere tener activada en Microsoft Word la opcion:
    Archivo -> Opciones -> Centro de confianza -> Configuracion del Centro de confianza ->
    Configuracion de macros -> "Confiar en el acceso al modelo de objetos de proyectos de VBA".
#>
$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$dotmPath = Join-Path $repoRoot "Aplicacion\DBVMacrosCombinarCorrespondencia.dotm"
$basPath  = Join-Path $repoRoot "src\DBVMacros.bas"
$frmPath  = Join-Path $repoRoot "src\FCombinarCorrespondencia.frm"

function Get-CodeWithoutAttributes([string]$path) {
    $lines = Get-Content -LiteralPath $path -Encoding UTF8
    $codeLines = $lines | Where-Object { $_ -notmatch '^Attribute VB_' }
    return ($codeLines -join "`r`n")
}

$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    $doc = $word.Documents.Open($dotmPath, $false, $false)
    if ($doc.VBProject.VBComponents.Count -eq 0) {
        throw "No se pudo acceder a VBProject (Count=0). Active 'Confiar en el acceso al modelo de objetos de proyectos de VBA' en Word o pegue el codigo manualmente en Alt+F11."
    }

    # Actualizar modulo DBVMacros
    $modMacros = $doc.VBProject.VBComponents.Item("DBVMacros")
    $cmMacros = $modMacros.CodeModule
    if ($cmMacros.CountOfLines -gt 0) {
        $cmMacros.DeleteLines(1, $cmMacros.CountOfLines)
    }
    $cmMacros.AddFromString((Get-CodeWithoutAttributes $basPath))
    Write-Output "Actualizado DBVMacros ($($cmMacros.CountOfLines) lineas)"

    # Actualizar codigo del formulario FCombinarCorrespondencia (conservando su diseno visual .frx)
    $modForm = $doc.VBProject.VBComponents.Item("FCombinarCorrespondencia")
    $cmForm = $modForm.CodeModule
    if ($cmForm.CountOfLines -gt 0) {
        $cmForm.DeleteLines(1, $cmForm.CountOfLines)
    }
    $cmForm.AddFromString((Get-CodeWithoutAttributes $frmPath))
    Write-Output "Actualizado FCombinarCorrespondencia ($($cmForm.CountOfLines) lineas)"

    $doc.Save()
    $doc.Close($false)
    Write-Output "Plantilla guardada correctamente en: $dotmPath"
} finally {
    if ($word) { $word.Quit() }
}
