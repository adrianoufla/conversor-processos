# Desinstalador do Conversor de Processos para Markdown
# Remove o programa e os atalhos. Python e Tesseract continuam instalados
# (podem ser removidos em Configurações > Aplicativos, se desejar).
Add-Type -AssemblyName System.Windows.Forms
$App = Join-Path $env:LOCALAPPDATA "ConversorProcessos"

$r = [System.Windows.Forms.MessageBox]::Show(
    "Remover o Conversor de Processos deste computador?`n`nSeus arquivos convertidos NÃO serão apagados.",
    "Desinstalar", "YesNo", "Question")
if ($r -ne "Yes") { exit 0 }

foreach ($dir in [Environment]::GetFolderPath("Desktop"), [Environment]::GetFolderPath("Programs")) {
    Remove-Item (Join-Path $dir "Conversor de Processos.lnk") -Force -ErrorAction SilentlyContinue
}
Set-Location $env:TEMP
Remove-Item $App -Recurse -Force -ErrorAction SilentlyContinue

[System.Windows.Forms.MessageBox]::Show("Programa removido.", "Desinstalar", "OK", "Information") | Out-Null
