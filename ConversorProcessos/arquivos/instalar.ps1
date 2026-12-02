# Instalador do Conversor de Processos para Markdown
# Criado por Adriano Higino Freire - uso livre e gratuito (Licença MIT)

$ErrorActionPreference = "Continue"
$ProgressPreference = "SilentlyContinue"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Windows.Forms

$Origem = Split-Path -Parent $MyInvocation.MyCommand.Path
$App = Join-Path $env:LOCALAPPDATA "ConversorProcessos"
New-Item -ItemType Directory -Force -Path $App | Out-Null
Start-Transcript -Path (Join-Path $App "instalacao.log") -Force | Out-Null

function Etapa($n, $texto) {
    Write-Host ""
    Write-Host "[$n/6] $texto" -ForegroundColor Cyan
}

function Falhar($texto) {
    Stop-Transcript | Out-Null
    [System.Windows.Forms.MessageBox]::Show(
        "$texto`n`nDetalhes em: $App\instalacao.log",
        "Instalação não concluída", "OK", "Error") | Out-Null
    exit 1
}

function Baixar($url, $destino) {
    try {
        Invoke-WebRequest -Uri $url -OutFile $destino -UseBasicParsing
        return (Test-Path $destino) -and ((Get-Item $destino).Length -gt 100000)
    } catch {
        return $false
    }
}

# ---------------------------------------------------------------- Python
function Get-PythonOk {
    $candidatos = @()
    foreach ($v in "3.12", "3.13", "3.11") {
        try {
            $p = & py "-$v" -c "import sys;print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $p) { $candidatos += $p.Trim() }
        } catch {}
    }
    foreach ($v in "312", "313", "311") {
        $candidatos += "$env:LOCALAPPDATA\Programs\Python\Python$v\python.exe"
        $candidatos += "$env:ProgramFiles\Python$v\python.exe"
    }
    foreach ($c in $candidatos) {
        if ($c -and (Test-Path $c)) {
            try {
                & $c -c "import sys,tkinter,venv; sys.exit(0 if (3,10)<=sys.version_info[:2]<=(3,13) else 1)" 2>$null
                if ($LASTEXITCODE -eq 0) { return $c }
            } catch {}
        }
    }
    return $null
}

# ---------------------------------------------------------------- Tesseract
function Get-Tesseract {
    foreach ($c in "$env:ProgramFiles\Tesseract-OCR\tesseract.exe",
                   "${env:ProgramFiles(x86)}\Tesseract-OCR\tesseract.exe",
                   "$env:LOCALAPPDATA\Programs\Tesseract-OCR\tesseract.exe") {
        if (Test-Path $c) { return $c }
    }
    $g = Get-Command tesseract -ErrorAction SilentlyContinue
    if ($g) { return $g.Source }
    return $null
}

Clear-Host
Write-Host "=============================================================" -ForegroundColor Green
Write-Host "  Conversor de Processos para Markdown - Instalação/Atualização" -ForegroundColor Green
Write-Host "  Criado por Adriano Higino Freire - uso livre e gratuito" -ForegroundColor Green
Write-Host "=============================================================" -ForegroundColor Green
Write-Host "Não feche esta janela. A instalação pode levar de 10 a 30 minutos,"
Write-Host "dependendo da internet (são baixados cerca de 1,5 GB)."

$temWinget = [bool](Get-Command winget -ErrorAction SilentlyContinue)

# Versão nova x versão já instalada -------------------------------------------
$VersaoNova = (Get-Content (Join-Path $Origem "versao.txt") -ErrorAction SilentlyContinue | Select-Object -First 1)
$arqVersao = Join-Path $App "versao.txt"
$VersaoAtual = $null
if (Test-Path $arqVersao) {
    $VersaoAtual = (Get-Content $arqVersao | Select-Object -First 1)
} elseif (Test-Path (Join-Path $App "conversor_processos.pyw")) {
    $VersaoAtual = "1.0"
}
$Atualizacao = [bool]$VersaoAtual
Write-Host ""
if ($Atualizacao) {
    Write-Host "Versão instalada: $VersaoAtual. Será atualizada para a versão $VersaoNova." -ForegroundColor Yellow
    Write-Host "(O que já estiver instalado e em dia é aproveitado; a atualização é mais rápida.)"
} else {
    Write-Host "Nenhuma versão anterior encontrada: instalação completa da versão $VersaoNova." -ForegroundColor Yellow
}

# 1. Python ------------------------------------------------------------------
Etapa 1 "Verificando o Python..."
$py = Get-PythonOk
if ($py) {
    Write-Host "Python já instalado: $py"
} else {
    Write-Host "Instalando o Python 3.12..."
    if ($temWinget) {
        winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements | Out-Host
        $py = Get-PythonOk
    }
    if (-not $py) {
        $inst = Join-Path $env:TEMP "python-3.12-instalador.exe"
        if (Baixar "https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe" $inst) {
            Start-Process $inst -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_launcher=1 Include_tcltk=1 Include_test=0" -Wait
            $py = Get-PythonOk
        }
    }
    if (-not $py) { Falhar "Não foi possível instalar o Python. Verifique a internet e tente de novo." }
    Write-Host "Python instalado: $py"
}

# 2. Tesseract OCR -------------------------------------------------------------
Etapa 2 "Verificando o Tesseract (OCR para imagens e PDFs escaneados)..."
$tess = Get-Tesseract
if ($tess) {
    Write-Host "Tesseract já instalado: $tess"
} else {
    Write-Host "Instalando o Tesseract OCR (o Windows pode pedir sua autorização)..."
    if ($temWinget) {
        winget install -e --id UB-Mannheim.TesseractOCR --silent --accept-package-agreements --accept-source-agreements | Out-Host
        $tess = Get-Tesseract
    }
    if (-not $tess) {
        $inst = Join-Path $env:TEMP "tesseract-instalador.exe"
        if (Baixar "https://github.com/UB-Mannheim/tesseract/releases/download/v5.4.0.20240606/tesseract-ocr-w64-setup-5.4.0.20240606.exe" $inst) {
            Start-Process $inst -ArgumentList "/S" -Verb RunAs -Wait
            $tess = Get-Tesseract
        }
    }
    if (-not $tess) { Falhar "Não foi possível instalar o Tesseract OCR." }
    Write-Host "Tesseract instalado: $tess"
}

# 3. Modelo de português de alta precisão -------------------------------------
Etapa 3 "Baixando o modelo de OCR em português de alta precisão..."
$tessdata = Join-Path $App "tessdata"
New-Item -ItemType Directory -Force -Path $tessdata | Out-Null
$por = Join-Path $tessdata "por.traineddata"
if (-not ((Test-Path $por) -and ((Get-Item $por).Length -gt 100000))) {
    $ok = Baixar "https://github.com/tesseract-ocr/tessdata_best/raw/main/por.traineddata" $por
    if (-not $ok) { $ok = Baixar "https://github.com/tesseract-ocr/tessdata/raw/main/por.traineddata" $por }
    if (-not $ok) { Falhar "Não foi possível baixar o modelo de OCR em português." }
}
# Copia eng e osd da instalação do Tesseract (o programa usa esta pasta como padrão)
$tessDir = Join-Path (Split-Path $tess -Parent) "tessdata"
foreach ($f in "eng.traineddata", "osd.traineddata") {
    $src = Join-Path $tessDir $f
    if (Test-Path $src) { Copy-Item $src -Destination $tessdata -Force }
}
Write-Host "Modelo de português pronto."

# 4. Arquivos do programa -----------------------------------------------------
Etapa 4 "Copiando o programa..."
# Fecha o programa, se estiver aberto, para poder atualizar os arquivos
Get-CimInstance Win32_Process -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like "*conversor_processos.pyw*" } |
    ForEach-Object {
        Write-Host "Fechando o Conversor de Processos que estava aberto..."
        Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
    }
Start-Sleep -Seconds 2
foreach ($f in "conversor_processos.pyw", "preparar_modelos.py", "requirements.txt", "icone.ico", "desinstalar.ps1") {
    Copy-Item (Join-Path $Origem $f) -Destination $App -Force
}
Copy-Item (Join-Path (Split-Path $Origem -Parent) "LICENCA.txt") -Destination $App -Force -ErrorAction SilentlyContinue

# 5. Bibliotecas ----------------------------------------------------------------
Etapa 5 "Instalando as bibliotecas de conversão (esta é a parte mais demorada)..."
$venv = Join-Path $App "venv"
$vpy = Join-Path $venv "Scripts\python.exe"
if (Test-Path $vpy) {
    & $vpy -c "import sys" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "O ambiente da versão anterior está danificado; recriando..."
        Remove-Item $venv -Recurse -Force -ErrorAction SilentlyContinue
    }
}
if (-not (Test-Path $vpy)) { & $py -m venv $venv }
if (-not (Test-Path $vpy)) { Falhar "Não foi possível preparar o ambiente do Python." }
& $vpy -m pip install --upgrade pip --disable-pip-version-check | Out-Host
& $vpy -m pip install --upgrade -r (Join-Path $App "requirements.txt") --disable-pip-version-check | Out-Host
if ($LASTEXITCODE -ne 0) { Falhar "Falha ao instalar as bibliotecas. Verifique a internet e rode o instalador de novo." }

Write-Host "Baixando os modelos de leitura de documentos..."
& $vpy (Join-Path $App "preparar_modelos.py") | Out-Host
if ($LASTEXITCODE -ne 0) { Write-Host "Aviso: os modelos serão baixados na primeira conversão." -ForegroundColor Yellow }

# 6. Atalhos ----------------------------------------------------------------------
Etapa 6 "Criando os atalhos..."
$ws = New-Object -ComObject WScript.Shell
$pastas = @([Environment]::GetFolderPath("Desktop"), [Environment]::GetFolderPath("Programs"))
foreach ($dir in $pastas) {
    $lnk = $ws.CreateShortcut((Join-Path $dir "Conversor de Processos.lnk"))
    $lnk.TargetPath = Join-Path $venv "Scripts\pythonw.exe"
    $lnk.Arguments = "`"$App\conversor_processos.pyw`""
    $lnk.WorkingDirectory = $App
    $lnk.IconLocation = "$App\icone.ico"
    $lnk.Description = "Conversor de Processos para Markdown - criado por Adriano Higino Freire"
    $lnk.Save()
}

Copy-Item (Join-Path $Origem "versao.txt") -Destination $App -Force
Stop-Transcript | Out-Null
if ($Atualizacao) { $titulo = "Atualização concluída (versão $VersaoAtual -> $VersaoNova)!" } else { $titulo = "Instalação concluída (versão $VersaoNova)!" }
$r = [System.Windows.Forms.MessageBox]::Show(
    "$titulo`n`nUse o atalho 'Conversor de Processos' na Área de Trabalho ou no Menu Iniciar.`n`nDeseja abrir o programa agora?",
    "Conversor de Processos", "YesNo", "Information")
if ($r -eq "Yes") {
    Start-Process (Join-Path $venv "Scripts\pythonw.exe") -ArgumentList "`"$App\conversor_processos.pyw`"" -WorkingDirectory $App
}
