# Compila ManutencaoPC.exe (iniciador sem janela de console) com o csc do .NET Framework,
# que ja vem no Windows. Uso: powershell -File ferramentas\gerar-iniciador.ps1
$raiz = Split-Path -Parent (Split-Path -Parent $PSCommandPath)
$csc = Join-Path ([Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) 'csc.exe'
if (-not (Test-Path $csc)) { throw "csc.exe nao encontrado: $csc" }
& $csc /nologo /target:winexe /optimize+ /platform:anycpu `
    "/win32icon:$raiz\icone.ico" "/out:$raiz\ManutencaoPC.exe" `
    /reference:System.Windows.Forms.dll "$raiz\ferramentas\iniciador.cs"
if ($LASTEXITCODE -ne 0) { throw 'Falha ao compilar o iniciador.' }
Get-Item "$raiz\ManutencaoPC.exe" | Select-Object Name, Length
