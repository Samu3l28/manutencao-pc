param(
    [switch]$InstalarAtualizacoes,
    [switch]$SemJanela,
    [switch]$TestarJanela,
    [string]$Captura,
    [string]$CapturaDemo
)
# =============================================================================
#  Manutencao do PC  -  analisa discos, organiza pastas, limpa, confere
#  seguranca e atualiza o Windows. Nada e movido ou apagado sem confirmacao.
#  Codigo aberto (MIT): https://github.com/Samu3l28/manutencao-pc
# =============================================================================

$Versao      = '2.0.0'
$ScriptPath  = $PSCommandPath
$Base        = Split-Path -Parent $ScriptPath
$ArqInst     = Join-Path $Base 'instancias.txt'
$ArqInstEx   = Join-Path $Base 'instancias.exemplo.txt'
$ArqCfg      = Join-Path $Base 'config.json'
$LogUpd      = Join-Path $Base 'atualizacoes.log'
$ArqIcone    = Join-Path $Base 'icone.ico'
$UrlGitHub   = 'https://github.com/Samu3l28/manutencao-pc'
$UrlItch     = 'https://r4ndom-28.itch.io/manutencao-do-pc'

# ======================= Modo administrador: atualizacoes =====================
if ($InstalarAtualizacoes) {
    Set-Content -Path $LogUpd -Value '' -Encoding UTF8
    function L($t) { Write-Host $t; Add-Content -Path $LogUpd -Value $t -Encoding UTF8 }
    try {
        $s = New-Object -ComObject Microsoft.Update.Session
        L 'Procurando atualizações...'
        $r = $s.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0")
        $col = New-Object -ComObject Microsoft.Update.UpdateColl
        foreach ($u in $r.Updates) {
            if (-not $u.EulaAccepted) { $u.AcceptEula() }
            [void]$col.Add($u); L "Selecionada: $($u.Title)"
        }
        if ($col.Count -eq 0) { L 'Nenhuma atualização pendente.' }
        else {
            $d = $s.CreateUpdateDownloader(); $d.Updates = $col; L 'Baixando...'; [void]$d.Download()
            $i = $s.CreateUpdateInstaller(); $i.Updates = $col; L 'Instalando...'; $ir = $i.Install()
            for ($k = 0; $k -lt $col.Count; $k++) {
                $rc = $ir.GetUpdateResult($k).ResultCode
                $txt = switch ($rc) { 2 {'OK'} 3 {'OK com erros'} 4 {'FALHOU'} 5 {'Cancelada'} default {"código $rc"} }
                L ("- {0}: {1}" -f $col.Item($k).Title, $txt)
            }
            if ($ir.RebootRequired) { L 'REINÍCIO NECESSÁRIO para concluir.' } else { L 'Não precisa reiniciar.' }
        }
    } catch { L "ERRO: $($_.Exception.Message)" }
    L 'Concluído. Esta janela fecha em 5 segundos.'
    Start-Sleep -Seconds 5
    exit
}

# ============================ Motor em C# (rapido) ============================
if (-not ('ManutScan' -as [type])) {
    Add-Type -ReferencedAssemblies 'System.Core' -TypeDefinition @'
using System;
using System.IO;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Security.Cryptography;

public static class ManutLev {
    public static int D(string a, string b) {
        int[,] d = new int[a.Length + 1, b.Length + 1];
        for (int i = 0; i <= a.Length; i++) d[i, 0] = i;
        for (int j = 0; j <= b.Length; j++) d[0, j] = j;
        for (int i = 1; i <= a.Length; i++)
            for (int j = 1; j <= b.Length; j++) {
                int c = a[i - 1] == b[j - 1] ? 0 : 1;
                d[i, j] = Math.Min(Math.Min(d[i - 1, j] + 1, d[i, j - 1] + 1), d[i - 1, j - 1] + c);
            }
        return d[a.Length, b.Length];
    }
}

public class ScanEntry {
    public string Path; public string Name; public string Folder;
    public long Size; public long Files; public DateTime Modified; public int Group;
}

public class ScanResult {
    public List<ScanEntry> Folders = new List<ScanEntry>();
    public List<ScanEntry> TopFiles = new List<ScanEntry>();
    public List<ScanEntry> Extracted = new List<ScanEntry>();
    public List<ScanEntry> Duplicates = new List<ScanEntry>();
    public long Total; public long FileCount; public int Errors; public string Error; public bool Cancelled;
}

public static class ManutScan {
    public static long Progress;
    public static string Current = "";
    public static string Phase = "";
    static volatile bool cancel;
    static readonly HashSet<string> ArchiveExt = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".zip", ".rar", ".7z" };

    class Ctx {
        public ScanResult R = new ScanResult();
        public List<ScanEntry> Top = new List<ScanEntry>();
        public int TopN; public long TopMin;
        public Dictionary<long, List<FileInfo>> BySize; public long DupMin;
    }

    public static void Cancel() { cancel = true; }

    public static Task<ScanResult> Start(string root, int topN, bool dups, long dupMin) {
        cancel = false; Progress = 0; Current = root; Phase = "Lendo arquivos";
        return Task.Run(() => Scan(root, topN, dups, dupMin));
    }

    static ScanResult Scan(string root, int topN, bool dups, long dupMin) {
        var c = new Ctx { TopN = topN, DupMin = dupMin };
        if (dups) c.BySize = new Dictionary<long, List<FileInfo>>();
        try {
            var di = new DirectoryInfo(root);
            FileSystemInfo[] items = di.GetFileSystemInfos();
            var names = DirNames(items);
            long looseSize = 0, looseCount = 0;
            foreach (var it in items) {
                if (cancel) break;
                var f = it as FileInfo;
                if (f != null) {
                    long len = AddFile(c, f, names);
                    if (len >= 0) { looseSize += len; looseCount++; }
                    continue;
                }
                var d = (DirectoryInfo)it;
                if ((d.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                long s = 0, n = 0;
                Walk(c, d, ref s, ref n);
                c.R.Folders.Add(new ScanEntry { Path = d.FullName, Name = d.Name, Size = s, Files = n, Modified = SafeTime(d) });
                c.R.Total += s;
            }
            if (looseCount > 0) {
                c.R.Folders.Add(new ScanEntry { Path = di.FullName, Name = "(arquivos soltos nesta pasta)", Size = looseSize, Files = looseCount, Modified = SafeTime(di) });
                c.R.Total += looseSize;
            }
        } catch (Exception e) { c.R.Error = e.Message; }
        c.R.Folders.Sort((a, b) => b.Size.CompareTo(a.Size));
        c.Top.Sort((a, b) => b.Size.CompareTo(a.Size));
        if (c.Top.Count > topN) c.Top.RemoveRange(topN, c.Top.Count - topN);
        c.R.TopFiles = c.Top;
        c.R.Extracted.Sort((a, b) => b.Size.CompareTo(a.Size));
        c.R.FileCount = Interlocked.Read(ref Progress);
        if (dups && !cancel) FindDups(c);
        c.R.Cancelled = cancel;
        return c.R;
    }

    static HashSet<string> DirNames(FileSystemInfo[] items) {
        var h = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var it in items) if (it is DirectoryInfo) h.Add(it.Name);
        return h;
    }

    static DateTime SafeTime(FileSystemInfo f) { try { return f.LastWriteTime; } catch { return DateTime.MinValue; } }

    static long AddFile(Ctx c, FileInfo f, HashSet<string> dirNames) {
        long len;
        try { len = f.Length; } catch { c.R.Errors++; return -1; }
        Interlocked.Increment(ref Progress);
        if (len >= c.TopMin) {
            c.Top.Add(new ScanEntry { Path = f.FullName, Name = f.Name, Folder = f.DirectoryName, Size = len, Modified = SafeTime(f) });
            if (c.Top.Count > c.TopN * 2) {
                c.Top.Sort((a, b) => b.Size.CompareTo(a.Size));
                c.Top.RemoveRange(c.TopN, c.Top.Count - c.TopN);
                c.TopMin = c.Top[c.Top.Count - 1].Size;
            }
        }
        if (c.BySize != null && len >= c.DupMin) {
            List<FileInfo> l;
            if (!c.BySize.TryGetValue(len, out l)) { l = new List<FileInfo>(); c.BySize[len] = l; }
            l.Add(f);
        }
        if (ArchiveExt.Contains(f.Extension) && dirNames.Contains(System.IO.Path.GetFileNameWithoutExtension(f.Name)))
            c.R.Extracted.Add(new ScanEntry { Path = f.FullName, Name = f.Name, Folder = f.DirectoryName, Size = len, Modified = SafeTime(f) });
        return len;
    }

    static void Walk(Ctx c, DirectoryInfo d, ref long size, ref long count) {
        if (cancel) return;
        Current = d.FullName;
        FileSystemInfo[] items;
        try { items = d.GetFileSystemInfos(); } catch { c.R.Errors++; return; }
        var names = DirNames(items);
        foreach (var it in items) {
            if (cancel) return;
            var f = it as FileInfo;
            if (f != null) {
                long len = AddFile(c, f, names);
                if (len >= 0) { size += len; count++; }
            } else {
                var sd = (DirectoryInfo)it;
                if ((sd.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                Walk(c, sd, ref size, ref count);
            }
        }
    }

    static void FindDups(Ctx c) {
        Phase = "Comparando possíveis duplicados";
        int g = 0;
        foreach (var kv in c.BySize) {
            if (cancel) return;
            if (kv.Value.Count < 2) continue;
            var byHash = new Dictionary<string, List<FileInfo>>();
            foreach (var f in kv.Value) {
                if (cancel) return;
                Current = f.FullName;
                string h = Hash(f);
                if (h == null) continue;
                List<FileInfo> l;
                if (!byHash.TryGetValue(h, out l)) { l = new List<FileInfo>(); byHash[h] = l; }
                l.Add(f);
            }
            foreach (var l in byHash.Values) {
                if (l.Count < 2) continue;
                g++;
                foreach (var f in l)
                    c.R.Duplicates.Add(new ScanEntry { Path = f.FullName, Name = f.Name, Folder = f.DirectoryName, Size = kv.Key, Modified = SafeTime(f), Group = g });
            }
        }
        c.R.Duplicates.Sort((a, b) => { int x = b.Size.CompareTo(a.Size); return x != 0 ? x : a.Group.CompareTo(b.Group); });
    }

    // Arquivos ate 256 MB: hash completo. Maiores: 16 amostras de 1 MB espalhadas.
    static string Hash(FileInfo f) {
        try {
            using (var sha = SHA1.Create())
            using (var s = new FileStream(f.FullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 16)) {
                long len = s.Length;
                if (len <= 256L * 1024 * 1024) return BitConverter.ToString(sha.ComputeHash(s));
                byte[] buf = new byte[1 << 20];
                for (int i = 0; i < 16; i++) {
                    s.Seek((len - buf.Length) / 15 * i, SeekOrigin.Begin);
                    int n = s.Read(buf, 0, buf.Length);
                    sha.TransformBlock(buf, 0, n, null, 0);
                }
                sha.TransformFinalBlock(new byte[0], 0, 0);
                return BitConverter.ToString(sha.Hash);
            }
        } catch { return null; }
    }
}
'@
}

# ============================== Funcoes comuns ================================
function Normalizar([string]$s) {
    $n = $s.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object Text.StringBuilder
    foreach ($c in $n.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne 'NonSpacingMark') { [void]$sb.Append($c) }
    }
    return ($sb.ToString().ToLower() -replace '[^a-z0-9]', '')
}

# Nome "nucleo": tira dump-, _db..., e a numeracao do fim
function Nucleo([string]$s) {
    $b = $s -replace '(?i)^dump-', '' -replace '(?i)_db.*$', '' -replace '[-_ ]*\(?\d+\)?\s*$', ''
    return (Normalizar $b)
}

function Carregar-Instancias {
    if (-not (Test-Path $ArqInst) -and (Test-Path $ArqInstEx)) { Copy-Item $ArqInstEx $ArqInst }
    if (-not (Test-Path $ArqInst)) { return @() }
    $vistos = @{}; $lista = New-Object System.Collections.Generic.List[object]
    foreach ($l in Get-Content $ArqInst -Encoding UTF8) {
        $n = $l.Trim()
        if (-not $n -or $n.StartsWith('#')) { continue }
        $k = Normalizar $n
        if ($k.Length -lt 3 -or $vistos.ContainsKey($k)) { continue }
        $vistos[$k] = 1
        $lista.Add([pscustomobject]@{ Nome = $n.ToLower(); Chave = $k })
    }
    return $lista
}

function Encontrar-Instancia([string]$nome, [bool]$ehArquivo, $insts) {
    $b = $nome
    if ($ehArquivo) { $b = [IO.Path]::GetFileNameWithoutExtension($nome) }
    $n = Normalizar $b; $c = Nucleo $b
    $r = [pscustomobject]@{ Instancia = ''; Regra = 'sem correspondência'; Achou = $false }
    if ($n.Length -lt 3) { return $r }
    $hits = New-Object System.Collections.Generic.List[object]
    foreach ($i in $insts) {
        $k = $i.Chave; $s = 0; $why = ''
        if ($k -eq $n -or $k -eq $c) { $s = 200 + $k.Length; $why = 'nome igual' }
        elseif ($k.Length -ge 6 -and $n.Contains($k)) { $s = 100 + $k.Length; $why = 'nome contém o nome da lista' }
        elseif ($c.Length -ge 5 -and $k.Contains($c)) { $s = 60; $why = 'nome é parte do nome da lista' }
        elseif ($c.Length -ge 5) {
            $m = [Math]::Max($c.Length, $k.Length)
            $sim = 1 - ([ManutLev]::D($c, $k) / $m)
            if ($sim -ge 0.85) { $s = 50; $why = ('nome parecido ({0:N0}%)' -f ($sim * 100)) }
        }
        if ($s -gt 0) { $hits.Add([pscustomobject]@{ I = $i.Nome; S = $s; R = $why }) }
    }
    if ($hits.Count -eq 0) { return $r }
    $top = ($hits | Measure-Object S -Maximum).Maximum
    $best = @($hits | Where-Object { $_.S -eq $top })
    $r.Achou = $true
    if ($best.Count -eq 1) { $r.Instancia = $best[0].I; $r.Regra = $best[0].R }
    else { $r.Regra = 'AMBÍGUO: ' + (($best | ForEach-Object { $_.I }) -join ', ') }
    return $r
}

$Categorias = [ordered]@{
    'Imagens'       = 'jpg jpeg png gif bmp webp heic heif tif tiff svg ico jfif raw psd'
    'Vídeos'        = 'mp4 mkv avi mov wmv webm flv m4v mpeg mpg 3gp'
    'Áudios'        = 'mp3 wav flac aac ogg oga m4a wma opus mpga'
    'Documentos'    = 'pdf doc docx odt rtf txt md xls xlsx xlsm ods csv ppt pptx odp epub'
    'Compactados'   = 'zip rar 7z tar gz bz2 xz iso tgz'
    'Instaladores'  = 'exe msi msix appx apk appinstaller'
    'Código'        = 'ps1 py js ts html htm css json xml sql bat cmd sh java cpp c h cs go ini yml yaml'
    'Certificados'  = 'pfx p12 cer crt pem key'
    'Backups'       = 'backup bak dump'
}
function Categoria-Arquivo([string]$nome) {
    $e = [IO.Path]::GetExtension($nome).TrimStart('.').ToLower()
    if (-not $e) { return 'Outros' }
    foreach ($k in $Categorias.Keys) { if ((' ' + $Categorias[$k] + ' ').Contains(" $e ")) { return $k } }
    return 'Outros'
}

function Ler-Config {
    $cfg = [pscustomobject]@{ Origens = @(); Destino = ''; Modo = 'nomes' }
    if (Test-Path $ArqCfg) {
        try {
            $j = Get-Content $ArqCfg -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($j.Origens) { $cfg.Origens = @($j.Origens) }
            if ($j.Destino) { $cfg.Destino = $j.Destino }
            if ($j.Modo) { $cfg.Modo = $j.Modo }
        } catch {}
    }
    return $cfg
}
function Salvar-Config($origens, $destino, $modo) {
    [pscustomobject]@{ Origens = @($origens); Destino = $destino; Modo = $modo } | ConvertTo-Json | Set-Content $ArqCfg -Encoding UTF8
}

function Tamanho($p) {
    if (Test-Path -LiteralPath $p -PathType Leaf) { return [double](Get-Item -LiteralPath $p -Force).Length }
    $s = (Get-ChildItem -LiteralPath $p -Recurse -Force -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum
    if ($s) { return [double]$s } else { return 0 }
}
function Fmt($b) {
    $b = [double]$b
    if ($b -ge 1TB) { return '{0:N2} TB' -f ($b / 1TB) }
    if ($b -ge 1GB) { return '{0:N1} GB' -f ($b / 1GB) }
    if ($b -ge 1MB) { return '{0:N0} MB' -f ($b / 1MB) }
    return '{0:N0} KB' -f ($b / 1KB)
}
function Encurtar([string]$s, [int]$n) { if ($s.Length -le $n) { return $s } else { return '…' + $s.Substring($s.Length - $n + 1) } }

function Discos {
    [IO.DriveInfo]::GetDrives() | Where-Object { $_.IsReady -and ($_.DriveType -eq 'Fixed' -or $_.DriveType -eq 'Removable') -and $_.TotalSize -ge 1GB } | ForEach-Object {
        $letra = $_.Name.TrimEnd('\')
        [pscustomobject]@{
            Letra   = $letra; Raiz = $_.Name; Rotulo = $_.VolumeLabel
            Total   = [double]$_.TotalSize; Livre = [double]$_.AvailableFreeSpace; Formato = $_.DriveFormat
            Tipo    = $(if ($_.DriveType -eq 'Removable') { 'Removível' } else { 'Local' })
            Sistema = ($letra -eq $env:SystemDrive)
        }
    }
}

# ------------------------------ Limpeza ------------------------------------
function Itens-Limpeza([string]$letra) {
    $out = New-Object System.Collections.Generic.List[object]
    function Registrar($item, $tipo, $paths, $obs) {
        $paths = @($paths | Where-Object { $_ -and (Test-Path -LiteralPath $_) })
        if (-not $paths) { return }
        $b = 0; foreach ($p in $paths) { $b += [double](Tamanho $p) }
        if ($b -lt 1MB) { return }
        $out.Add([pscustomobject]@{ Item = $item; Tipo = $tipo; Caminhos = $paths; Bytes = $b; Obs = $obs })
    }
    if (-not $letra) { $letra = $env:SystemDrive }

    if ($letra -eq $env:SystemDrive) {
        $u = $env:USERPROFILE; $L = $env:LOCALAPPDATA; $R = $env:APPDATA
        Registrar 'Arquivos temporários do usuário' 'conteudo' $env:TEMP 'Seguro. Arquivos em uso são pulados.'
        Registrar 'Arquivos temporários do Windows' 'conteudo' "$env:WINDIR\Temp" 'Parte pode exigir administrador.'
        Registrar 'Despejos de travamento (CrashDumps)' 'conteudo' "$L\CrashDumps" 'Seguro.'
        Registrar 'Cache do npm' 'caminho' "$L\npm-cache" 'Recriado automaticamente.'
        Registrar 'Cache do pip' 'caminho' "$L\pip\cache" 'Recriado automaticamente.'
        Registrar 'Cache do Gradle' 'caminho' "$u\.gradle\caches" 'Recriado no próximo build (o primeiro fica mais lento).'
        Registrar 'Cache do Chrome' 'conteudo' "$L\Google\Chrome\User Data\Default\Cache" 'Feche o Chrome antes.'
        Registrar 'Cache do Edge' 'conteudo' "$L\Microsoft\Edge\User Data\Default\Cache" 'Feche o Edge antes.'
        Registrar 'Cache do Opera' 'conteudo' "$L\Opera Software\Opera Stable\Default\Cache" 'Feche o Opera antes.'
        Registrar 'Cache do Firefox' 'conteudo' (Get-ChildItem "$L\Mozilla\Firefox\Profiles\*\cache2" -Directory -ErrorAction SilentlyContinue | ForEach-Object FullName) 'Feche o Firefox antes.'

        # Dados de sites (IndexedDB) gigantes, ex.: Google Meet
        $roots = @(
            @('Opera',  "$R\Opera Software\Opera Stable\Default\IndexedDB"),
            @('Chrome', "$L\Google\Chrome\User Data\Default\IndexedDB"),
            @('Edge',   "$L\Microsoft\Edge\User Data\Default\IndexedDB"))
        foreach ($rt in $roots) {
            if (-not (Test-Path -LiteralPath $rt[1])) { continue }
            $feitos = @{}
            foreach ($d in Get-ChildItem -LiteralPath $rt[1] -Directory -Force -ErrorAction SilentlyContinue) {
                $site = $d.Name -replace '_0\.indexeddb\.(blob|leveldb)$', ''
                if ($feitos.ContainsKey($site)) { continue }
                if ((Tamanho $d.FullName) -lt 500MB) { continue }
                $feitos[$site] = 1
                Registrar "Dados do site $($site -replace '^https?_', '') ($($rt[0]))" 'caminho' @("$($rt[1])\$($site)_0.indexeddb.blob", "$($rt[1])\$($site)_0.indexeddb.leveldb") "Feche o $($rt[0]) antes. O site só perde dados salvos localmente."
            }
        }

        # Imagens Android antigas: mantem as 2 mais novas e as usadas por emuladores
        $si = "$L\Android\Sdk\system-images"
        if (Test-Path $si) {
            $usadas = ''
            Get-ChildItem "$u\.android\avd" -Filter config.ini -Recurse -ErrorAction SilentlyContinue | ForEach-Object { $usadas += (Get-Content $_.FullName -Raw) }
            $dirs = Get-ChildItem $si -Directory | Sort-Object @{ e = { if ($_.Name -match 'android-(\d+)(?:\.(\d+))?') { [int]$matches[1] * 100 + [int]('0' + $matches[2]) } else { 0 } } }, Name -Descending
            foreach ($d in ($dirs | Select-Object -Skip 2)) {
                if ($usadas -match [regex]::Escape("system-images\$($d.Name)\")) { continue }
                Registrar "Imagem Android antiga: $($d.Name)" 'caminho' $d.FullName 'Nenhum emulador usa. O Android Studio baixa de novo se precisar.'
            }
        }

        # Compactados em Downloads que ja foram extraidos
        Get-ChildItem "$u\Downloads" -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.rar', '.zip', '.7z' } | ForEach-Object {
            if (Test-Path -LiteralPath (Join-Path $_.DirectoryName $_.BaseName) -PathType Container) {
                Registrar "Compactado já extraído: $($_.Name)" 'caminho' $_.FullName 'A pasta extraída de mesmo nome continua.'
            }
        }
    }

    # Lixeira deste disco (do usuario atual)
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $lx = "$letra\`$Recycle.Bin\$sid"
    if (Test-Path -LiteralPath $lx) {
        $b = Tamanho $lx
        if ($b -ge 1MB) { $out.Add([pscustomobject]@{ Item = "Lixeira do disco $letra"; Tipo = 'lixeira'; Caminhos = @($letra); Bytes = $b; Obs = 'Esvazia a lixeira só deste disco. Não dá para desfazer.' }) }
    }
    return $out
}

# ------------------------------ Seguranca ----------------------------------
function Status-Protecao {
    try {
        $s = Get-MpComputerStatus
        return [pscustomobject]@{
            Ok      = ($s.AntivirusEnabled -and $s.RealTimeProtectionEnabled)
            Assin   = $s.AntivirusSignatureLastUpdated
            Rapida  = $s.QuickScanEndTime
            Ativas  = @(Get-MpThreat -ErrorAction SilentlyContinue | Where-Object { $_.IsActive }).Count
        }
    } catch { return $null }
}

function Relatorio-Seguranca {
    $o = New-Object System.Collections.Generic.List[string]
    $fd = { param($d) if ($d) { ([datetime]$d).ToString('dd/MM/yyyy HH:mm') } else { 'nunca' } }
    try {
        $s = Get-MpComputerStatus
        $o.Add('=== Windows Defender')
        $o.Add("Antivírus ligado: $($s.AntivirusEnabled) | Proteção em tempo real: $($s.RealTimeProtectionEnabled)")
        $o.Add("Assinaturas: $(& $fd $s.AntivirusSignatureLastUpdated) | Última varredura rápida: $(& $fd $s.QuickScanEndTime) | Última completa: $(& $fd $s.FullScanEndTime)")
    } catch { $o.Add("Defender indisponível: $($_.Exception.Message)") }
    $o.Add(''); $o.Add('=== Ameaças já detectadas')
    $th = @(Get-MpThreat -ErrorAction SilentlyContinue)
    if (-not $th) { $o.Add('Nenhuma.') }
    foreach ($t in $th) { $o.Add("- $($t.ThreatName) | gravidade $($t.SeverityID) | ativa agora: $($t.IsActive)") }
    foreach ($d in Get-MpThreatDetection -ErrorAction SilentlyContinue) {
        $o.Add(("  {0}: {1}" -f (& $fd $d.InitialDetectionTime), (($d.Resources | Select-Object -First 2) -join ' ; ')))
    }
    $o.Add(''); $o.Add('=== Programas que iniciam com o Windows')
    foreach ($k in 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run', 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run', 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run') {
        $p = Get-ItemProperty $k -ErrorAction SilentlyContinue
        if ($p) { $p.PSObject.Properties | Where-Object { $_.Name -notmatch '^PS' } | ForEach-Object { $o.Add("$($_.Name) = $($_.Value)") } }
    }
    Get-ChildItem "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Startup", 'C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Startup' -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ne 'desktop.ini' } | ForEach-Object { $o.Add("[pasta Inicializar] $($_.FullName)") }
    $o.Add(''); $o.Add('=== Tarefas agendadas de terceiros (ativas)')
    Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { $_.TaskPath -notmatch '^\\Microsoft\\' -and $_.State -ne 'Disabled' } | ForEach-Object {
        $a = $_.Actions | Select-Object -First 1
        if ($a.Execute) { $o.Add("$($_.TaskPath)$($_.TaskName) :: $($a.Execute) $($a.Arguments)") }
    }
    $o.Add(''); $o.Add('=== Serviços automáticos fora das pastas padrão')
    Get-CimInstance Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.StartMode -eq 'Auto' -and $_.PathName -notmatch 'Windows\\|Program Files|svchost' } |
        ForEach-Object { $o.Add("$($_.Name) :: $($_.PathName)") }
    $o.Add(''); $o.Add('=== Processos sem assinatura digital ou rodando de pastas suspeitas')
    $n = 0
    Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path } | Sort-Object Path -Unique | ForEach-Object {
        $sg = Get-AuthenticodeSignature $_.Path -ErrorAction SilentlyContinue
        $susp = $_.Path -match '\\Temp\\|\\Downloads\\|\\Users\\Public\\'
        if (($sg.Status -ne 'Valid' -and $_.Path -notmatch '\\WindowsApps\\') -or $susp) { $o.Add("$($sg.Status) | $($_.Name) | $($_.Path)"); $n++ }
    }
    if ($n -eq 0) { $o.Add('Nenhum.') }
    $o.Add(''); $o.Add('=== Arquivo hosts (linhas ativas)')
    $h = @(Get-Content "$env:WINDIR\System32\drivers\etc\hosts" -ErrorAction SilentlyContinue | Where-Object { $_ -notmatch '^\s*#' -and $_.Trim() })
    if (-not $h) { $o.Add('Nenhuma (padrão).') } else { $h | ForEach-Object { $o.Add($_) } }
    $o.Add(''); $o.Add('Dica: o que estiver com "ativa agora: True" ou um processo estranho sem assinatura merece atenção.')
    return ($o -join "`r`n")
}

# ---------------------------- Windows Update -------------------------------
function Info-Windows {
    $os = Get-CimInstance Win32_OperatingSystem
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    return "$($os.Caption -replace '^Microsoft ', '') · versão $($cv.DisplayVersion) · build $($cv.CurrentBuild).$($cv.UBR)"
}

function Buscar-Atualizacoes {
    $o = New-Object System.Collections.Generic.List[string]
    $o.Add('=== Sistema')
    $o.Add((Info-Windows))
    $pend = (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') -or (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending')
    $o.Add("Reinício pendente: $(if ($pend) {'SIM'} else {'não'})")
    $o.Add(''); $o.Add('=== Últimas atualizações instaladas')
    Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 5 | ForEach-Object { $o.Add(("{0}  {1}  {2:dd/MM/yyyy}" -f $_.HotFixID, $_.Description, $_.InstalledOn)) }
    $o.Add(''); $o.Add('=== Atualizações pendentes')
    $s = New-Object -ComObject Microsoft.Update.Session
    $r = $s.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0")
    if ($r.Updates.Count -eq 0) { $o.Add('Nenhuma. O Windows está em dia.') }
    foreach ($u in $r.Updates) {
        $cat = ($u.Categories | ForEach-Object { $_.Name }) -join ', '
        $o.Add(("- {0} | {1:N0} MB | {2}" -f $u.Title, ($u.MaxDownloadSize / 1MB), $cat))
    }
    return ($o -join "`r`n")
}

if ($SemJanela) { return }

# =================================== Janela ===================================
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, Microsoft.VisualBasic
if (-not ('ManutDpi' -as [type])) {
    Add-Type -TypeDefinition 'using System.Runtime.InteropServices; public static class ManutDpi { [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); [DllImport("user32.dll")] public static extern int GetDpiForSystem(); }'
}
try { [void][ManutDpi]::SetProcessDPIAware(); $Escala = [ManutDpi]::GetDpiForSystem() / 96.0 } catch { $Escala = 1.0 }
[System.Windows.Forms.Application]::EnableVisualStyles()

function px([double]$n) { return [int][Math]::Round($n * $Escala) }
function Cor([string]$h) { return [Drawing.ColorTranslator]::FromHtml($h) }
$Paleta = @{
    Fundo = '#F1F5F9'; Lateral = '#0F172A'; LateralHover = '#1E293B'; Acento = '#2563EB'; AcentoHover = '#1D4ED8'
    Texto = '#0F172A'; Suave = '#64748B'; Borda = '#E2E8F0'; Perigo = '#DC2626'; PerigoHover = '#B91C1C'
    Ok = '#16A34A'; Alerta = '#D97706'; Selecao = '#DBEAFE'; Cabecalho = '#F8FAFC'
}
$FonteIcone = 'Segoe MDL2 Assets'
if ((New-Object Drawing.Text.InstalledFontCollection).Families.Name -contains 'Segoe Fluent Icons') { $FonteIcone = 'Segoe Fluent Icons' }
$FonteBase   = New-Object Drawing.Font('Segoe UI', 9.75)
$FonteBotao  = New-Object Drawing.Font('Segoe UI Semibold', 9.75)
$FonteTitulo = New-Object Drawing.Font('Segoe UI Semibold', 20)
$FonteSub    = New-Object Drawing.Font('Segoe UI', 10.5)
$FonteCard   = New-Object Drawing.Font('Segoe UI Semibold', 12)
$FonteMono   = New-Object Drawing.Font('Consolas', 10)

function Caminho-Arredondado([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $d = [Math]::Min($r * 2, [Math]::Min($w, $h))
    if ($d -le 0) { $p.AddRectangle((New-Object Drawing.RectangleF($x, $y, $w, $h))); return $p }
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); return $p
}
function Arredondar($c, $r) { $c.Region = [Drawing.Region]::new((Caminho-Arredondado 0 0 $c.Width $c.Height (px $r))) }

function Novo-Botao([string]$texto, [string]$estilo = 'primario', [int]$largura = 0) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $texto; $b.FlatStyle = 'Flat'; $b.Cursor = 'Hand'; $b.Font = $FonteBotao; $b.UseVisualStyleBackColor = $false
    $b.MinimumSize = New-Object Drawing.Size(0, (px 36)); $b.Height = px 36
    $b.Margin = New-Object Windows.Forms.Padding(0, 0, (px 8), (px 6))
    if ($largura -gt 0) { $b.Width = px $largura } else { $b.AutoSize = $true; $b.Padding = New-Object Windows.Forms.Padding((px 10), 0, (px 10), 0) }
    switch ($estilo) {
        'primario' { $b.BackColor = Cor $Paleta.Acento; $b.ForeColor = [Drawing.Color]::White; $b.FlatAppearance.BorderSize = 0; $b.FlatAppearance.MouseOverBackColor = Cor $Paleta.AcentoHover }
        'perigo'   { $b.BackColor = Cor $Paleta.Perigo; $b.ForeColor = [Drawing.Color]::White; $b.FlatAppearance.BorderSize = 0; $b.FlatAppearance.MouseOverBackColor = Cor $Paleta.PerigoHover }
        default    { $b.BackColor = [Drawing.Color]::White; $b.ForeColor = Cor $Paleta.Texto; $b.FlatAppearance.BorderColor = Cor '#CBD5E1'; $b.FlatAppearance.BorderSize = 1; $b.FlatAppearance.MouseOverBackColor = Cor '#F1F5F9' }
    }
    return $b
}
function Novo-Rotulo([string]$texto, $fonte = $FonteBase, [string]$cor = $Paleta.Texto) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $texto; $l.Font = $fonte; $l.ForeColor = Cor $cor; $l.AutoSize = $true; $l.BackColor = [Drawing.Color]::Transparent
    return $l
}
function Nova-Barra {
    $f = New-Object Windows.Forms.FlowLayoutPanel
    $f.Dock = 'Top'; $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'; $f.WrapContents = $true
    $f.Padding = New-Object Windows.Forms.Padding(0, (px 2), 0, (px 8)); $f.BackColor = [Drawing.Color]::Transparent
    return $f
}
function Alinhar($c) { $c.Margin = New-Object Windows.Forms.Padding(0, (px 9), (px 10), 0); return $c }
function Novo-Cartao {
    $p = New-Object Windows.Forms.Panel
    $p.BackColor = [Drawing.Color]::White; $p.Padding = New-Object Windows.Forms.Padding(1)
    $p.Add_Paint({ param($s, $e) $e.Graphics.DrawRectangle((New-Object Drawing.Pen (Cor '#E2E8F0')), 0, 0, $s.Width - 1, $s.Height - 1) })
    return $p
}
function Nova-Grade {
    $g = New-Object Windows.Forms.DataGridView
    $g.Dock = 'Fill'; $g.BorderStyle = 'None'; $g.BackgroundColor = [Drawing.Color]::White
    $g.AllowUserToAddRows = $false; $g.AllowUserToDeleteRows = $false; $g.AllowUserToResizeRows = $false
    $g.RowHeadersVisible = $false; $g.AutoSizeColumnsMode = 'Fill'; $g.SelectionMode = 'FullRowSelect'; $g.MultiSelect = $true
    $g.EnableHeadersVisualStyles = $false; $g.ColumnHeadersBorderStyle = 'None'; $g.ColumnHeadersHeightSizeMode = 'DisableResizing'
    $g.ColumnHeadersHeight = px 38; $g.CellBorderStyle = 'SingleHorizontal'; $g.GridColor = Cor $Paleta.Borda
    $g.RowTemplate.Height = px 34; $g.Font = $FonteBase
    $g.ColumnHeadersDefaultCellStyle.BackColor = Cor $Paleta.Cabecalho; $g.ColumnHeadersDefaultCellStyle.ForeColor = Cor $Paleta.Suave
    $g.ColumnHeadersDefaultCellStyle.Font = New-Object Drawing.Font('Segoe UI Semibold', 9.25)
    $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Cor $Paleta.Cabecalho
    $g.ColumnHeadersDefaultCellStyle.Padding = New-Object Windows.Forms.Padding((px 6), 0, 0, 0)
    $g.ColumnHeadersDefaultCellStyle.WrapMode = 'False'
    $g.DefaultCellStyle.SelectionBackColor = Cor $Paleta.Selecao; $g.DefaultCellStyle.SelectionForeColor = Cor $Paleta.Texto
    $g.DefaultCellStyle.ForeColor = Cor $Paleta.Texto; $g.DefaultCellStyle.Padding = New-Object Windows.Forms.Padding((px 6), 0, 0, 0)
    return $g
}
function Coluna($g, $nome, $titulo, $peso, $soLeitura = $true, $check = $false) {
    if ($check) { $c = New-Object Windows.Forms.DataGridViewCheckBoxColumn } else { $c = New-Object Windows.Forms.DataGridViewTextBoxColumn }
    $c.Name = $nome; $c.HeaderText = $titulo; $c.FillWeight = $peso; $c.ReadOnly = $soLeitura; $c.SortMode = 'NotSortable'
    [void]$g.Columns.Add($c)
}
function Novo-Texto {
    $t = New-Object Windows.Forms.RichTextBox
    $t.Dock = 'Fill'; $t.ReadOnly = $true; $t.BorderStyle = 'None'; $t.BackColor = [Drawing.Color]::White
    $t.Font = $FonteMono; $t.WordWrap = $false; $t.DetectUrls = $false
    return $t
}
function Mostrar-Relatorio($rtb, [string]$texto) {
    $rtb.Clear()
    foreach ($linha in ($texto -split "`r?`n")) {
        $rtb.SelectionStart = $rtb.TextLength
        if ($linha.StartsWith('=== ')) {
            $rtb.SelectionFont = New-Object Drawing.Font('Segoe UI Semibold', 11.5); $rtb.SelectionColor = Cor $Paleta.Acento
            $rtb.AppendText($linha.Substring(4) + "`n")
        } else {
            $rtb.SelectionFont = $FonteMono
            if ($linha -match 'ativa agora: True|FALHOU|ERRO|REINÍCIO NECESSÁRIO|Reinício pendente: SIM') { $rtb.SelectionColor = Cor $Paleta.Perigo }
            elseif ($linha -match '^(Nenhum|Nenhuma)|O Windows está em dia|: OK$') { $rtb.SelectionColor = Cor $Paleta.Ok }
            else { $rtb.SelectionColor = Cor $Paleta.Texto }
            $rtb.AppendText($linha + "`n")
        }
    }
    $rtb.SelectionStart = 0; $rtb.ScrollToCaret()
}
function Msg($t, $botoes = 'OK', $icone = 'Information') { return [Windows.Forms.MessageBox]::Show($t, 'Manutenção do PC', $botoes, $icone) }

# ------------------------------- Estado ------------------------------------
$script:Ocupado = $false
$script:Navs = @{}
$script:Paginas = @{}
$script:PaginaAtual = ''
$script:Historico = New-Object System.Collections.Generic.Stack[string]
$script:AlvoAtual = ''
$script:ListaDiscos = @()
$script:ModoAnalise = 'nomes'
$cfg = Ler-Config

# ------------------------------- Formulario --------------------------------
$form = New-Object Windows.Forms.Form
$form.Text = 'Manutenção do PC'
$form.ClientSize = New-Object Drawing.Size((px 1240), (px 800))
$form.MinimumSize = New-Object Drawing.Size((px 1150), (px 680))
$form.StartPosition = 'CenterScreen'; $form.BackColor = Cor $Paleta.Fundo; $form.Font = $FonteBase
if (Test-Path $ArqIcone) { try { $form.Icon = New-Object Drawing.Icon($ArqIcone) } catch {} }

$lateral = New-Object Windows.Forms.Panel; $lateral.Dock = 'Left'; $lateral.Width = px 232; $lateral.BackColor = Cor $Paleta.Lateral
$conteudo = New-Object Windows.Forms.Panel; $conteudo.Dock = 'Fill'; $conteudo.BackColor = Cor $Paleta.Fundo
$conteudo.Padding = New-Object Windows.Forms.Padding((px 28), (px 22), (px 28), (px 6))
$form.Controls.Add($conteudo); $form.Controls.Add($lateral); $conteudo.BringToFront()

# Logo e nome
$logo = New-Object Windows.Forms.PictureBox
$logo.Location = New-Object Drawing.Point((px 20), (px 22)); $logo.Size = New-Object Drawing.Size((px 40), (px 40)); $logo.SizeMode = 'Zoom'
if (Test-Path $ArqIcone) { try { $logo.Image = (New-Object Drawing.Icon($ArqIcone, 64, 64)).ToBitmap() } catch {} }
$lblApp = Novo-Rotulo 'Manutenção do PC' (New-Object Drawing.Font('Segoe UI Semibold', 11.5)) '#F8FAFC'
$lblApp.Location = New-Object Drawing.Point((px 68), (px 22))
$lblVer = Novo-Rotulo "versão $Versao" (New-Object Drawing.Font('Segoe UI', 8.75)) '#94A3B8'
$lblVer.Location = New-Object Drawing.Point((px 69), (px 44))
$lateral.Controls.AddRange(@($logo, $lblApp, $lblVer))

function Estilo-Nav($p, [string]$modo) {
    switch ($modo) {
        'sel'   { $p.BackColor = Cor $Paleta.Acento; $fg = '#FFFFFF'; $fi = '#FFFFFF' }
        'hover' { $p.BackColor = Cor $Paleta.LateralHover; $fg = '#F8FAFC'; $fi = '#CBD5E1' }
        default { $p.BackColor = Cor $Paleta.Lateral; $fg = '#CBD5E1'; $fi = '#94A3B8' }
    }
    $p.Controls[0].ForeColor = Cor $fi; $p.Controls[1].ForeColor = Cor $fg
}
function Novo-Nav([int]$glyph, [string]$texto, [string]$pagina, [int]$y) {
    $p = New-Object Windows.Forms.Panel
    $p.Location = New-Object Drawing.Point((px 12), (px $y)); $p.Size = New-Object Drawing.Size((px 208), (px 44)); $p.Cursor = 'Hand'; $p.Tag = $pagina
    $g = New-Object Windows.Forms.Label; $g.Text = [string][char]$glyph; $g.Font = New-Object Drawing.Font($FonteIcone, 13)
    $g.Location = New-Object Drawing.Point((px 14), (px 11)); $g.Size = New-Object Drawing.Size((px 28), (px 24)); $g.Tag = $pagina; $g.BackColor = [Drawing.Color]::Transparent
    $t = New-Object Windows.Forms.Label; $t.Text = $texto; $t.Font = New-Object Drawing.Font('Segoe UI', 10.5)
    $t.Location = New-Object Drawing.Point((px 48), (px 11)); $t.Size = New-Object Drawing.Size((px 152), (px 24)); $t.Tag = $pagina; $t.BackColor = [Drawing.Color]::Transparent
    $p.Controls.Add($g); $p.Controls.Add($t)
    foreach ($c in @($p, $g, $t)) {
        $c.Add_Click({ Mostrar-Pagina $this.Tag })
        $c.Add_MouseEnter({ $n = $script:Navs[$this.Tag]; if ($script:PaginaAtual -ne $this.Tag) { Estilo-Nav $n 'hover' } })
        $c.Add_MouseLeave({ $n = $script:Navs[$this.Tag]; if ($script:PaginaAtual -ne $this.Tag) { Estilo-Nav $n 'normal' } })
    }
    $lateral.Controls.Add($p); Arredondar $p 8; Estilo-Nav $p 'normal'
    $script:Navs[$pagina] = $p
}
Novo-Nav 0xE80F 'Início'            'inicio'     96
Novo-Nav 0xEDA2 'Analisar disco'    'analisar'   144
Novo-Nav 0xE74D 'Limpar disco'      'limpar'     192
Novo-Nav 0xE8B7 'Organizar pastas'  'organizar'  240
Novo-Nav 0xEA18 'Segurança'         'seguranca'  288
Novo-Nav 0xE895 'Atualizar Windows' 'atualizar'  336
Novo-Nav 0xE946 'Sobre'             'sobre'      384

$lblPriv = Novo-Rotulo "Tudo roda no seu PC.`nNada é enviado para a internet." (New-Object Drawing.Font('Segoe UI', 8.5)) '#64748B'
$lblPriv.Location = New-Object Drawing.Point((px 24), (px 450))
$lateral.Controls.Add($lblPriv)

# Barra de status
$barraStatus = New-Object Windows.Forms.Panel; $barraStatus.Dock = 'Bottom'; $barraStatus.Height = px 30
$lblStatus = Novo-Rotulo 'Pronto.' $FonteBase $Paleta.Suave; $lblStatus.AutoSize = $false; $lblStatus.Dock = 'Fill'; $lblStatus.TextAlign = 'MiddleLeft'
$progresso = New-Object Windows.Forms.ProgressBar; $progresso.Dock = 'Right'; $progresso.Width = px 160; $progresso.Style = 'Marquee'; $progresso.MarqueeAnimationSpeed = 25; $progresso.Visible = $false
$barraStatus.Controls.Add($lblStatus); $barraStatus.Controls.Add($progresso); $lblStatus.BringToFront()
$conteudo.Controls.Add($barraStatus)

function Status($t) { $lblStatus.Text = $t }
function Ocupar($t) { $script:Ocupado = $true; $lblStatus.Text = $t; $progresso.Visible = $true; $form.UseWaitCursor = $true; [Windows.Forms.Application]::DoEvents() }
function Liberar($t) { $script:Ocupado = $false; $lblStatus.Text = $t; $progresso.Visible = $false; $form.UseWaitCursor = $false }
function Esperando { if ($script:Ocupado) { [void](Msg 'Espere a tarefa atual terminar.'); return $true }; return $false }

# Roda uma funcao deste script em segundo plano sem travar a janela
function Executar-Async([string]$comando, [object[]]$argumentos = @()) {
    $ps = [powershell]::Create()
    $cam = $ScriptPath.Replace("'", "''")
    [void]$ps.AddScript("param(`$a) . '$cam' -SemJanela; $comando")
    [void]$ps.AddArgument($argumentos)
    $h = $ps.BeginInvoke()
    while (-not $h.IsCompleted) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }
    $script:ErroAsync = ''
    try { $r = $ps.EndInvoke($h) } catch { $r = $null; $script:ErroAsync = $_.Exception.Message }
    if (-not $script:ErroAsync -and $ps.Streams.Error.Count -gt 0 -and -not $r) { $script:ErroAsync = $ps.Streams.Error[0].ToString() }
    $ps.Dispose()
    return $r
}

# --------------------------------- Paginas ---------------------------------
function Nova-Pagina([string]$chave, [string]$titulo, [string]$subtitulo) {
    $pg = New-Object Windows.Forms.Panel; $pg.Dock = 'Fill'; $pg.Visible = $false; $pg.BackColor = Cor $Paleta.Fundo
    $cab = New-Object Windows.Forms.Panel; $cab.Dock = 'Top'; $cab.Height = px 78
    $t = Novo-Rotulo $titulo $FonteTitulo $Paleta.Texto; $t.Location = New-Object Drawing.Point(0, 0)
    $s = Novo-Rotulo $subtitulo $FonteSub $Paleta.Suave; $s.Location = New-Object Drawing.Point((px 2), (px 44))
    $cab.Controls.AddRange(@($t, $s))
    $corpo = New-Object Windows.Forms.Panel; $corpo.Dock = 'Fill'
    $pg.Controls.Add($corpo); $pg.Controls.Add($cab)
    $conteudo.Controls.Add($pg)
    $script:Paginas[$chave] = $pg
    return $corpo
}
function Mostrar-Pagina([string]$chave) {
    foreach ($k in $script:Paginas.Keys) { $script:Paginas[$k].Visible = ($k -eq $chave) }
    $script:Paginas[$chave].BringToFront()
    $script:PaginaAtual = $chave
    foreach ($k in $script:Navs.Keys) { Estilo-Nav $script:Navs[$k] $(if ($k -eq $chave) { 'sel' } else { 'normal' }) }
}

function Texto-Disco($d) {
    $nome = if ($d.Rotulo) { $d.Rotulo } elseif ($d.Sistema) { 'Sistema' } else { 'Disco local' }
    return "$($d.Letra)  $nome — $(Fmt $d.Livre) livres de $(Fmt $d.Total)"
}
function Preencher-Discos($combo) {
    $combo.Items.Clear()
    foreach ($d in $script:ListaDiscos) { [void]$combo.Items.Add((Texto-Disco $d)) }
    if ($combo.Items.Count -gt 0) { $combo.SelectedIndex = 0 }
}
function Novo-Combo([int]$largura) {
    $cb = New-Object Windows.Forms.ComboBox; $cb.DropDownStyle = 'DropDownList'; $cb.Width = px $largura; $cb.Font = $FonteBase
    $cb.FlatStyle = 'Flat'; $cb.Margin = New-Object Windows.Forms.Padding(0, (px 6), (px 8), 0)
    return $cb
}

# ============================== Pagina: Inicio ================================
$corpoInicio = Nova-Pagina 'inicio' 'Início' 'Visão geral dos seus discos e do sistema'
$fluxoInicio = New-Object Windows.Forms.Panel; $fluxoInicio.Dock = 'Fill'; $fluxoInicio.AutoScroll = $true; $fluxoInicio.BackColor = Cor $Paleta.Fundo
$corpoInicio.Controls.Add($fluxoInicio)
$script:ItensInicio = New-Object System.Collections.Generic.List[object]

# Posiciona secoes e cartoes em linhas, conforme a largura da janela
function Layout-Inicio {
    $larg = $fluxoInicio.ClientSize.Width - (px 4); $gap = px 16
    $x = 0; $y = - $fluxoInicio.VerticalScroll.Value; $alturaLinha = 0
    foreach ($ctl in $script:ItensInicio) {
        if ($ctl -is [Windows.Forms.Label]) {
            if ($x -gt 0) { $y += $alturaLinha + $gap; $x = 0 }
            $ctl.Location = New-Object Drawing.Point(0, ($y + (px 4))); $y += $ctl.Height + (px 14); $alturaLinha = 0
        } else {
            if ($x -gt 0 -and ($x + $ctl.Width) -gt $larg) { $y += $alturaLinha + $gap; $x = 0 }
            $ctl.Location = New-Object Drawing.Point($x, $y); $x += $ctl.Width + $gap; $alturaLinha = [Math]::Max($alturaLinha, $ctl.Height)
        }
    }
}
$fluxoInicio.Add_Resize({ Layout-Inicio })

function Registrar-Inicio($ctl) { $script:ItensInicio.Add($ctl); $fluxoInicio.Controls.Add($ctl) }
function Cor-Uso([double]$pct) { if ($pct -ge 0.9) { return $Paleta.Perigo } elseif ($pct -ge 0.75) { return $Paleta.Alerta } else { return $Paleta.Acento } }
function Nova-Secao([string]$texto) {
    $l = Novo-Rotulo $texto (New-Object Drawing.Font('Segoe UI Semibold', 11)) $Paleta.Suave
    Registrar-Inicio $l
}
function Novo-CartaoInicio([int]$glyph, [string]$titulo, [string]$sub) {
    $c = Novo-Cartao; $c.Size = New-Object Drawing.Size((px 330), (px 186)); $c.Margin = New-Object Windows.Forms.Padding(0, 0, (px 16), (px 16))
    $ic = New-Object Windows.Forms.Label; $ic.Text = [string][char]$glyph; $ic.Font = New-Object Drawing.Font($FonteIcone, 20); $ic.ForeColor = Cor $Paleta.Acento
    $ic.Location = New-Object Drawing.Point((px 18), (px 18)); $ic.Size = New-Object Drawing.Size((px 36), (px 36))
    $t = Novo-Rotulo $titulo $FonteCard; $t.Location = New-Object Drawing.Point((px 62), (px 16))
    $s = Novo-Rotulo $sub (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $s.Location = New-Object Drawing.Point((px 63), (px 41))
    $c.Controls.AddRange(@($ic, $t, $s))
    return $c
}

function Atualizar-Inicio {
    $fluxoInicio.SuspendLayout()
    $fluxoInicio.Controls.Clear(); $script:ItensInicio.Clear()
    $script:ListaDiscos = @(Discos)
    Nova-Secao 'Discos'
    foreach ($d in $script:ListaDiscos) {
        $usado = $d.Total - $d.Livre; $pct = if ($d.Total -gt 0) { $usado / $d.Total } else { 0 }
        $nome = if ($d.Rotulo) { $d.Rotulo } elseif ($d.Sistema) { 'Sistema' } else { 'Disco local' }
        $sub = @($(if ($d.Sistema) { 'Windows' } else { $d.Tipo }), $d.Formato) -join ' · '
        $c = Novo-CartaoInicio 0xEDA2 "$($d.Letra)  $nome" $sub
        $barra = New-Object Windows.Forms.Panel; $barra.Location = New-Object Drawing.Point((px 18), (px 70)); $barra.Size = New-Object Drawing.Size((px 292), (px 10)); $barra.Tag = $pct
        $barra.Add_Paint({ param($s, $e)
            $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'; $p = [double]$s.Tag
            $g.FillPath((New-Object Drawing.SolidBrush (Cor '#E2E8F0')), (Caminho-Arredondado 0 0 ($s.Width - 1) ($s.Height - 1) 5))
            $w = [Math]::Max(($s.Height), [int](($s.Width - 1) * $p))
            $g.FillPath((New-Object Drawing.SolidBrush (Cor (Cor-Uso $p))), (Caminho-Arredondado 0 0 $w ($s.Height - 1) 5))
        })
        $l1 = Novo-Rotulo ("{0} usados de {1}  ({2:P0})" -f (Fmt $usado), (Fmt $d.Total), $pct) $FonteBase $Paleta.Texto; $l1.Location = New-Object Drawing.Point((px 18), (px 88))
        $l2 = Novo-Rotulo ("{0} livres" -f (Fmt $d.Livre)) (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $l2.Location = New-Object Drawing.Point((px 18), (px 108))
        $bA = Novo-Botao 'Analisar' 'primario' 140; $bA.Location = New-Object Drawing.Point((px 18), (px 136)); $bA.Tag = $d.Raiz
        $bL = Novo-Botao 'Limpar' 'secundario' 140; $bL.Location = New-Object Drawing.Point((px 168), (px 136)); $bL.Tag = $d.Letra
        $bA.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'analisar'; Selecionar-Combo $cbDisco $this.Tag; Iniciar-Analise $this.Tag $true })
        $bL.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'limpar'; Selecionar-Combo $cbLimpDisco $this.Tag; Analisar-Limpeza })
        $c.Controls.AddRange(@($barra, $l1, $l2, $bA, $bL))
        Registrar-Inicio $c
    }

    Nova-Secao 'Sistema'
    $st = Status-Protecao
    if ($st -and $st.Ok -and $st.Ativas -eq 0) { $tx = 'Defender ligado, nenhuma ameaça ativa'; $cor = $Paleta.Ok }
    elseif ($st -and $st.Ativas -gt 0) { $tx = "$($st.Ativas) ameaça(s) ativa(s)!"; $cor = $Paleta.Perigo }
    elseif ($st) { $tx = 'Proteção em tempo real desligada'; $cor = $Paleta.Alerta }
    else { $tx = 'Não foi possível ler o Defender'; $cor = $Paleta.Alerta }
    $cS = Novo-CartaoInicio 0xEA18 'Proteção' 'Windows Defender'
    $ls = Novo-Rotulo $tx $FonteBotao $cor; $ls.Location = New-Object Drawing.Point((px 18), (px 78))
    $ultima = if ($st -and $st.Rapida) { ([datetime]$st.Rapida).ToString('dd/MM/yyyy HH:mm') } else { 'nunca' }
    $ls2 = Novo-Rotulo "Última varredura rápida: $ultima" (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $ls2.Location = New-Object Drawing.Point((px 18), (px 102))
    $bS = Novo-Botao 'Verificar segurança' 'secundario' 180; $bS.Location = New-Object Drawing.Point((px 18), (px 136))
    $bS.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'seguranca'; Rodar-Seguranca $false })
    $cS.Controls.AddRange(@($ls, $ls2, $bS)); Registrar-Inicio $cS

    $cW = Novo-CartaoInicio 0xE895 'Windows' 'Sistema operacional'
    $lw = Novo-Rotulo (Info-Windows) (New-Object Drawing.Font('Segoe UI', 9.25)) $Paleta.Texto; $lw.MaximumSize = New-Object Drawing.Size((px 296), 0); $lw.Location = New-Object Drawing.Point((px 18), (px 78))
    $bW = Novo-Botao 'Procurar atualizações' 'secundario' 190; $bW.Location = New-Object Drawing.Point((px 18), (px 136))
    $bW.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'atualizar'; Rodar-Busca })
    $cW.Controls.AddRange(@($lw, $bW)); Registrar-Inicio $cW

    $cO = Novo-CartaoInicio 0xE8B7 'Organizar' 'Pastas e arquivos'
    $lo = Novo-Rotulo "Agrupe arquivos de qualquer disco por`nnome (clientes, projetos) ou por tipo." (New-Object Drawing.Font('Segoe UI', 9.25)) $Paleta.Texto; $lo.Location = New-Object Drawing.Point((px 18), (px 78))
    $bO = Novo-Botao 'Organizar pastas' 'secundario' 170; $bO.Location = New-Object Drawing.Point((px 18), (px 136))
    $bO.Add_Click({ Mostrar-Pagina 'organizar' })
    $cO.Controls.AddRange(@($lo, $bO)); Registrar-Inicio $cO

    foreach ($ctl in $script:ItensInicio) { if ($ctl -is [Windows.Forms.Panel]) { Arredondar $ctl 10 } }
    $fluxoInicio.ResumeLayout()
    Layout-Inicio
}
function Selecionar-Combo($combo, [string]$letraOuRaiz) {
    for ($i = 0; $i -lt $script:ListaDiscos.Count; $i++) {
        if ($script:ListaDiscos[$i].Raiz -eq $letraOuRaiz -or $script:ListaDiscos[$i].Letra -eq $letraOuRaiz) { $combo.SelectedIndex = $i; return }
    }
}

# ============================ Pagina: Analisar ================================
$corpoAnal = Nova-Pagina 'analisar' 'Analisar disco' 'Descubra o que ocupa espaço, arquivos duplicados e compactados já extraídos — em qualquer disco ou pasta'
$barAnal = Nova-Barra
$cbDisco = Novo-Combo 330
$btnAnalisar = Novo-Botao 'Analisar' 'primario'
$btnPasta = Novo-Botao 'Escolher pasta…' 'secundario'
$btnVoltar = Novo-Botao '← Voltar' 'secundario'; $btnVoltar.Enabled = $false
$btnCancelar = Novo-Botao 'Cancelar' 'secundario'; $btnCancelar.Enabled = $false
$chkDup = New-Object Windows.Forms.CheckBox; $chkDup.Text = 'Procurar duplicados (arquivos de 50 MB ou mais)'; $chkDup.AutoSize = $true; $chkDup.Checked = $true
[void](Alinhar $chkDup)
$barAnal.Controls.AddRange(@($cbDisco, $btnAnalisar, $btnPasta, $btnVoltar, $btnCancelar, $chkDup))

$barInfo = Nova-Barra
$lblLocal = Novo-Rotulo 'Escolha um disco ou uma pasta e clique em Analisar.' $FonteBotao $Paleta.Texto; [void](Alinhar $lblLocal)
$lblResumo = Novo-Rotulo '' $FonteBase $Paleta.Suave; [void](Alinhar $lblResumo)
$barInfo.Controls.AddRange(@($lblLocal, $lblResumo))

$barAbas = Nova-Barra
$script:AbasAnal = @{}
function Nova-Aba([string]$chave, [string]$texto) {
    $b = Novo-Botao $texto 'secundario'; $b.Tag = $chave
    $b.Add_Click({ Mostrar-Aba $this.Tag })
    $barAbas.Controls.Add($b); $script:AbasAnal[$chave] = @{ Botao = $b; Texto = $texto }
}
Nova-Aba 'pastas' 'Maiores pastas'
Nova-Aba 'arquivos' 'Maiores arquivos'
Nova-Aba 'dups' 'Duplicados'
Nova-Aba 'extr' 'Compactados extraídos'
$sep = New-Object Windows.Forms.Label; $sep.Width = px 6; $sep.Height = px 10; $barAbas.Controls.Add($sep)
$btnAbrirLocal = Novo-Botao 'Abrir local' 'secundario'
$btnMarcarExtras = Novo-Botao 'Selecionar cópias extras' 'secundario'; $btnMarcarExtras.Visible = $false
$btnLixAnal = Novo-Botao 'Enviar à lixeira' 'perigo'
$barAbas.Controls.AddRange(@($btnAbrirLocal, $btnMarcarExtras, $btnLixAnal))

$cartAnal = Novo-Cartao; $cartAnal.Dock = 'Fill'
$gPastas = Nova-Grade; Coluna $gPastas 'Nome' 'Pasta' 34; Coluna $gPastas 'Tam' 'Tamanho' 11; Coluna $gPastas 'Uso' 'Uso do total' 22; Coluna $gPastas 'Qtd' 'Arquivos' 10; Coluna $gPastas 'Data' 'Modificada' 13; Coluna $gPastas 'Caminho' 'Caminho' 1
$gArqs = Nova-Grade; Coluna $gArqs 'Nome' 'Arquivo' 30; Coluna $gArqs 'Tam' 'Tamanho' 10; Coluna $gArqs 'Pasta' 'Pasta' 45; Coluna $gArqs 'Data' 'Modificado' 13; Coluna $gArqs 'Caminho' 'Caminho' 1
$gDups = Nova-Grade; Coluna $gDups 'Grupo' 'Grupo' 7; Coluna $gDups 'Nome' 'Arquivo' 26; Coluna $gDups 'Tam' 'Tamanho' 10; Coluna $gDups 'Pasta' 'Pasta' 44; Coluna $gDups 'Data' 'Modificado' 13; Coluna $gDups 'Caminho' 'Caminho' 1
$gExtr = Nova-Grade; Coluna $gExtr 'Nome' 'Compactado' 30; Coluna $gExtr 'Tam' 'Tamanho' 10; Coluna $gExtr 'Pasta' 'Pasta (a extraída de mesmo nome está ao lado)' 45; Coluna $gExtr 'Data' 'Modificado' 13; Coluna $gExtr 'Caminho' 'Caminho' 1
$script:GradesAnal = @{ pastas = $gPastas; arquivos = $gArqs; dups = $gDups; extr = $gExtr }
foreach ($g in $script:GradesAnal.Values) { $g.Columns['Caminho'].Visible = $false; $g.ReadOnly = $true; $g.Visible = $false; $cartAnal.Controls.Add($g) }

$corpoAnal.Controls.Add($cartAnal); $corpoAnal.Controls.Add($barAbas); $corpoAnal.Controls.Add($barInfo); $corpoAnal.Controls.Add($barAnal)

$gPastas.Add_CellPainting({ param($s, $e)
    if ($e.RowIndex -lt 0 -or $s.Columns[$e.ColumnIndex].Name -ne 'Uso') { return }
    $e.PaintBackground($e.CellBounds, $true)
    $pct = [double]$e.Value; $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'
    $b = $e.CellBounds; $x = $b.X + (px 8); $w = $b.Width - (px 64); $h = px 8; $y = $b.Y + [int](($b.Height - $h) / 2)
    if ($w -gt 10) {
        $g.FillPath((New-Object Drawing.SolidBrush (Cor '#E2E8F0')), (Caminho-Arredondado $x $y $w $h 4))
        $g.FillPath((New-Object Drawing.SolidBrush (Cor $Paleta.Acento)), (Caminho-Arredondado $x $y ([Math]::Max($h, [int]($w * $pct))) $h 4))
    }
    $txt = '{0:N1}%' -f ($pct * 100)
    [Windows.Forms.TextRenderer]::DrawText($g, $txt, $s.Font, (New-Object Drawing.Rectangle(($b.Right - (px 54)), $b.Y, (px 52), $b.Height)), (Cor $Paleta.Suave), ([Windows.Forms.TextFormatFlags]'Right, VerticalCenter'))
    $e.Handled = $true
})
$gPastas.Add_CellDoubleClick({ param($s, $e)
    if ($e.RowIndex -lt 0 -or $script:Ocupado) { return }
    $row = $s.Rows[$e.RowIndex]
    if ([string]$row.Cells['Nome'].Value -like '(arquivos soltos*') { return }
    $script:Historico.Push($script:AlvoAtual)
    Iniciar-Analise ([string]$row.Cells['Caminho'].Value) $false
})

function Mostrar-Aba([string]$chave) {
    foreach ($k in $script:AbasAnal.Keys) {
        $b = $script:AbasAnal[$k].Botao
        if ($k -eq $chave) { $b.BackColor = Cor $Paleta.Texto; $b.ForeColor = [Drawing.Color]::White; $b.FlatAppearance.BorderColor = Cor $Paleta.Texto; $b.FlatAppearance.MouseOverBackColor = Cor '#334155' }
        else { $b.BackColor = [Drawing.Color]::White; $b.ForeColor = Cor $Paleta.Texto; $b.FlatAppearance.BorderColor = Cor '#CBD5E1'; $b.FlatAppearance.MouseOverBackColor = Cor '#F1F5F9' }
        $script:GradesAnal[$k].Visible = ($k -eq $chave)
    }
    $script:AbaAtual = $chave
    $btnMarcarExtras.Visible = ($chave -eq 'dups')
}
Mostrar-Aba 'pastas'

function Iniciar-Analise([string]$caminho, [bool]$limparHistorico) {
    if ($script:Ocupado) { return }
    if (-not (Test-Path -LiteralPath $caminho)) { [void](Msg "Não encontrei: $caminho" 'OK' 'Warning'); return }
    if ($limparHistorico) { $script:Historico.Clear() }
    $script:AlvoAtual = $caminho
    Ocupar "Analisando $caminho ..."
    $btnCancelar.Enabled = $true; $btnAnalisar.Enabled = $false; $btnVoltar.Enabled = $false
    $lblLocal.Text = $caminho; $lblResumo.Text = ''
    foreach ($g in $script:GradesAnal.Values) { $g.Rows.Clear() }
    $t = [ManutScan]::Start($caminho, 300, $chkDup.Checked, 50MB)
    while (-not $t.IsCompleted) {
        $lblResumo.Text = ('{0}: {1:N0} arquivos · {2}' -f [ManutScan]::Phase, [ManutScan]::Progress, (Encurtar ([ManutScan]::Current) 60))
        [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 60
    }
    $r = $t.Result
    $gPastas.SuspendLayout()
    foreach ($e in $r.Folders) {
        $pct = if ($r.Total -gt 0) { $e.Size / $r.Total } else { 0 }
        $data = if ($e.Modified.Year -gt 1900) { $e.Modified.ToString('dd/MM/yyyy') } else { '' }
        $i = $gPastas.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), [double]$pct, ('{0:N0}' -f $e.Files), $data, $e.Path)); $gPastas.Rows[$i].Tag = $e.Size
    }
    $gPastas.ResumeLayout()
    foreach ($e in $r.TopFiles) { $i = $gArqs.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('dd/MM/yyyy'), $e.Path)); $gArqs.Rows[$i].Tag = $e.Size }
    $extraDup = 0; $ultimoGrupo = -1
    foreach ($e in $r.Duplicates) {
        $i = $gDups.Rows.Add([object[]]@($e.Group, $e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('dd/MM/yyyy'), $e.Path)); $gDups.Rows[$i].Tag = $e.Size
        if ($e.Group % 2 -eq 0) { $gDups.Rows[$i].DefaultCellStyle.BackColor = Cor $Paleta.Cabecalho }
        if ($e.Group -eq $ultimoGrupo) { $extraDup += $e.Size }; $ultimoGrupo = $e.Group
    }
    $extraExtr = 0
    foreach ($e in $r.Extracted) { $i = $gExtr.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('dd/MM/yyyy'), $e.Path)); $gExtr.Rows[$i].Tag = $e.Size; $extraExtr += $e.Size }
    $grupos = ($r.Duplicates | ForEach-Object { $_.Group } | Sort-Object -Unique).Count
    $script:AbasAnal['dups'].Botao.Text = "Duplicados ($grupos)"
    $script:AbasAnal['extr'].Botao.Text = "Compactados extraídos ($($r.Extracted.Count))"
    $script:AbasAnal['pastas'].Botao.Text = "Maiores pastas ($($r.Folders.Count))"
    $resumo = ('{0} em {1:N0} arquivos' -f (Fmt $r.Total), $r.FileCount)
    if ($r.Errors -gt 0) { $resumo += " · $($r.Errors) pastas sem permissão foram puladas" }
    if ($extraDup -gt 0) { $resumo += " · duplicados ocupam $(Fmt $extraDup) a mais" }
    if ($extraExtr -gt 0) { $resumo += " · compactados já extraídos: $(Fmt $extraExtr)" }
    if ($r.Cancelled) { $resumo = 'CANCELADO (resultado parcial) · ' + $resumo }
    if ($r.Error) { $resumo = "Erro: $($r.Error)" }
    $lblResumo.Text = $resumo
    $btnCancelar.Enabled = $false; $btnAnalisar.Enabled = $true; $btnVoltar.Enabled = ($script:Historico.Count -gt 0)
    Liberar 'Análise concluída. Dê dois cliques numa pasta para ver o que tem dentro.'
}

$btnAnalisar.Add_Click({ if ($cbDisco.SelectedIndex -ge 0) { Iniciar-Analise $script:ListaDiscos[$cbDisco.SelectedIndex].Raiz $true } })
$btnPasta.Add_Click({
    if (Esperando) { return }
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = 'Escolha a pasta para analisar'; $dlg.ShowNewFolderButton = $false
    if ($dlg.ShowDialog() -eq 'OK') { Iniciar-Analise $dlg.SelectedPath $true }
})
$btnVoltar.Add_Click({ if ($script:Historico.Count -gt 0) { Iniciar-Analise ($script:Historico.Pop()) $false } })
$btnCancelar.Add_Click({ [ManutScan]::Cancel(); Status 'Cancelando...' })

function Selecionados-Anal {
    $g = $script:GradesAnal[$script:AbaAtual]
    return @($g.SelectedRows | Where-Object { [string]$_.Cells['Nome'].Value -notlike '(arquivos soltos*' })
}
$btnAbrirLocal.Add_Click({
    $rows = Selecionados-Anal
    if (-not $rows) { [void](Msg 'Selecione uma linha.'); return }
    $p = [string]$rows[0].Cells['Caminho'].Value
    Start-Process explorer.exe -ArgumentList "/select,`"$p`""
})
$btnMarcarExtras.Add_Click({
    $gDups.ClearSelection(); $ultimo = -1
    foreach ($row in $gDups.Rows) { $grp = [int]$row.Cells['Grupo'].Value; if ($grp -eq $ultimo) { $row.Selected = $true }; $ultimo = $grp }
    Status 'Selecionadas as cópias extras (fica a primeira de cada grupo). Confira antes de mandar para a lixeira.'
})

function Protegido([string]$p) {
    $p = $p.TrimEnd('\')
    $bloq = @($env:WINDIR, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData, (Split-Path $env:USERPROFILE), $env:USERPROFILE) | Where-Object { $_ }
    if ($p.Length -le 3) { return $true }
    if ($p -like "$env:WINDIR*") { return $true }
    foreach ($b in $bloq) { if ($p -eq $b.TrimEnd('\')) { return $true } }
    return $false
}
$btnLixAnal.Add_Click({
    if (Esperando) { return }
    $rows = Selecionados-Anal
    if (-not $rows) { [void](Msg 'Selecione as linhas que quer mandar para a lixeira (Ctrl ou Shift para várias).'); return }
    $prot = @($rows | Where-Object { Protegido ([string]$_.Cells['Caminho'].Value) })
    if ($prot) { [void](Msg "Por segurança não apago pastas do sistema ou a raiz do disco:`n$(($prot | ForEach-Object { $_.Cells['Caminho'].Value }) -join "`n")" 'OK' 'Warning'); return }
    $tot = 0; foreach ($r in $rows) { $tot += [double]$r.Tag }
    $lista = ($rows | Select-Object -First 8 | ForEach-Object { '• ' + $_.Cells['Caminho'].Value }) -join "`n"
    if ($rows.Count -gt 8) { $lista += "`n… e mais $($rows.Count - 8)" }
    if ((Msg "Mandar $($rows.Count) item(ns), $(Fmt $tot), para a lixeira?`n`n$lista" 'YesNo' 'Warning') -ne 'Yes') { return }
    Ocupar 'Mandando para a lixeira...'; $ok = 0; $g = $script:GradesAnal[$script:AbaAtual]
    foreach ($r in $rows) {
        $p = [string]$r.Cells['Caminho'].Value
        try {
            if (Test-Path -LiteralPath $p -PathType Container) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($p, 'OnlyErrorDialogs', 'SendToRecycleBin') }
            else { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($p, 'OnlyErrorDialogs', 'SendToRecycleBin') }
            $g.Rows.Remove($r); $ok++
        } catch { [void](Msg "Não consegui mandar para a lixeira:`n$p`n$($_.Exception.Message)" 'OK' 'Error') }
    }
    Liberar "$ok item(ns) enviados para a lixeira (dá para restaurar por lá)."
})

# ============================== Pagina: Limpar ================================
$corpoLimp = Nova-Pagina 'limpar' 'Limpar disco' 'Apague caches, temporários e a lixeira com segurança — escolha o disco'
$barLimp = Nova-Barra
$cbLimpDisco = Novo-Combo 330
$btnAnalLimp = Novo-Botao 'Procurar o que limpar' 'primario'
$btnMarcarTudo = Novo-Botao 'Marcar tudo' 'secundario'
$btnLimpar = Novo-Botao 'Apagar marcados' 'perigo'
$lblLivre = Novo-Rotulo '' $FonteBotao $Paleta.Texto; [void](Alinhar $lblLivre)
$barLimp.Controls.AddRange(@($cbLimpDisco, $btnAnalLimp, $btnMarcarTudo, $btnLimpar, $lblLivre))
$barLimpInfo = Nova-Barra
$lblLimpInfo = Novo-Rotulo 'Caches e temporários aparecem no disco do Windows. A lixeira aparece em qualquer disco. Para achar arquivos grandes e duplicados, use "Analisar disco".' $FonteBase $Paleta.Suave
[void](Alinhar $lblLimpInfo); $barLimpInfo.Controls.Add($lblLimpInfo)
$cartLimp = Novo-Cartao; $cartLimp.Dock = 'Fill'
$gLimp = Nova-Grade; Coluna $gLimp 'Limpar' '' 5 $false $true; Coluna $gLimp 'Item' 'Item' 38; Coluna $gLimp 'Tam' 'Tamanho' 10; Coluna $gLimp 'Obs' 'Observação' 47
$gLimp.MultiSelect = $false
$cartLimp.Controls.Add($gLimp)
$corpoLimp.Controls.Add($cartLimp); $corpoLimp.Controls.Add($barLimpInfo); $corpoLimp.Controls.Add($barLimp)

function Letra-Limp { if ($cbLimpDisco.SelectedIndex -ge 0) { return $script:ListaDiscos[$cbLimpDisco.SelectedIndex].Letra } else { return $env:SystemDrive } }
function Atualizar-Livre { $l = Letra-Limp; $d = [IO.DriveInfo]::new($l); $lblLivre.Text = "Livre em $l  $(Fmt $d.AvailableFreeSpace)" }
function Analisar-Limpeza {
    if (Esperando) { return }
    $l = Letra-Limp
    Ocupar "Medindo o que dá para limpar em $l (pode levar um minuto)..."
    $gLimp.Rows.Clear()
    $itens = @(Executar-Async 'Itens-Limpeza $a[0]' @($l))
    foreach ($i in ($itens | Where-Object { $_ } | Sort-Object Bytes -Descending)) {
        $idx = $gLimp.Rows.Add([object[]]@($false, $i.Item, (Fmt $i.Bytes), $i.Obs)); $gLimp.Rows[$idx].Tag = $i
    }
    Atualizar-Livre
    $tot = ($itens | Where-Object { $_ } | Measure-Object Bytes -Sum).Sum
    if ($script:ErroAsync) { Liberar "Erro: $script:ErroAsync" }
    elseif ($gLimp.Rows.Count -eq 0) { Liberar "Nada relevante para limpar em $l." }
    else { Liberar "$($gLimp.Rows.Count) itens, $(Fmt $tot) no total. Marque o que quer apagar." }
}
$btnAnalLimp.Add_Click({ Analisar-Limpeza })
$cbLimpDisco.Add_SelectedIndexChanged({ $gLimp.Rows.Clear(); Atualizar-Livre })
$btnMarcarTudo.Add_Click({ foreach ($r in $gLimp.Rows) { $r.Cells['Limpar'].Value = $true } })
$btnLimpar.Add_Click({
    if (Esperando) { return }
    $gLimp.EndEdit()
    $rows = @($gLimp.Rows | Where-Object { $_.Cells['Limpar'].Value -eq $true })
    if (-not $rows) { [void](Msg 'Marque pelo menos um item.'); return }
    $tot = 0; foreach ($r in $rows) { $tot += $r.Tag.Bytes }
    $abertos = @(Get-Process -Name opera, chrome, msedge, firefox, studio64 -ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Sort-Object -Unique)
    $aviso = ''; if ($abertos) { $aviso = "`n`nEstão abertos: $($abertos -join ', '). Feche-os antes para limpar tudo." }
    if ((Msg "Apagar DE VEZ (sem lixeira) $($rows.Count) item(ns), cerca de $(Fmt $tot)?$aviso" 'YesNo' 'Warning') -ne 'Yes') { return }
    $l = Letra-Limp; $antes = ([IO.DriveInfo]::new($l)).AvailableFreeSpace
    Ocupar 'Apagando...'
    foreach ($r in $rows) {
        $i = $r.Tag; Status "Apagando $($i.Item)..."; [Windows.Forms.Application]::DoEvents()
        foreach ($p in $i.Caminhos) {
            if ($i.Tipo -eq 'lixeira') { Clear-RecycleBin -DriveLetter ($p.TrimEnd(':')) -Force -ErrorAction SilentlyContinue }
            elseif ($i.Tipo -eq 'conteudo') { Get-ChildItem -LiteralPath $p -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
            else { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction SilentlyContinue }
        }
        $r.Cells['Obs'].Value = 'APAGADO'; $r.Cells['Limpar'].Value = $false; $r.DefaultCellStyle.ForeColor = Cor $Paleta.Suave
    }
    Atualizar-Livre
    Liberar "Liberados $(Fmt ((([IO.DriveInfo]::new($l)).AvailableFreeSpace) - $antes)) em $l."
})

# ============================ Pagina: Organizar ===============================
$corpoOrg = Nova-Pagina 'organizar' 'Organizar pastas' 'Agrupe pastas e arquivos de qualquer disco por nome (clientes, projetos) ou por tipo de arquivo'
$cartCfg = Novo-Cartao; $cartCfg.Dock = 'Top'; $cartCfg.Height = px 178
$l1 = Novo-Rotulo 'Pastas de origem' $FonteBotao; $l1.Location = New-Object Drawing.Point((px 18), (px 14))
$lbOrig = New-Object Windows.Forms.ListBox; $lbOrig.Location = New-Object Drawing.Point((px 18), (px 38)); $lbOrig.Size = New-Object Drawing.Size((px 420), (px 84))
$lbOrig.BorderStyle = 'FixedSingle'; $lbOrig.SelectionMode = 'MultiExtended'; $lbOrig.IntegralHeight = $false
foreach ($o in $cfg.Origens) { [void]$lbOrig.Items.Add($o) }
$bAdd = Novo-Botao 'Adicionar…' 'secundario' 112; $bAdd.Location = New-Object Drawing.Point((px 448), (px 38))
$bRem = Novo-Botao 'Remover' 'secundario' 112; $bRem.Location = New-Object Drawing.Point((px 448), (px 82))
$l2 = Novo-Rotulo 'Destino' $FonteBotao; $l2.Location = New-Object Drawing.Point((px 18), (px 138))
$txtDest = New-Object Windows.Forms.TextBox; $txtDest.Location = New-Object Drawing.Point((px 84), (px 135)); $txtDest.Size = New-Object Drawing.Size((px 354), (px 26)); $txtDest.Text = $cfg.Destino
$bDest = Novo-Botao 'Escolher…' 'secundario' 112; $bDest.Location = New-Object Drawing.Point((px 448), (px 130))
$l3 = Novo-Rotulo 'Como organizar' $FonteBotao; $l3.Location = New-Object Drawing.Point((px 600), (px 14))
$rbNomes = New-Object Windows.Forms.RadioButton; $rbNomes.Text = 'Por lista de nomes (clientes, projetos, empresas…)'; $rbNomes.AutoSize = $true; $rbNomes.Location = New-Object Drawing.Point((px 600), (px 40))
$lnkLista = New-Object Windows.Forms.LinkLabel; $lnkLista.Text = 'Editar a lista de nomes'; $lnkLista.AutoSize = $true; $lnkLista.Location = New-Object Drawing.Point((px 620), (px 66)); $lnkLista.LinkColor = Cor $Paleta.Acento
$rbTipo = New-Object Windows.Forms.RadioButton; $rbTipo.Text = 'Por tipo de arquivo (Imagens, Documentos, Vídeos…)'; $rbTipo.AutoSize = $true; $rbTipo.Location = New-Object Drawing.Point((px 600), (px 96))
$lDica = Novo-Rotulo "Nada é sobrescrito. Tudo fica registrado em`n_log_movimentacao.txt na pasta de destino." (New-Object Drawing.Font('Segoe UI', 8.75)) $Paleta.Suave
$lDica.Location = New-Object Drawing.Point((px 600), (px 128))
if ($cfg.Modo -eq 'tipo') { $rbTipo.Checked = $true } else { $rbNomes.Checked = $true }
$cartCfg.Controls.AddRange(@($l1, $lbOrig, $bAdd, $bRem, $l2, $txtDest, $bDest, $l3, $rbNomes, $lnkLista, $rbTipo, $lDica))

$barOrg = Nova-Barra; $barOrg.Padding = New-Object Windows.Forms.Padding(0, (px 12), 0, (px 8))
$btnAnalOrg = Novo-Botao 'Analisar' 'primario'
$btnMover = Novo-Botao 'Mover marcados' 'primario'
$btnAbrirDest = Novo-Botao 'Abrir destino' 'secundario'
$btnLixOrig = Novo-Botao 'Mandar origens para a lixeira' 'perigo'
$lblOrgInfo = Novo-Rotulo 'Confira a coluna "Pasta de destino" antes de mover: dá para editar. Ambíguos vêm desmarcados.' $FonteBase $Paleta.Suave; [void](Alinhar $lblOrgInfo)
$barOrg.Controls.AddRange(@($btnAnalOrg, $btnMover, $btnAbrirDest, $btnLixOrig, $lblOrgInfo))

$cartOrg = Novo-Cartao; $cartOrg.Dock = 'Fill'
$gOrg = Nova-Grade
Coluna $gOrg 'Mover' '' 5 $false $true; Coluna $gOrg 'Origem' 'Origem' 11; Coluna $gOrg 'Item' 'Item' 33; Coluna $gOrg 'Tipo' 'Tipo' 7
Coluna $gOrg 'Destino' 'Pasta de destino (editável)' 17 $false; Coluna $gOrg 'Regra' 'Como foi identificado' 27; Coluna $gOrg 'Caminho' 'Caminho' 1
$gOrg.Columns['Caminho'].Visible = $false; $gOrg.Columns['Destino'].DefaultCellStyle.BackColor = Cor '#EFF6FF'
$cartOrg.Controls.Add($gOrg)
$corpoOrg.Controls.Add($cartOrg); $corpoOrg.Controls.Add($barOrg); $corpoOrg.Controls.Add($cartCfg)

function Origens { return @($lbOrig.Items | ForEach-Object { [string]$_ }) }
function Modo { if ($rbTipo.Checked) { return 'tipo' } else { return 'nomes' } }
function Salvar-Org { if ($script:SalvarDesligado) { return }; Salvar-Config (Origens) $txtDest.Text.Trim() (Modo) }

$bAdd.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = 'Escolha uma pasta de origem (pode ser de qualquer disco)'; $dlg.ShowNewFolderButton = $false
    if ($dlg.ShowDialog() -eq 'OK' -and -not $lbOrig.Items.Contains($dlg.SelectedPath)) { [void]$lbOrig.Items.Add($dlg.SelectedPath); Salvar-Org }
})
$bRem.Add_Click({ foreach ($i in @($lbOrig.SelectedItems)) { $lbOrig.Items.Remove($i) }; Salvar-Org })
$bDest.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = 'Escolha a pasta de destino (pode criar uma nova)'; $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -eq 'OK') { $txtDest.Text = $dlg.SelectedPath; Salvar-Org }
})
$lnkLista.Add_LinkClicked({ [void](Carregar-Instancias); Start-Process notepad.exe -ArgumentList "`"$ArqInst`"" })

function Analisar-Org {
    if (Esperando) { return }
    $orig = Origens; $dest = $txtDest.Text.Trim()
    if (-not $orig) { [void](Msg 'Adicione pelo menos uma pasta de origem.'); return }
    Salvar-Org
    $script:ModoAnalise = Modo
    $insts = @()
    if ($script:ModoAnalise -eq 'nomes') {
        $insts = Carregar-Instancias
        if (-not $insts) { [void](Msg "A lista de nomes está vazia. Clique em `"Editar a lista de nomes`" e coloque um nome por linha." 'OK' 'Warning'); return }
    }
    Ocupar 'Analisando...'; $gOrg.Rows.Clear(); $nOk = 0; $nAmb = 0; $faltam = @()
    foreach ($o in $orig) {
        if (-not (Test-Path -LiteralPath $o)) { $faltam += $o; continue }
        $leaf = Split-Path $o -Leaf; if (-not $leaf) { $leaf = $o.TrimEnd('\').TrimEnd(':') }
        foreach ($it in Get-ChildItem -LiteralPath $o -Force -ErrorAction SilentlyContinue) {
            if ($dest -and $it.FullName.TrimEnd('\') -eq $dest.TrimEnd('\')) { continue }
            if ($it.Attributes -band [IO.FileAttributes]::Hidden -and $it.Name -in 'desktop.ini', 'Thumbs.db') { continue }
            if ($script:ModoAnalise -eq 'tipo') {
                if ($it.PSIsContainer) { continue }
                $cat = Categoria-Arquivo $it.Name
                [void]$gOrg.Rows.Add([object[]]@(($cat -ne 'Outros'), $leaf, $it.Name, 'Arquivo', $cat, "extensão $($it.Extension.ToLower())", $it.FullName))
                if ($cat -ne 'Outros') { $nOk++ } else { $nAmb++ }
            } else {
                $r = Encontrar-Instancia $it.Name (-not $it.PSIsContainer) $insts
                if (-not $r.Achou) { continue }
                $tipo = if ($it.PSIsContainer) { 'Pasta' } else { 'Arquivo' }
                $i = $gOrg.Rows.Add([object[]]@(($r.Instancia -ne ''), $leaf, $it.Name, $tipo, $r.Instancia, $r.Regra, $it.FullName))
                if ($r.Instancia) { $nOk++ } else { $nAmb++; $gOrg.Rows[$i].DefaultCellStyle.ForeColor = Cor $Paleta.Alerta }
            }
        }
        [Windows.Forms.Application]::DoEvents()
    }
    $txt = if ($script:ModoAnalise -eq 'tipo') { "$nOk arquivos com categoria, $nAmb em Outros (desmarcados)." } else { "$nOk itens reconhecidos, $nAmb ambíguos (desmarcados)." }
    if ($faltam) { $txt += ' Não existem: ' + ($faltam -join ', ') }
    Liberar $txt
}
$btnAnalOrg.Add_Click({ Analisar-Org })

$btnMover.Add_Click({
    if (Esperando) { return }
    $gOrg.EndEdit()
    $dest = $txtDest.Text.Trim()
    if (-not $dest) { [void](Msg 'Escolha a pasta de destino.'); return }
    $rows = @($gOrg.Rows | Where-Object { $_.Cells['Mover'].Value -eq $true })
    if (-not $rows) { [void](Msg 'Nenhum item marcado.'); return }
    $estrutura = if ($script:ModoAnalise -eq 'tipo') { "$dest\<tipo>\" } else { "$dest\<nome>\<origem>\" }
    if ((Msg "Mover $($rows.Count) itens para:`n$estrutura`n`nNada é sobrescrito." 'YesNo' 'Question') -ne 'Yes') { return }
    Ocupar 'Movendo...'
    New-Item -ItemType Directory -Force $dest | Out-Null
    $log = Join-Path $dest '_log_movimentacao.txt'; $ok = 0; $err = 0
    foreach ($row in $rows) {
        $alvoNome = ([string]$row.Cells['Destino'].Value).Trim()
        $src = [string]$row.Cells['Caminho'].Value; $item = [string]$row.Cells['Item'].Value
        if (-not $alvoNome) { $row.Cells['Regra'].Value = 'PULADO: sem pasta de destino'; continue }
        try {
            if ($script:ModoAnalise -eq 'tipo') {
                $dd = Join-Path $dest $alvoNome; $alvo = Join-Path $dd $item; $n = 2
                while (Test-Path -LiteralPath $alvo) { $alvo = Join-Path $dd ('{0} ({1}){2}' -f [IO.Path]::GetFileNameWithoutExtension($item), $n, [IO.Path]::GetExtension($item)); $n++ }
            } else {
                $dd = Join-Path (Join-Path $dest $alvoNome) ([string]$row.Cells['Origem'].Value); $alvo = Join-Path $dd $item
                if (Test-Path -LiteralPath $alvo) { throw 'já existe no destino' }
            }
            New-Item -ItemType Directory -Force $dd | Out-Null
            Move-Item -LiteralPath $src -Destination $alvo -ErrorAction Stop
            Add-Content $log ("{0:yyyy-MM-dd HH:mm} OK    {1} -> {2}" -f (Get-Date), $src, $alvo) -Encoding UTF8
            $row.Cells['Regra'].Value = 'MOVIDO'; $row.Cells['Mover'].Value = $false; $row.DefaultCellStyle.ForeColor = Cor $Paleta.Ok; $ok++
        } catch {
            $err++; $row.Cells['Regra'].Value = "ERRO: $($_.Exception.Message)"; $row.DefaultCellStyle.ForeColor = Cor $Paleta.Perigo
            Add-Content $log ("{0:yyyy-MM-dd HH:mm} ERRO  {1} : {2}" -f (Get-Date), $src, $_.Exception.Message) -Encoding UTF8
        }
        Status "Movendo... $ok ok, $err erros"; [Windows.Forms.Application]::DoEvents()
    }
    Liberar "$ok movidos, $err erros. Registro em $log"
})
$btnAbrirDest.Add_Click({ $d = $txtDest.Text.Trim(); if ($d -and (Test-Path -LiteralPath $d)) { Start-Process explorer.exe -ArgumentList "`"$d`"" } else { [void](Msg 'A pasta de destino ainda não existe.') } })
$btnLixOrig.Add_Click({
    if (Esperando) { return }
    $orig = @(Origens | Where-Object { Test-Path -LiteralPath $_ })
    if (-not $orig) { [void](Msg 'Nenhuma pasta de origem existe.'); return }
    $prot = @($orig | Where-Object { Protegido $_ })
    if ($prot) { [void](Msg "Não mando para a lixeira pastas do sistema ou a raiz de um disco:`n$($prot -join "`n")" 'OK' 'Warning'); return }
    Ocupar 'Medindo as pastas...'; $linhas = @(); $total = 0
    foreach ($o in $orig) { $b = Tamanho $o; $total += $b; $linhas += "• $o  ($(Fmt $b))" }
    Liberar ''
    $aviso = ''; if ($total -gt 20GB) { $aviso = "`n`nATENÇÃO: são $(Fmt $total). Se passar do limite da lixeira, o Windows pode apagar de vez." }
    if ((Msg ("Mandar para a lixeira as pastas de origem com TUDO o que sobrou nelas?`n`n" + ($linhas -join "`n") + $aviso) 'YesNo' 'Warning') -ne 'Yes') { return }
    foreach ($o in $orig) {
        try { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($o, 'OnlyErrorDialogs', 'SendToRecycleBin'); $lbOrig.Items.Remove($o) }
        catch { [void](Msg "Erro em ${o}: $($_.Exception.Message)" 'OK' 'Error') }
    }
    Salvar-Org
    Status 'Origens enviadas para a lixeira (dá para restaurar por lá).'
})

# ============================ Pagina: Seguranca ===============================
$corpoSeg = Nova-Pagina 'seguranca' 'Segurança' 'Status do antivírus, ameaças detectadas, programas que iniciam com o Windows e mais'
$barSeg = Nova-Barra
$btnSeg = Novo-Botao 'Verificar o PC' 'primario'
$btnRap = Novo-Botao 'Varredura rápida' 'secundario'
$btnComp = Novo-Botao 'Varredura completa' 'secundario'
$barSeg.Controls.AddRange(@($btnSeg, $btnRap, $btnComp))
$cartSeg = Novo-Cartao; $cartSeg.Dock = 'Fill'; $cartSeg.Padding = New-Object Windows.Forms.Padding((px 16))
$rtSeg = Novo-Texto; $cartSeg.Controls.Add($rtSeg)
Mostrar-Relatorio $rtSeg "=== Clique em Verificar o PC`nO relatório mostra o Defender, ameaças já detectadas, programas de inicialização, tarefas agendadas, serviços, processos sem assinatura e o arquivo hosts."
$corpoSeg.Controls.Add($cartSeg); $corpoSeg.Controls.Add($barSeg)

function Rodar-Seguranca([bool]$varredura) {
    if (Esperando) { return }
    if ($varredura) { Ocupar 'Varredura rápida do Defender em andamento (alguns minutos)...'; $cmd = 'Start-MpScan -ScanType QuickScan; Relatorio-Seguranca' }
    else { Ocupar 'Verificando...'; $cmd = 'Relatorio-Seguranca' }
    $r = Executar-Async $cmd
    if ($script:ErroAsync) { Mostrar-Relatorio $rtSeg "=== Erro`n$script:ErroAsync"; Liberar 'Erro.' ; return }
    $txt = (@($r) | Where-Object { $_ -is [string] }) -join "`r`n"
    if ($varredura) { $txt = "=== Varredura rápida concluída em $(Get-Date -Format 'dd/MM/yyyy HH:mm')`r`n`r`n" + $txt }
    Mostrar-Relatorio $rtSeg $txt
    Liberar 'Verificação concluída.'
}
$btnSeg.Add_Click({ Rodar-Seguranca $false })
$btnRap.Add_Click({ Rodar-Seguranca $true })
$btnComp.Add_Click({
    if ((Msg 'A varredura completa pode levar horas. Ela roda numa janela minimizada e você pode continuar usando o PC. Iniciar?' 'YesNo' 'Question') -ne 'Yes') { return }
    Start-Process powershell.exe -WindowStyle Minimized -ArgumentList '-NoProfile -Command "Start-MpScan -ScanType FullScan; Write-Host Varredura completa concluida; Start-Sleep 10"'
    Status 'Varredura completa iniciada em segundo plano. Depois clique em "Verificar o PC" para ver o resultado.'
})

# ============================ Pagina: Atualizar ===============================
$corpoUpd = Nova-Pagina 'atualizar' 'Atualizar Windows' 'Verifique e instale atualizações do Windows e de drivers'
$barUpd = Nova-Barra
$btnBusc = Novo-Botao 'Procurar atualizações' 'primario'
$btnInstUp = Novo-Botao 'Instalar tudo (administrador)' 'secundario'
$btnWU = Novo-Botao 'Abrir o Windows Update' 'secundario'
$barUpd.Controls.AddRange(@($btnBusc, $btnInstUp, $btnWU))
$cartUpd = Novo-Cartao; $cartUpd.Dock = 'Fill'; $cartUpd.Padding = New-Object Windows.Forms.Padding((px 16))
$rtUpd = Novo-Texto; $cartUpd.Controls.Add($rtUpd)
Mostrar-Relatorio $rtUpd "=== Clique em Procurar atualizações`nPara instalar, o Windows pede permissão de administrador: é só clicar em Sim."
$corpoUpd.Controls.Add($cartUpd); $corpoUpd.Controls.Add($barUpd)

function Rodar-Busca {
    if (Esperando) { return }
    Ocupar 'Procurando atualizações (pode levar um minuto)...'
    $r = Executar-Async 'Buscar-Atualizacoes'
    if ($script:ErroAsync) { Mostrar-Relatorio $rtUpd "=== Erro`n$script:ErroAsync" } else { Mostrar-Relatorio $rtUpd ((@($r) | Where-Object { $_ -is [string] }) -join "`r`n") }
    Liberar 'Busca concluída.'
}
$btnBusc.Add_Click({ Rodar-Busca })
$btnInstUp.Add_Click({
    if (Esperando) { return }
    if ((Msg "Vai abrir uma janela de administrador que baixa e instala TODAS as atualizações pendentes (sistema e drivers).`nO Windows vai pedir confirmação: clique em Sim.`n`nContinuar?" 'YesNo' 'Question') -ne 'Yes') { return }
    Ocupar 'Instalando atualizações na janela de administrador...'
    try {
        $p = Start-Process powershell.exe -Verb RunAs -PassThru -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$ScriptPath`" -InstalarAtualizacoes"
        while (-not $p.HasExited) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 200 }
        Mostrar-Relatorio $rtUpd ("=== Resultado da instalação`n" + ((Get-Content $LogUpd -Encoding UTF8 -ErrorAction SilentlyContinue) -join "`n"))
        Liberar 'Instalação terminada.'
    } catch { Mostrar-Relatorio $rtUpd "=== Cancelado`nA permissão de administrador não foi dada."; Liberar 'Cancelado.' }
})
$btnWU.Add_Click({ Start-Process 'ms-settings:windowsupdate' })

# ============================== Pagina: Sobre =================================
$corpoSobre = Nova-Pagina 'sobre' 'Sobre' 'Ferramenta gratuita e de código aberto'
$cartSobre = Novo-Cartao; $cartSobre.Location = New-Object Drawing.Point(0, 0); $cartSobre.Size = New-Object Drawing.Size((px 640), (px 360))
$icoG = New-Object Windows.Forms.PictureBox; $icoG.Location = New-Object Drawing.Point((px 24), (px 24)); $icoG.Size = New-Object Drawing.Size((px 72), (px 72)); $icoG.SizeMode = 'Zoom'
if (Test-Path $ArqIcone) { try { $icoG.Image = (New-Object Drawing.Icon($ArqIcone, 128, 128)).ToBitmap() } catch {} }
$sT = Novo-Rotulo 'Manutenção do PC' (New-Object Drawing.Font('Segoe UI Semibold', 16)); $sT.Location = New-Object Drawing.Point((px 112), (px 28))
$sV = Novo-Rotulo "Versão $Versao · Windows 10 e 11" $FonteBase $Paleta.Suave; $sV.Location = New-Object Drawing.Point((px 114), (px 62))
$sD = Novo-Rotulo ("Analisa qualquer disco, encontra o que ocupa espaço e arquivos duplicados,`n" +
                   "organiza pastas por nome ou por tipo, limpa caches com segurança,`n" +
                   "confere o antivírus e instala atualizações do Windows.`n`n" +
                   "Nada é movido ou apagado sem você confirmar. Nada é enviado para a internet.`n" +
                   "Feito em PowerShell e Windows Forms. Licença MIT.") $FonteBase $Paleta.Texto
$sD.Location = New-Object Drawing.Point((px 26), (px 116))
$bAtalho = Novo-Botao 'Criar atalho na área de trabalho' 'primario' 250; $bAtalho.Location = New-Object Drawing.Point((px 26), (px 240))
$bPastaApp = Novo-Botao 'Abrir pasta do app' 'secundario' 170; $bPastaApp.Location = New-Object Drawing.Point((px 286), (px 240))
$bGit = Novo-Botao 'Código no GitHub' 'secundario' 170; $bGit.Location = New-Object Drawing.Point((px 26), (px 290))
$bItch = Novo-Botao 'Página no itch.io' 'secundario' 170; $bItch.Location = New-Object Drawing.Point((px 206), (px 290))
$cartSobre.Controls.AddRange(@($icoG, $sT, $sV, $sD, $bAtalho, $bPastaApp, $bGit, $bItch))
$corpoSobre.Controls.Add($cartSobre); Arredondar $cartSobre 10

$bAtalho.Add_Click({
    $desk = [Environment]::GetFolderPath('Desktop'); $ws = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut((Join-Path $desk 'Manutenção do PC.lnk'))
    $lnk.TargetPath = "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe"
    $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`""
    $lnk.WorkingDirectory = $Base; $lnk.Description = 'Analisar discos, organizar pastas, limpar, segurança e Windows Update'
    if (Test-Path $ArqIcone) { $lnk.IconLocation = $ArqIcone }
    $lnk.Save(); [void](Msg 'Atalho criado na área de trabalho.')
})
$bPastaApp.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$Base`"" })
$bGit.Add_Click({ Start-Process $UrlGitHub })
$bItch.Add_Click({ Start-Process $UrlItch })

# ================================== Inicio ====================================
$barraStatus.SendToBack()
Atualizar-Inicio
Preencher-Discos $cbDisco
Preencher-Discos $cbLimpDisco
Selecionar-Combo $cbLimpDisco $env:SystemDrive
Atualizar-Livre
Mostrar-Pagina 'inicio'
$form.Add_FormClosing({ [ManutScan]::Cancel() })

if ($TestarJanela) { "Janela montada: $($script:Paginas.Count) páginas, $($script:ListaDiscos.Count) discos"; $form.Dispose(); return }

if ($Captura) {
    # Gera capturas de tela das paginas (usado para a pagina do itch.io e o README)
    New-Item -ItemType Directory -Force $Captura | Out-Null
    $script:SalvarDesligado = $true
    $form.StartPosition = 'Manual'; $form.Location = New-Object Drawing.Point(40, 40); $form.TopMost = $true; $form.Show()
    function Capturar([string]$nome) {
        $form.Activate(); $form.Refresh()
        [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 600; [Windows.Forms.Application]::DoEvents()
        $r = $form.RectangleToScreen($form.ClientRectangle)
        $bmp = New-Object Drawing.Bitmap($r.Width, $r.Height)
        $g = [Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($r.Location, [Drawing.Point]::Empty, $r.Size); $g.Dispose()
        $bmp.Save((Join-Path $Captura "$nome.png"), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    }
    Capturar '1-inicio'
    Mostrar-Pagina 'analisar'; $chkDup.Checked = $false; Iniciar-Analise $env:WINDIR $true; Capturar '2-analisar'
    Mostrar-Pagina 'limpar'; Analisar-Limpeza; Capturar '3-limpar'
    if ($CapturaDemo) {
        Mostrar-Pagina 'organizar'; $lbOrig.Items.Clear(); [void]$lbOrig.Items.Add($CapturaDemo)
        $txtDest.Text = (Join-Path (Split-Path $CapturaDemo) 'Organizado'); $rbTipo.Checked = $true
        $script:SalvarDesligado = $true
        Analisar-Org; Capturar '4-organizar'
    }
    $form.Close(); return
}

[void]$form.ShowDialog()
