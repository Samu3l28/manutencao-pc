param(
    [switch]$InstalarAtualizacoes,
    [switch]$SemJanela,
    [switch]$TestarJanela,
    [string]$Captura,
    [string]$CapturaDemo,
    [string]$Idioma
)
# =============================================================================
#  PC Maintenance / Manutencao do PC
#  Analyzes disks, organizes folders, cleans up, checks security and updates
#  Windows. Nothing is moved or deleted without confirmation. 12 languages.
#  Open source (MIT): https://github.com/Samu3l28/manutencao-pc
# =============================================================================

$Versao      = '2.1.0'
$ScriptPath  = $PSCommandPath
$Base        = Split-Path -Parent $ScriptPath
$ArqInst     = Join-Path $Base 'instancias.txt'
$ArqInstEx   = Join-Path $Base 'instancias.exemplo.txt'
$ArqCfg      = Join-Path $Base 'config.json'
$LogUpd      = Join-Path $Base 'atualizacoes.log'
$ArqIcone    = Join-Path $Base 'icone.ico'
$ArqExe      = Join-Path $Base 'ManutencaoPC.exe'
$PastaIdiomas = Join-Path $Base 'idiomas'
$UrlGitHub   = 'https://github.com/Samu3l28/manutencao-pc'
$UrlItch     = 'https://r4ndom-28.itch.io/pc-maintenance'
$IdiomasDisponiveis = 'pt', 'en', 'es', 'fr', 'de', 'it', 'ar', 'ru', 'tr', 'hi', 'zh', 'ja'

# ================================ Idioma ======================================
function Ler-Config {
    $cfg = [pscustomobject]@{ Origens = @(); Destino = ''; Modo = 'nomes'; Idioma = '' }
    if (Test-Path $ArqCfg) {
        try {
            $j = Get-Content $ArqCfg -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($j.Origens) { $cfg.Origens = @($j.Origens) }
            if ($j.Destino) { $cfg.Destino = $j.Destino }
            if ($j.Modo) { $cfg.Modo = $j.Modo }
            if ($j.Idioma) { $cfg.Idioma = $j.Idioma }
        } catch {}
    }
    return $cfg
}
function Salvar-Config($origens, $destino, $modo, $idioma) {
    [pscustomobject]@{ Origens = @($origens); Destino = $destino; Modo = $modo; Idioma = $idioma } | ConvertTo-Json | Set-Content $ArqCfg -Encoding UTF8
}
function Ler-Idioma([string]$codigo) {
    $h = @{}
    $arq = Join-Path $PastaIdiomas "$codigo.json"
    if (Test-Path $arq) {
        $j = [IO.File]::ReadAllText($arq, [Text.Encoding]::UTF8) | ConvertFrom-Json
        foreach ($p in $j.PSObject.Properties) { $h[$p.Name] = [string]$p.Value }
    }
    return $h
}
$cfgInicial = Ler-Config
$Lang = $Idioma
if (-not $Lang) { $Lang = $cfgInicial.Idioma }
if (-not $Lang) { $Lang = [Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName }
if ($IdiomasDisponiveis -notcontains $Lang) { $Lang = 'en' }
$Txt = Ler-Idioma $Lang
$TxtReserva = if ($Lang -eq 'en') { @{} } else { Ler-Idioma 'en' }
$Culturas = @{ pt = 'pt-BR'; en = 'en-US'; es = 'es-ES'; fr = 'fr-FR'; de = 'de-DE'; it = 'it-IT'; ar = 'ar-SA'; ru = 'ru-RU'; tr = 'tr-TR'; hi = 'hi-IN'; zh = 'zh-CN'; ja = 'ja-JP' }
try {
    $cult = [Globalization.CultureInfo]::new($Culturas[$Lang])
    if ($Lang -eq 'ar') { $cult.DateTimeFormat.Calendar = [Globalization.GregorianCalendar]::new() }
    [Threading.Thread]::CurrentThread.CurrentCulture = $cult
    [Threading.Thread]::CurrentThread.CurrentUICulture = $cult
} catch {}

function T([string]$k) {
    $v = $Txt[$k]
    if (-not $v) { $v = $TxtReserva[$k] }
    if (-not $v) { $v = $k }
    if ($args.Count -gt 0) {
        $a = $args
        # Em arabe (direita para a esquerda), numeros, caminhos e unidades ficam isolados da esquerda para a direita
        if ($Lang -eq 'ar') { $a = @($args | ForEach-Object { LTR ([string]$_) }) }
        $v = $v -f $a
    }
    return $v
}
function LTR([string]$s) { if ($Lang -eq 'ar' -and $s) { return ([string][char]0x202A + $s + [char]0x202C) } else { return $s } }
function SimNao($b) { if ($b) { return (T 'comum.sim') } else { return (T 'comum.nao') } }
function Data($d) { if ($d) { try { return ([datetime]$d).ToString('g') } catch {} }; return (T 'comum.nunca') }

# ======================= Modo administrador: atualizacoes =====================
if ($InstalarAtualizacoes) {
    Set-Content -Path $LogUpd -Value '' -Encoding UTF8
    function L($t) { Add-Content -Path $LogUpd -Value $t -Encoding UTF8 }
    try {
        $s = New-Object -ComObject Microsoft.Update.Session
        L (T 'upd.procurando')
        $r = $s.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0")
        $col = New-Object -ComObject Microsoft.Update.UpdateColl
        foreach ($u in $r.Updates) {
            if (-not $u.EulaAccepted) { $u.AcceptEula() }
            [void]$col.Add($u); L (T 'upd.selecionada' $u.Title)
        }
        if ($col.Count -eq 0) { L ('++ ' + (T 'upd.nenhuma')) }
        else {
            $d = $s.CreateUpdateDownloader(); $d.Updates = $col; L (T 'upd.baixando'); [void]$d.Download()
            $i = $s.CreateUpdateInstaller(); $i.Updates = $col; L (T 'upd.instalando'); $ir = $i.Install()
            for ($k = 0; $k -lt $col.Count; $k++) {
                $rc = $ir.GetUpdateResult($k).ResultCode
                switch ($rc) {
                    2 { L ('++ ' + $col.Item($k).Title + ': ' + (T 'upd.ok')) }
                    3 { L ('++ ' + $col.Item($k).Title + ': ' + (T 'upd.okErros')) }
                    4 { L ('!! ' + $col.Item($k).Title + ': ' + (T 'upd.falhou')) }
                    5 { L ('!! ' + $col.Item($k).Title + ': ' + (T 'upd.cancelada')) }
                    default { L ($col.Item($k).Title + ': ' + (T 'upd.codigo' $rc)) }
                }
            }
            if ($ir.RebootRequired) { L ('!! ' + (T 'upd.precisaReiniciar')) } else { L ('++ ' + (T 'upd.naoReiniciar')) }
        }
    } catch { L ('!! ' + (T 'comum.erro' $_.Exception.Message)) }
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
    public static int Phase = 0;   // 0 = lendo arquivos, 1 = comparando duplicados
    public static string LooseName = "(files)";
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
        cancel = false; Progress = 0; Current = root; Phase = 0;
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
                c.R.Folders.Add(new ScanEntry { Path = di.FullName, Name = LooseName, Size = looseSize, Files = looseCount, Modified = SafeTime(di), Group = -1 });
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
        Phase = 1;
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

    // Ate 256 MB: hash completo. Maiores: 16 amostras de 1 MB espalhadas.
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
    foreach ($ch in $n.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne 'NonSpacingMark') { [void]$sb.Append($ch) }
    }
    return ($sb.ToString().ToLowerInvariant() -replace '[^a-z0-9]', '')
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
        $lista.Add([pscustomobject]@{ Nome = $n.ToLowerInvariant(); Chave = $k })
    }
    return $lista
}

function Encontrar-Instancia([string]$nome, [bool]$ehArquivo, $insts) {
    $b = $nome
    if ($ehArquivo) { $b = [IO.Path]::GetFileNameWithoutExtension($nome) }
    $n = Normalizar $b; $nc = Nucleo $b
    $r = [pscustomobject]@{ Instancia = ''; Regra = (T 'org.semCorr'); Achou = $false }
    if ($n.Length -lt 3) { return $r }
    $hits = New-Object System.Collections.Generic.List[object]
    foreach ($i in $insts) {
        $k = $i.Chave; $s = 0; $why = ''
        if ($k -eq $n -or $k -eq $nc) { $s = 200 + $k.Length; $why = (T 'org.igual') }
        elseif ($k.Length -ge 6 -and $n.Contains($k)) { $s = 100 + $k.Length; $why = (T 'org.contem') }
        elseif ($nc.Length -ge 5 -and $k.Contains($nc)) { $s = 60; $why = (T 'org.parte') }
        elseif ($nc.Length -ge 5) {
            $m = [Math]::Max($nc.Length, $k.Length)
            $sim = 1 - ([ManutLev]::D($nc, $k) / $m)
            if ($sim -ge 0.85) { $s = 50; $why = (T 'org.parecido' ([int]($sim * 100))) }
        }
        if ($s -gt 0) { $hits.Add([pscustomobject]@{ I = $i.Nome; S = $s; R = $why }) }
    }
    if ($hits.Count -eq 0) { return $r }
    $top = ($hits | Measure-Object S -Maximum).Maximum
    $best = @($hits | Where-Object { $_.S -eq $top })
    $r.Achou = $true
    if ($best.Count -eq 1) { $r.Instancia = $best[0].I; $r.Regra = $best[0].R }
    else { $r.Regra = (T 'org.ambiguo' (($best | ForEach-Object { $_.I }) -join ', ')) }
    return $r
}

$Categorias = [ordered]@{
    'img'  = 'jpg jpeg png gif bmp webp heic heif tif tiff svg ico jfif raw psd'
    'vid'  = 'mp4 mkv avi mov wmv webm flv m4v mpeg mpg 3gp'
    'aud'  = 'mp3 wav flac aac ogg oga m4a wma opus mpga'
    'doc'  = 'pdf doc docx odt rtf txt md xls xlsx xlsm ods csv ppt pptx odp epub'
    'zip'  = 'zip rar 7z tar gz bz2 xz iso tgz'
    'inst' = 'exe msi msix appx apk appinstaller'
    'code' = 'ps1 py js ts html htm css json xml sql bat cmd sh java cpp c h cs go ini yml yaml'
    'cert' = 'pfx p12 cer crt pem key'
    'bak'  = 'backup bak dump'
}
# Devolve a chave da categoria (img, vid, ... ou outros)
function Categoria-Arquivo([string]$nome) {
    $e = [IO.Path]::GetExtension($nome).TrimStart('.').ToLowerInvariant()
    if (-not $e) { return 'outros' }
    foreach ($k in $Categorias.Keys) { if ((' ' + $Categorias[$k] + ' ').Contains(" $e ")) { return $k } }
    return 'outros'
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
            Removivel = ($_.DriveType -eq 'Removable')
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
        Registrar (T 'lim.tempUser') 'conteudo' $env:TEMP (T 'lim.obsEmUso')
        Registrar (T 'lim.tempWin') 'conteudo' "$env:WINDIR\Temp" (T 'lim.obsAdmin')
        Registrar (T 'lim.crash') 'conteudo' "$L\CrashDumps" (T 'lim.obsSeguro')
        Registrar (T 'lim.cache' 'npm') 'caminho' "$L\npm-cache" (T 'lim.obsRecriado')
        Registrar (T 'lim.cache' 'pip') 'caminho' "$L\pip\cache" (T 'lim.obsRecriado')
        Registrar (T 'lim.cache' 'Gradle') 'caminho' "$u\.gradle\caches" (T 'lim.obsBuild')
        Registrar (T 'lim.cache' 'Chrome') 'conteudo' "$L\Google\Chrome\User Data\Default\Cache" (T 'lim.obsFeche' 'Chrome')
        Registrar (T 'lim.cache' 'Edge') 'conteudo' "$L\Microsoft\Edge\User Data\Default\Cache" (T 'lim.obsFeche' 'Edge')
        Registrar (T 'lim.cache' 'Opera') 'conteudo' "$L\Opera Software\Opera Stable\Default\Cache" (T 'lim.obsFeche' 'Opera')
        Registrar (T 'lim.cache' 'Firefox') 'conteudo' (Get-ChildItem "$L\Mozilla\Firefox\Profiles\*\cache2" -Directory -ErrorAction SilentlyContinue | ForEach-Object FullName) (T 'lim.obsFeche' 'Firefox')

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
                Registrar (T 'lim.site' ($site -replace '^https?_', '') $rt[0]) 'caminho' @("$($rt[1])\$($site)_0.indexeddb.blob", "$($rt[1])\$($site)_0.indexeddb.leveldb") (T 'lim.obsSite' $rt[0])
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
                Registrar (T 'lim.android' $d.Name) 'caminho' $d.FullName (T 'lim.obsAndroid')
            }
        }

        # Compactados em Downloads que ja foram extraidos
        Get-ChildItem "$u\Downloads" -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.rar', '.zip', '.7z' } | ForEach-Object {
            if (Test-Path -LiteralPath (Join-Path $_.DirectoryName $_.BaseName) -PathType Container) {
                Registrar (T 'lim.extraido' $_.Name) 'caminho' $_.FullName (T 'lim.obsExtraido')
            }
        }
    }

    # Lixeira deste disco (do usuario atual)
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $lx = "$letra\`$Recycle.Bin\$sid"
    if (Test-Path -LiteralPath $lx) {
        $b = Tamanho $lx
        if ($b -ge 1MB) { $out.Add([pscustomobject]@{ Item = (T 'lim.lixeira' $letra); Tipo = 'lixeira'; Caminhos = @($letra); Bytes = $b; Obs = (T 'lim.obsLixeira') }) }
    }
    return $out
}

# ------------------------------ Seguranca ----------------------------------
# Marcadores nas linhas dos relatorios: "=== " titulo, "!! " alerta, "++ " ok
function Status-Protecao {
    try {
        $s = Get-MpComputerStatus
        return [pscustomobject]@{
            Ok      = ($s.AntivirusEnabled -and $s.RealTimeProtectionEnabled)
            Rapida  = $s.QuickScanEndTime
            Ativas  = @(Get-MpThreat -ErrorAction SilentlyContinue | Where-Object { $_.IsActive }).Count
        }
    } catch { return $null }
}

function Relatorio-Seguranca {
    $o = New-Object System.Collections.Generic.List[string]
    try {
        $s = Get-MpComputerStatus
        $o.Add('=== Windows Defender')
        $lig = T 'sec.ligado' (SimNao $s.AntivirusEnabled) (SimNao $s.RealTimeProtectionEnabled)
        if ($s.AntivirusEnabled -and $s.RealTimeProtectionEnabled) { $o.Add("++ $lig") } else { $o.Add("!! $lig") }
        $o.Add((T 'sec.assin' (Data $s.AntivirusSignatureLastUpdated) (Data $s.QuickScanEndTime) (Data $s.FullScanEndTime)))
    } catch { $o.Add('!! ' + (T 'sec.indisp' $_.Exception.Message)) }
    $o.Add(''); $o.Add('=== ' + (T 'sec.ameacas'))
    $th = @(Get-MpThreat -ErrorAction SilentlyContinue)
    if (-not $th) { $o.Add('++ ' + (T 'comum.nenhuma')) }
    foreach ($t in $th) {
        $lin = T 'sec.ameaca' $t.ThreatName $t.SeverityID (SimNao $t.IsActive)
        if ($t.IsActive) { $o.Add("!! $lin") } else { $o.Add($lin) }
    }
    foreach ($d in Get-MpThreatDetection -ErrorAction SilentlyContinue) {
        $o.Add(("   {0}: {1}" -f (Data $d.InitialDetectionTime), (($d.Resources | Select-Object -First 2) -join ' ; ')))
    }
    $o.Add(''); $o.Add('=== ' + (T 'sec.inicio'))
    foreach ($k in 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run', 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run', 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run') {
        $p = Get-ItemProperty $k -ErrorAction SilentlyContinue
        if ($p) { $p.PSObject.Properties | Where-Object { $_.Name -notmatch '^PS' } | ForEach-Object { $o.Add("$($_.Name) = $($_.Value)") } }
    }
    Get-ChildItem "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Startup", 'C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Startup' -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ne 'desktop.ini' } | ForEach-Object { $o.Add((T 'sec.pastaIni' $_.FullName)) }
    $o.Add(''); $o.Add('=== ' + (T 'sec.tarefas'))
    Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { $_.TaskPath -notmatch '^\\Microsoft\\' -and $_.State -ne 'Disabled' } | ForEach-Object {
        $a = $_.Actions | Select-Object -First 1
        if ($a.Execute) { $o.Add("$($_.TaskPath)$($_.TaskName) :: $($a.Execute) $($a.Arguments)") }
    }
    $o.Add(''); $o.Add('=== ' + (T 'sec.servicos'))
    Get-CimInstance Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.StartMode -eq 'Auto' -and $_.PathName -notmatch 'Windows\\|Program Files|svchost' } |
        ForEach-Object { $o.Add("$($_.Name) :: $($_.PathName)") }
    $o.Add(''); $o.Add('=== ' + (T 'sec.processos'))
    $n = 0
    Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path } | Sort-Object Path -Unique | ForEach-Object {
        $sg = Get-AuthenticodeSignature $_.Path -ErrorAction SilentlyContinue
        $susp = $_.Path -match '\\Temp\\|\\Downloads\\|\\Users\\Public\\'
        if (($sg.Status -ne 'Valid' -and $_.Path -notmatch '\\WindowsApps\\') -or $susp) { $o.Add("$($sg.Status) | $($_.Name) | $($_.Path)"); $n++ }
    }
    if ($n -eq 0) { $o.Add('++ ' + (T 'comum.nenhum')) }
    $o.Add(''); $o.Add('=== ' + (T 'sec.hosts'))
    $h = @(Get-Content "$env:WINDIR\System32\drivers\etc\hosts" -ErrorAction SilentlyContinue | Where-Object { $_ -notmatch '^\s*#' -and $_.Trim() })
    if (-not $h) { $o.Add('++ ' + (T 'sec.hostsPadrao')) } else { $h | ForEach-Object { $o.Add($_) } }
    $o.Add(''); $o.Add((T 'sec.dica'))
    return ($o -join "`r`n")
}

# ---------------------------- Windows Update -------------------------------
function Info-Windows {
    $os = Get-CimInstance Win32_OperatingSystem
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    return (T 'win.info' ($os.Caption -replace '^Microsoft ', '') $cv.DisplayVersion "$($cv.CurrentBuild).$($cv.UBR)")
}

function Buscar-Atualizacoes {
    $o = New-Object System.Collections.Generic.List[string]
    $o.Add('=== ' + (T 'upd.sistema'))
    $o.Add((Info-Windows))
    $pend = (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') -or (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending')
    if ($pend) { $o.Add('!! ' + (T 'upd.reinicio' (SimNao $true))) } else { $o.Add((T 'upd.reinicio' (SimNao $false))) }
    $o.Add(''); $o.Add('=== ' + (T 'upd.ultimas'))
    Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 5 | ForEach-Object { $o.Add(("{0}  {1}  {2}" -f $_.HotFixID, $_.Description, $(if ($_.InstalledOn) { $_.InstalledOn.ToString('d') }))) }
    $o.Add(''); $o.Add('=== ' + (T 'upd.pendentes'))
    $s = New-Object -ComObject Microsoft.Update.Session
    $r = $s.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0")
    if ($r.Updates.Count -eq 0) { $o.Add('++ ' + (T 'upd.emDia')) }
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
[ManutScan]::LooseName = (T 'anal.soltos')
$RTL = ($Lang -eq 'ar')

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
function Arredondar($ctl, $r) { $ctl.Region = [Drawing.Region]::new((Caminho-Arredondado 0 0 $ctl.Width $ctl.Height (px $r))) }

function Novo-Botao([string]$texto, [string]$estilo = 'primario', [int]$largura = 0) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $texto; $b.FlatStyle = 'Flat'; $b.Cursor = 'Hand'; $b.Font = $FonteBotao; $b.UseVisualStyleBackColor = $false
    $b.MinimumSize = New-Object Drawing.Size((px $largura), (px 36)); $b.Height = px 36
    $b.Margin = New-Object Windows.Forms.Padding(0, 0, (px 8), (px 6))
    $b.AutoSize = $true; $b.Padding = New-Object Windows.Forms.Padding((px 10), 0, (px 10), 0)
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
function Alinhar($ctl) { $ctl.Margin = New-Object Windows.Forms.Padding(0, (px 9), (px 10), 0); return $ctl }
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
    if ($check) { $col = New-Object Windows.Forms.DataGridViewCheckBoxColumn } else { $col = New-Object Windows.Forms.DataGridViewTextBoxColumn }
    $col.Name = $nome; $col.HeaderText = $titulo; $col.FillWeight = $peso; $col.ReadOnly = $soLeitura; $col.SortMode = 'NotSortable'
    [void]$g.Columns.Add($col)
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
            if ($linha.StartsWith('!! ')) { $rtb.SelectionColor = Cor $Paleta.Perigo; $linha = $linha.Substring(3) }
            elseif ($linha.StartsWith('++ ')) { $rtb.SelectionColor = Cor $Paleta.Ok; $linha = $linha.Substring(3) }
            else { $rtb.SelectionColor = Cor $Paleta.Texto }
            $rtb.AppendText($linha + "`n")
        }
    }
    $rtb.SelectionStart = 0; $rtb.ScrollToCaret()
}
function Msg($t, $botoes = 'OK', $icone = 'Information') {
    $op = [Windows.Forms.MessageBoxOptions]0
    if ($RTL) { $op = [Windows.Forms.MessageBoxOptions]'RightAlign, RtlReading' }
    return [Windows.Forms.MessageBox]::Show($t, (T 'app.nome'), $botoes, $icone, 'Button1', $op)
}

# ------------------------------- Estado ------------------------------------
$script:Ocupado = $false
$script:Navs = @{}
$script:Paginas = @{}
$script:PaginaAtual = ''
$script:Historico = New-Object System.Collections.Generic.Stack[string]
$script:AlvoAtual = ''
$script:ListaDiscos = @()
$script:ModoAnalise = 'nomes'
$script:AbaAtual = 'pastas'
$cfg = $cfgInicial

# ------------------------------- Formulario --------------------------------
$form = New-Object Windows.Forms.Form
$form.Text = T 'app.nome'
$form.ClientSize = New-Object Drawing.Size((px 1260), (px 800))
$form.MinimumSize = New-Object Drawing.Size((px 1180), (px 680))
$form.StartPosition = 'CenterScreen'; $form.BackColor = Cor $Paleta.Fundo; $form.Font = $FonteBase
if ($RTL) { $form.RightToLeft = 'Yes'; $form.RightToLeftLayout = $true }
if (Test-Path $ArqIcone) { try { $form.Icon = New-Object Drawing.Icon($ArqIcone) } catch {} }

$lateral = New-Object Windows.Forms.Panel; $lateral.Dock = 'Left'; $lateral.Width = px 240; $lateral.BackColor = Cor $Paleta.Lateral
$conteudo = New-Object Windows.Forms.Panel; $conteudo.Dock = 'Fill'; $conteudo.BackColor = Cor $Paleta.Fundo
$conteudo.Padding = New-Object Windows.Forms.Padding((px 28), (px 22), (px 28), (px 6))
$form.Controls.Add($conteudo); $form.Controls.Add($lateral); $conteudo.BringToFront()

# Logo e nome
$logo = New-Object Windows.Forms.PictureBox
$logo.Location = New-Object Drawing.Point((px 20), (px 22)); $logo.Size = New-Object Drawing.Size((px 40), (px 40)); $logo.SizeMode = 'Zoom'
if (Test-Path $ArqIcone) { try { $logo.Image = (New-Object Drawing.Icon($ArqIcone, 64, 64)).ToBitmap() } catch {} }
$lblApp = Novo-Rotulo (T 'app.nome') (New-Object Drawing.Font('Segoe UI Semibold', 11.5)) '#F8FAFC'
$lblApp.AutoSize = $false; $lblApp.Size = New-Object Drawing.Size((px 166), (px 24)); $lblApp.AutoEllipsis = $true
$lblApp.Location = New-Object Drawing.Point((px 68), (px 20))
$lblVer = Novo-Rotulo (T 'app.versao' $Versao) (New-Object Drawing.Font('Segoe UI', 8.75)) '#94A3B8'
$lblVer.Location = New-Object Drawing.Point((px 69), (px 45))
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
    $p.Location = New-Object Drawing.Point((px 12), (px $y)); $p.Size = New-Object Drawing.Size((px 216), (px 44)); $p.Cursor = 'Hand'; $p.Tag = $pagina
    $g = New-Object Windows.Forms.Label; $g.Text = [string][char]$glyph; $g.Font = New-Object Drawing.Font($FonteIcone, 13)
    $g.Location = New-Object Drawing.Point((px 14), (px 10)); $g.Size = New-Object Drawing.Size((px 28), (px 26)); $g.Tag = $pagina; $g.BackColor = [Drawing.Color]::Transparent
    $t = New-Object Windows.Forms.Label; $t.Text = $texto; $t.Font = New-Object Drawing.Font('Segoe UI', 10.5); $t.AutoEllipsis = $true; $t.TextAlign = 'MiddleLeft'
    $t.Location = New-Object Drawing.Point((px 48), (px 4)); $t.Size = New-Object Drawing.Size((px 162), (px 36)); $t.Tag = $pagina; $t.BackColor = [Drawing.Color]::Transparent
    if ($RTL) { $t.TextAlign = 'MiddleRight' }
    $p.Controls.Add($g); $p.Controls.Add($t)
    foreach ($ctl in @($p, $g, $t)) {
        $ctl.Add_Click({ Mostrar-Pagina $this.Tag })
        $ctl.Add_MouseEnter({ $n = $script:Navs[$this.Tag]; if ($script:PaginaAtual -ne $this.Tag) { Estilo-Nav $n 'hover' } })
        $ctl.Add_MouseLeave({ $n = $script:Navs[$this.Tag]; if ($script:PaginaAtual -ne $this.Tag) { Estilo-Nav $n 'normal' } })
    }
    $lateral.Controls.Add($p); Arredondar $p 8; Estilo-Nav $p 'normal'
    $script:Navs[$pagina] = $p
}
Novo-Nav 0xE80F (T 'nav.inicio')     'inicio'     96
Novo-Nav 0xEDA2 (T 'nav.analisar')   'analisar'   144
Novo-Nav 0xE74D (T 'nav.limpar')     'limpar'     192
Novo-Nav 0xE8B7 (T 'nav.organizar')  'organizar'  240
Novo-Nav 0xEA18 (T 'nav.seguranca')  'seguranca'  288
Novo-Nav 0xE895 (T 'nav.atualizar')  'atualizar'  336
Novo-Nav 0xE946 (T 'nav.sobre')      'sobre'      384

# Seletor de idioma na barra lateral
$lblIdi = New-Object Windows.Forms.Label; $lblIdi.Text = [string][char]0xE774; $lblIdi.Font = New-Object Drawing.Font($FonteIcone, 12); $lblIdi.ForeColor = Cor '#94A3B8'
$lblIdi.Location = New-Object Drawing.Point((px 24), (px 448)); $lblIdi.Size = New-Object Drawing.Size((px 24), (px 24))
$cbIdioma = New-Object Windows.Forms.ComboBox; $cbIdioma.DropDownStyle = 'DropDownList'; $cbIdioma.FlatStyle = 'Flat'
$cbIdioma.Location = New-Object Drawing.Point((px 52), (px 446)); $cbIdioma.Width = px 170
$cbIdioma.BackColor = Cor $Paleta.LateralHover; $cbIdioma.ForeColor = Cor '#E2E8F0'
foreach ($c in $IdiomasDisponiveis) { $nm = (Ler-Idioma $c)['idioma.nome']; if (-not $nm) { $nm = $c }; [void]$cbIdioma.Items.Add($nm) }
$cbIdioma.SelectedIndex = [Array]::IndexOf($IdiomasDisponiveis, $Lang)
$lblPriv = Novo-Rotulo (T 'nav.privacidade') (New-Object Drawing.Font('Segoe UI', 8.5)) '#64748B'
$lblPriv.MaximumSize = New-Object Drawing.Size((px 200), 0)
$lblPriv.Location = New-Object Drawing.Point((px 24), (px 490))
$lateral.Controls.AddRange(@($lblIdi, $cbIdioma, $lblPriv))

# Barra de status
$barraStatus = New-Object Windows.Forms.Panel; $barraStatus.Dock = 'Bottom'; $barraStatus.Height = px 30
$lblStatus = Novo-Rotulo (T 'status.pronto') $FonteBase $Paleta.Suave; $lblStatus.AutoSize = $false; $lblStatus.Dock = 'Fill'; $lblStatus.TextAlign = 'MiddleLeft'; $lblStatus.AutoEllipsis = $true
if ($RTL) { $lblStatus.TextAlign = 'MiddleRight' }
$progresso = New-Object Windows.Forms.ProgressBar; $progresso.Dock = 'Right'; $progresso.Width = px 160; $progresso.Style = 'Marquee'; $progresso.MarqueeAnimationSpeed = 25; $progresso.Visible = $false
$barraStatus.Controls.Add($lblStatus); $barraStatus.Controls.Add($progresso); $lblStatus.BringToFront()
$conteudo.Controls.Add($barraStatus)

function Status($t) { $lblStatus.Text = $t }
function Ocupar($t) { $script:Ocupado = $true; $lblStatus.Text = $t; $progresso.Visible = $true; $form.UseWaitCursor = $true; [Windows.Forms.Application]::DoEvents() }
function Liberar($t) { $script:Ocupado = $false; $lblStatus.Text = $t; $progresso.Visible = $false; $form.UseWaitCursor = $false }
function Esperando { if ($script:Ocupado) { [void](Msg (T 'msg.espere')); return $true }; return $false }

# Roda uma funcao deste script em segundo plano, sem travar a janela
function Executar-Async([string]$comando, [object[]]$argumentos = @()) {
    $ps = [powershell]::Create()
    $cam = $ScriptPath.Replace("'", "''")
    [void]$ps.AddScript("param(`$a, `$idi) . '$cam' -SemJanela -Idioma `$idi; $comando")
    [void]$ps.AddArgument($argumentos); [void]$ps.AddArgument($Lang)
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
    $s = Novo-Rotulo $subtitulo $FonteSub $Paleta.Suave; $s.AutoSize = $false; $s.AutoEllipsis = $true
    $s.Dock = 'Bottom'; $s.Height = px 32; $s.Padding = New-Object Windows.Forms.Padding((px 2), 0, (px 2), 0)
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

function Nome-Disco($d) { if ($d.Rotulo) { return $d.Rotulo } elseif ($d.Sistema) { return (T 'disco.sistema') } else { return (T 'disco.local') } }
function Texto-Disco($d) { return (T 'disco.combo' $d.Letra (Nome-Disco $d) (Fmt $d.Livre) (Fmt $d.Total)) }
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
$corpoInicio = Nova-Pagina 'inicio' (T 'ini.titulo') (T 'ini.sub')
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
    $cart = Novo-Cartao; $cart.Size = New-Object Drawing.Size((px 336), (px 186))
    $ic = New-Object Windows.Forms.Label; $ic.Text = [string][char]$glyph; $ic.Font = New-Object Drawing.Font($FonteIcone, 20); $ic.ForeColor = Cor $Paleta.Acento
    $ic.Location = New-Object Drawing.Point((px 18), (px 18)); $ic.Size = New-Object Drawing.Size((px 36), (px 36))
    $t = Novo-Rotulo $titulo $FonteCard; $t.Location = New-Object Drawing.Point((px 62), (px 16))
    $s = Novo-Rotulo $sub (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $s.Location = New-Object Drawing.Point((px 63), (px 41))
    $cart.Controls.AddRange(@($ic, $t, $s))
    return $cart
}

function Atualizar-Inicio {
    $fluxoInicio.SuspendLayout()
    $fluxoInicio.Controls.Clear(); $script:ItensInicio.Clear()
    $script:ListaDiscos = @(Discos)
    Nova-Secao (T 'ini.discos')
    foreach ($d in $script:ListaDiscos) {
        $usado = $d.Total - $d.Livre; $pct = if ($d.Total -gt 0) { $usado / $d.Total } else { 0 }
        $tipo = if ($d.Sistema) { 'Windows' } elseif ($d.Removivel) { (T 'disco.removivel') } else { (T 'disco.local') }
        $cart = Novo-CartaoInicio 0xEDA2 "$(LTR $d.Letra)  $(Nome-Disco $d)" "$tipo · $($d.Formato)"
        $barra = New-Object Windows.Forms.Panel; $barra.Location = New-Object Drawing.Point((px 18), (px 70)); $barra.Size = New-Object Drawing.Size((px 298), (px 10)); $barra.Tag = $pct
        $barra.Add_Paint({ param($s, $e)
            $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'; $p = [double]$s.Tag
            $g.FillPath((New-Object Drawing.SolidBrush (Cor '#E2E8F0')), (Caminho-Arredondado 0 0 ($s.Width - 1) ($s.Height - 1) 5))
            $w = [Math]::Max(($s.Height), [int](($s.Width - 1) * $p))
            $g.FillPath((New-Object Drawing.SolidBrush (Cor (Cor-Uso $p))), (Caminho-Arredondado 0 0 $w ($s.Height - 1) 5))
        })
        $l1 = Novo-Rotulo (T 'ini.usados' (Fmt $usado) (Fmt $d.Total) ('{0:P0}' -f $pct)) $FonteBase $Paleta.Texto; $l1.Location = New-Object Drawing.Point((px 18), (px 88))
        $l2 = Novo-Rotulo (T 'ini.livres' (Fmt $d.Livre)) (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $l2.Location = New-Object Drawing.Point((px 18), (px 108))
        $bA = Novo-Botao (T 'btn.analisar') 'primario' 140; $bA.Location = New-Object Drawing.Point((px 18), (px 136)); $bA.Tag = $d.Raiz
        $bL = Novo-Botao (T 'btn.limpar') 'secundario' 140; $bL.Tag = $d.Letra
        $bA.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'analisar'; Selecionar-Combo $cbDisco $this.Tag; Iniciar-Analise $this.Tag $true })
        $bL.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'limpar'; Selecionar-Combo $cbLimpDisco $this.Tag; Analisar-Limpeza })
        $cart.Controls.AddRange(@($barra, $l1, $l2, $bA, $bL))
        $bL.Location = New-Object Drawing.Point(($bA.Right + (px 10)), (px 136))
        Registrar-Inicio $cart
    }

    Nova-Secao (T 'ini.sistema')
    $st = Status-Protecao
    if ($st -and $st.Ok -and $st.Ativas -eq 0) { $tx = (T 'ini.protOk'); $cor = $Paleta.Ok }
    elseif ($st -and $st.Ativas -gt 0) { $tx = (T 'ini.protAmeacas' $st.Ativas); $cor = $Paleta.Perigo }
    elseif ($st) { $tx = (T 'ini.protDesligada'); $cor = $Paleta.Alerta }
    else { $tx = (T 'ini.protErro'); $cor = $Paleta.Alerta }
    $cS = Novo-CartaoInicio 0xEA18 (T 'ini.protecao') 'Windows Defender'
    $ls = Novo-Rotulo $tx $FonteBotao $cor; $ls.Location = New-Object Drawing.Point((px 18), (px 78))
    $ls2 = Novo-Rotulo (T 'ini.ultimaRapida' (Data $(if ($st) { $st.Rapida }))) (New-Object Drawing.Font('Segoe UI', 9)) $Paleta.Suave; $ls2.Location = New-Object Drawing.Point((px 18), (px 102))
    $bS = Novo-Botao (T 'btn.verificarSeg') 'secundario' 160; $bS.Location = New-Object Drawing.Point((px 18), (px 136))
    $bS.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'seguranca'; Rodar-Seguranca $false })
    $cS.Controls.AddRange(@($ls, $ls2, $bS)); Registrar-Inicio $cS

    $cW = Novo-CartaoInicio 0xE895 'Windows' (T 'ini.so')
    $lw = Novo-Rotulo (Info-Windows) (New-Object Drawing.Font('Segoe UI', 9.25)) $Paleta.Texto; $lw.MaximumSize = New-Object Drawing.Size((px 300), 0); $lw.Location = New-Object Drawing.Point((px 18), (px 78))
    $bW = Novo-Botao (T 'btn.procurarAtual') 'secundario' 160; $bW.Location = New-Object Drawing.Point((px 18), (px 136))
    $bW.Add_Click({ if (Esperando) { return }; Mostrar-Pagina 'atualizar'; Rodar-Busca })
    $cW.Controls.AddRange(@($lw, $bW)); Registrar-Inicio $cW

    $cO = Novo-CartaoInicio 0xE8B7 (T 'nav.organizar') (T 'ini.orgSub')
    $lo = Novo-Rotulo (T 'ini.orgTexto') (New-Object Drawing.Font('Segoe UI', 9.25)) $Paleta.Texto; $lo.MaximumSize = New-Object Drawing.Size((px 300), 0); $lo.Location = New-Object Drawing.Point((px 18), (px 78))
    $bO = Novo-Botao (T 'nav.organizar') 'secundario' 160; $bO.Location = New-Object Drawing.Point((px 18), (px 136))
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
$corpoAnal = Nova-Pagina 'analisar' (T 'anal.titulo') (T 'anal.sub')
$barAnal = Nova-Barra
$cbDisco = Novo-Combo 340
$btnAnalisar = Novo-Botao (T 'btn.analisar') 'primario'
$btnPasta = Novo-Botao (T 'anal.escolherPasta') 'secundario'
$btnVoltar = Novo-Botao (T 'anal.voltar') 'secundario'; $btnVoltar.Enabled = $false
$btnCancelar = Novo-Botao (T 'comum.cancelar') 'secundario'; $btnCancelar.Enabled = $false
$chkDup = New-Object Windows.Forms.CheckBox; $chkDup.Text = (T 'anal.chkDup'); $chkDup.AutoSize = $true; $chkDup.Checked = $true
[void](Alinhar $chkDup)
$barAnal.Controls.AddRange(@($cbDisco, $btnAnalisar, $btnPasta, $btnVoltar, $btnCancelar, $chkDup))

$barInfo = Nova-Barra
$lblLocal = Novo-Rotulo (T 'anal.dica') $FonteBotao $Paleta.Texto; [void](Alinhar $lblLocal)
$lblResumo = Novo-Rotulo '' $FonteBase $Paleta.Suave; [void](Alinhar $lblResumo)
$barInfo.Controls.AddRange(@($lblLocal, $lblResumo))

$barAbas = Nova-Barra
$script:AbasAnal = @{}
function Nova-Aba([string]$chave, [string]$texto) {
    $b = Novo-Botao $texto 'secundario'; $b.Tag = $chave
    $b.Add_Click({ Mostrar-Aba $this.Tag })
    $barAbas.Controls.Add($b); $script:AbasAnal[$chave] = @{ Botao = $b }
}
Nova-Aba 'pastas' (T 'anal.abaPastas' '')
Nova-Aba 'arquivos' (T 'anal.abaArquivos')
Nova-Aba 'dups' (T 'anal.abaDups' '')
Nova-Aba 'extr' (T 'anal.abaExtr' '')
$sep = New-Object Windows.Forms.Label; $sep.Width = px 6; $sep.Height = px 10; $barAbas.Controls.Add($sep)
$btnAbrirLocal = Novo-Botao (T 'anal.abrirLocal') 'secundario'
$btnMarcarExtras = Novo-Botao (T 'anal.marcarExtras') 'secundario'; $btnMarcarExtras.Visible = $false
$btnLixAnal = Novo-Botao (T 'anal.lixeira') 'perigo'
$barAbas.Controls.AddRange(@($btnAbrirLocal, $btnMarcarExtras, $btnLixAnal))

$cartAnal = Novo-Cartao; $cartAnal.Dock = 'Fill'
$gPastas = Nova-Grade; Coluna $gPastas 'Nome' (T 'col.pasta') 34; Coluna $gPastas 'Tam' (T 'col.tamanho') 11; Coluna $gPastas 'Uso' (T 'col.uso') 22; Coluna $gPastas 'Qtd' (T 'col.arquivos') 10; Coluna $gPastas 'Data' (T 'col.modificado') 13; Coluna $gPastas 'Caminho' 'Path' 1
$gArqs = Nova-Grade; Coluna $gArqs 'Nome' (T 'col.arquivo') 30; Coluna $gArqs 'Tam' (T 'col.tamanho') 10; Coluna $gArqs 'Pasta' (T 'col.pasta') 45; Coluna $gArqs 'Data' (T 'col.modificado') 13; Coluna $gArqs 'Caminho' 'Path' 1
$gDups = Nova-Grade; Coluna $gDups 'Grupo' (T 'col.grupo') 7; Coluna $gDups 'Nome' (T 'col.arquivo') 26; Coluna $gDups 'Tam' (T 'col.tamanho') 10; Coluna $gDups 'Pasta' (T 'col.pasta') 44; Coluna $gDups 'Data' (T 'col.modificado') 13; Coluna $gDups 'Caminho' 'Path' 1
$gExtr = Nova-Grade; Coluna $gExtr 'Nome' (T 'col.compactado') 30; Coluna $gExtr 'Tam' (T 'col.tamanho') 10; Coluna $gExtr 'Pasta' (T 'col.pastaExtr') 45; Coluna $gExtr 'Data' (T 'col.modificado') 13; Coluna $gExtr 'Caminho' 'Path' 1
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
    if ($row.Tag -and $row.Tag.Solto) { return }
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
    if (-not (Test-Path -LiteralPath $caminho)) { [void](Msg (T 'msg.naoEncontrei' $caminho) 'OK' 'Warning'); return }
    if ($limparHistorico) { $script:Historico.Clear() }
    $script:AlvoAtual = $caminho
    Ocupar (T 'anal.analisando' $caminho)
    $btnCancelar.Enabled = $true; $btnAnalisar.Enabled = $false; $btnVoltar.Enabled = $false
    $lblLocal.Text = $caminho; $lblResumo.Text = ''
    foreach ($g in $script:GradesAnal.Values) { $g.Rows.Clear() }
    $t = [ManutScan]::Start($caminho, 300, $chkDup.Checked, 50MB)
    while (-not $t.IsCompleted) {
        $fase = if ([ManutScan]::Phase -eq 1) { T 'anal.faseDups' } else { T 'anal.faseLendo' }
        $lblResumo.Text = ('{0}: {1:N0} · {2}' -f $fase, [ManutScan]::Progress, (Encurtar ([ManutScan]::Current) 60))
        [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 60
    }
    $r = $t.Result
    $gPastas.SuspendLayout()
    foreach ($e in $r.Folders) {
        $pct = if ($r.Total -gt 0) { $e.Size / $r.Total } else { 0 }
        $data = if ($e.Modified.Year -gt 1900) { $e.Modified.ToString('d') } else { '' }
        $i = $gPastas.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), [double]$pct, ('{0:N0}' -f $e.Files), $data, $e.Path))
        $gPastas.Rows[$i].Tag = [pscustomobject]@{ Bytes = $e.Size; Solto = ($e.Group -eq -1) }
    }
    $gPastas.ResumeLayout()
    foreach ($e in $r.TopFiles) { $i = $gArqs.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('d'), $e.Path)); $gArqs.Rows[$i].Tag = [pscustomobject]@{ Bytes = $e.Size; Solto = $false } }
    $extraDup = 0; $ultimoGrupo = -1
    foreach ($e in $r.Duplicates) {
        $i = $gDups.Rows.Add([object[]]@($e.Group, $e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('d'), $e.Path)); $gDups.Rows[$i].Tag = [pscustomobject]@{ Bytes = $e.Size; Solto = $false }
        if ($e.Group % 2 -eq 0) { $gDups.Rows[$i].DefaultCellStyle.BackColor = Cor $Paleta.Cabecalho }
        if ($e.Group -eq $ultimoGrupo) { $extraDup += $e.Size }; $ultimoGrupo = $e.Group
    }
    $extraExtr = 0
    foreach ($e in $r.Extracted) { $i = $gExtr.Rows.Add([object[]]@($e.Name, (Fmt $e.Size), $e.Folder, $e.Modified.ToString('d'), $e.Path)); $gExtr.Rows[$i].Tag = [pscustomobject]@{ Bytes = $e.Size; Solto = $false }; $extraExtr += $e.Size }
    $grupos = ($r.Duplicates | ForEach-Object { $_.Group } | Sort-Object -Unique).Count
    $script:AbasAnal['pastas'].Botao.Text = (T 'anal.abaPastas' "($($r.Folders.Count))")
    $script:AbasAnal['dups'].Botao.Text = (T 'anal.abaDups' "($grupos)")
    $script:AbasAnal['extr'].Botao.Text = (T 'anal.abaExtr' "($($r.Extracted.Count))")
    $resumo = (T 'anal.resumo' (Fmt $r.Total) ('{0:N0}' -f $r.FileCount))
    if ($r.Errors -gt 0) { $resumo += ' · ' + (T 'anal.semPermissao' $r.Errors) }
    if ($extraDup -gt 0) { $resumo += ' · ' + (T 'anal.dupsOcupam' (Fmt $extraDup)) }
    if ($extraExtr -gt 0) { $resumo += ' · ' + (T 'anal.extrOcupam' (Fmt $extraExtr)) }
    if ($r.Cancelled) { $resumo = (T 'anal.cancelado') + ' · ' + $resumo }
    if ($r.Error) { $resumo = (T 'comum.erro' $r.Error) }
    $lblResumo.Text = $resumo
    $btnCancelar.Enabled = $false; $btnAnalisar.Enabled = $true; $btnVoltar.Enabled = ($script:Historico.Count -gt 0)
    Liberar (T 'anal.concluida')
}

$btnAnalisar.Add_Click({ if ($cbDisco.SelectedIndex -ge 0) { Iniciar-Analise $script:ListaDiscos[$cbDisco.SelectedIndex].Raiz $true } })
$btnPasta.Add_Click({
    if (Esperando) { return }
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = (T 'anal.dlgPasta'); $dlg.ShowNewFolderButton = $false
    if ($dlg.ShowDialog() -eq 'OK') { Iniciar-Analise $dlg.SelectedPath $true }
})
$btnVoltar.Add_Click({ if ($script:Historico.Count -gt 0) { Iniciar-Analise ($script:Historico.Pop()) $false } })
$btnCancelar.Add_Click({ [ManutScan]::Cancel(); Status (T 'anal.cancelando') })

function Selecionados-Anal {
    $g = $script:GradesAnal[$script:AbaAtual]
    return @($g.SelectedRows | Where-Object { -not ($_.Tag -and $_.Tag.Solto) })
}
$btnAbrirLocal.Add_Click({
    $rows = Selecionados-Anal
    if (-not $rows) { [void](Msg (T 'msg.selecioneLinha')); return }
    $p = [string]$rows[0].Cells['Caminho'].Value
    Start-Process explorer.exe -ArgumentList "/select,`"$p`""
})
$btnMarcarExtras.Add_Click({
    $gDups.ClearSelection(); $ultimo = -1
    foreach ($row in $gDups.Rows) { $grp = [int]$row.Cells['Grupo'].Value; if ($grp -eq $ultimo) { $row.Selected = $true }; $ultimo = $grp }
    Status (T 'anal.extrasMarcadas')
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
    if (-not $rows) { [void](Msg (T 'msg.selecioneVarias')); return }
    $prot = @($rows | Where-Object { Protegido ([string]$_.Cells['Caminho'].Value) })
    if ($prot) { [void](Msg ((T 'msg.protegido') + "`n" + (($prot | ForEach-Object { $_.Cells['Caminho'].Value }) -join "`n")) 'OK' 'Warning'); return }
    $tot = 0; foreach ($r in $rows) { $tot += [double]$r.Tag.Bytes }
    $lista = ($rows | Select-Object -First 8 | ForEach-Object { '• ' + $_.Cells['Caminho'].Value }) -join "`n"
    if ($rows.Count -gt 8) { $lista += "`n" + (T 'msg.eMais' ($rows.Count - 8)) }
    if ((Msg ((T 'msg.confLixeira' $rows.Count (Fmt $tot)) + "`n`n" + $lista) 'YesNo' 'Warning') -ne 'Yes') { return }
    Ocupar (T 'anal.enviando'); $ok = 0; $g = $script:GradesAnal[$script:AbaAtual]
    foreach ($r in $rows) {
        $p = [string]$r.Cells['Caminho'].Value
        try {
            if (Test-Path -LiteralPath $p -PathType Container) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($p, 'OnlyErrorDialogs', 'SendToRecycleBin') }
            else { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($p, 'OnlyErrorDialogs', 'SendToRecycleBin') }
            $g.Rows.Remove($r); $ok++
        } catch { [void](Msg ((T 'msg.erroLixeira' $p) + "`n" + $_.Exception.Message) 'OK' 'Error') }
    }
    Liberar (T 'anal.enviados' $ok)
})

# ============================== Pagina: Limpar ================================
$corpoLimp = Nova-Pagina 'limpar' (T 'lim.titulo') (T 'lim.sub')
$barLimp = Nova-Barra
$cbLimpDisco = Novo-Combo 340
$btnAnalLimp = Novo-Botao (T 'lim.procurar') 'primario'
$btnMarcarTudo = Novo-Botao (T 'lim.marcarTudo') 'secundario'
$btnLimpar = Novo-Botao (T 'lim.apagar') 'perigo'
$lblLivre = Novo-Rotulo '' $FonteBotao $Paleta.Texto; [void](Alinhar $lblLivre)
$barLimp.Controls.AddRange(@($cbLimpDisco, $btnAnalLimp, $btnMarcarTudo, $btnLimpar, $lblLivre))
$barLimpInfo = Nova-Barra
$lblLimpInfo = Novo-Rotulo (T 'lim.info') $FonteBase $Paleta.Suave
[void](Alinhar $lblLimpInfo); $barLimpInfo.Controls.Add($lblLimpInfo)
$cartLimp = Novo-Cartao; $cartLimp.Dock = 'Fill'
$gLimp = Nova-Grade; Coluna $gLimp 'Limpar' '' 5 $false $true; Coluna $gLimp 'Item' (T 'col.item') 38; Coluna $gLimp 'Tam' (T 'col.tamanho') 10; Coluna $gLimp 'Obs' (T 'col.obs') 47
$gLimp.MultiSelect = $false
$cartLimp.Controls.Add($gLimp)
$corpoLimp.Controls.Add($cartLimp); $corpoLimp.Controls.Add($barLimpInfo); $corpoLimp.Controls.Add($barLimp)

function Letra-Limp { if ($cbLimpDisco.SelectedIndex -ge 0) { return $script:ListaDiscos[$cbLimpDisco.SelectedIndex].Letra } else { return $env:SystemDrive } }
function Atualizar-Livre { $l = Letra-Limp; $d = [IO.DriveInfo]::new($l); $lblLivre.Text = (T 'lim.livre' $l (Fmt $d.AvailableFreeSpace)) }
function Analisar-Limpeza {
    if (Esperando) { return }
    $l = Letra-Limp
    Ocupar (T 'lim.medindo' $l)
    $gLimp.Rows.Clear()
    $itens = @(Executar-Async 'Itens-Limpeza $a[0]' @($l))
    foreach ($i in ($itens | Where-Object { $_ } | Sort-Object Bytes -Descending)) {
        $idx = $gLimp.Rows.Add([object[]]@($false, $i.Item, (Fmt $i.Bytes), $i.Obs)); $gLimp.Rows[$idx].Tag = $i
    }
    Atualizar-Livre
    $tot = ($itens | Where-Object { $_ } | Measure-Object Bytes -Sum).Sum
    if ($script:ErroAsync) { Liberar (T 'comum.erro' $script:ErroAsync) }
    elseif ($gLimp.Rows.Count -eq 0) { Liberar (T 'lim.nada' $l) }
    else { Liberar (T 'lim.encontrados' $gLimp.Rows.Count (Fmt $tot)) }
}
$btnAnalLimp.Add_Click({ Analisar-Limpeza })
$cbLimpDisco.Add_SelectedIndexChanged({ $gLimp.Rows.Clear(); Atualizar-Livre })
$btnMarcarTudo.Add_Click({ foreach ($r in $gLimp.Rows) { $r.Cells['Limpar'].Value = $true } })
$btnLimpar.Add_Click({
    if (Esperando) { return }
    $gLimp.EndEdit()
    $rows = @($gLimp.Rows | Where-Object { $_.Cells['Limpar'].Value -eq $true })
    if (-not $rows) { [void](Msg (T 'msg.marqueUm')); return }
    $tot = 0; foreach ($r in $rows) { $tot += $r.Tag.Bytes }
    $abertos = @(Get-Process -Name opera, chrome, msedge, firefox, studio64 -ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Sort-Object -Unique)
    $aviso = ''; if ($abertos) { $aviso = "`n`n" + (T 'msg.abertos' ($abertos -join ', ')) }
    if ((Msg ((T 'msg.confApagar' $rows.Count (Fmt $tot)) + $aviso) 'YesNo' 'Warning') -ne 'Yes') { return }
    $l = Letra-Limp; $antes = ([IO.DriveInfo]::new($l)).AvailableFreeSpace
    Ocupar (T 'lim.apagando')
    foreach ($r in $rows) {
        $i = $r.Tag; Status (T 'lim.apagandoItem' $i.Item); [Windows.Forms.Application]::DoEvents()
        foreach ($p in $i.Caminhos) {
            if ($i.Tipo -eq 'lixeira') { Clear-RecycleBin -DriveLetter ($p.TrimEnd(':')) -Force -ErrorAction SilentlyContinue }
            elseif ($i.Tipo -eq 'conteudo') { Get-ChildItem -LiteralPath $p -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
            else { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction SilentlyContinue }
        }
        $r.Cells['Obs'].Value = (T 'lim.apagado'); $r.Cells['Limpar'].Value = $false; $r.DefaultCellStyle.ForeColor = Cor $Paleta.Suave
    }
    Atualizar-Livre
    Liberar (T 'lim.liberados' (Fmt ((([IO.DriveInfo]::new($l)).AvailableFreeSpace) - $antes)) $l)
})

# ============================ Pagina: Organizar ===============================
$corpoOrg = Nova-Pagina 'organizar' (T 'org.titulo') (T 'org.sub')
$cartCfg = Novo-Cartao; $cartCfg.Dock = 'Top'; $cartCfg.Height = px 182
$l1 = Novo-Rotulo (T 'org.origens') $FonteBotao; $l1.Location = New-Object Drawing.Point((px 18), (px 14))
$lbOrig = New-Object Windows.Forms.ListBox; $lbOrig.Location = New-Object Drawing.Point((px 18), (px 38)); $lbOrig.Size = New-Object Drawing.Size((px 410), (px 84))
$lbOrig.BorderStyle = 'FixedSingle'; $lbOrig.SelectionMode = 'MultiExtended'; $lbOrig.IntegralHeight = $false
foreach ($o in $cfg.Origens) { [void]$lbOrig.Items.Add($o) }
$bAdd = Novo-Botao (T 'org.adicionar') 'secundario' 130; $bAdd.Location = New-Object Drawing.Point((px 438), (px 38))
$bRem = Novo-Botao (T 'org.remover') 'secundario' 130; $bRem.Location = New-Object Drawing.Point((px 438), (px 82))
$l2 = Novo-Rotulo (T 'org.destino') $FonteBotao; $l2.Location = New-Object Drawing.Point((px 18), (px 140))
$txtDest = New-Object Windows.Forms.TextBox; $txtDest.Location = New-Object Drawing.Point((px 110), (px 137)); $txtDest.Size = New-Object Drawing.Size((px 318), (px 26)); $txtDest.Text = $cfg.Destino
$bDest = Novo-Botao (T 'org.escolher') 'secundario' 130; $bDest.Location = New-Object Drawing.Point((px 438), (px 132))
$l3 = Novo-Rotulo (T 'org.como') $FonteBotao; $l3.Location = New-Object Drawing.Point((px 610), (px 14))
$rbNomes = New-Object Windows.Forms.RadioButton; $rbNomes.Text = (T 'org.porNomes'); $rbNomes.AutoSize = $true; $rbNomes.Location = New-Object Drawing.Point((px 610), (px 40))
$lnkLista = New-Object Windows.Forms.LinkLabel; $lnkLista.Text = (T 'org.editarLista'); $lnkLista.AutoSize = $true; $lnkLista.Location = New-Object Drawing.Point((px 630), (px 66)); $lnkLista.LinkColor = Cor $Paleta.Acento
$rbTipo = New-Object Windows.Forms.RadioButton; $rbTipo.Text = (T 'org.porTipo'); $rbTipo.AutoSize = $true; $rbTipo.Location = New-Object Drawing.Point((px 610), (px 96))
$lDica = Novo-Rotulo (T 'org.dicaLog') (New-Object Drawing.Font('Segoe UI', 8.75)) $Paleta.Suave
$lDica.MaximumSize = New-Object Drawing.Size((px 330), 0); $lDica.Location = New-Object Drawing.Point((px 610), (px 128))
if ($cfg.Modo -eq 'tipo') { $rbTipo.Checked = $true } else { $rbNomes.Checked = $true }
$cartCfg.Controls.AddRange(@($l1, $lbOrig, $bAdd, $bRem, $l2, $txtDest, $bDest, $l3, $rbNomes, $lnkLista, $rbTipo, $lDica))

$barOrg = Nova-Barra; $barOrg.Padding = New-Object Windows.Forms.Padding(0, (px 12), 0, (px 8))
$btnAnalOrg = Novo-Botao (T 'btn.analisar') 'primario'
$btnMover = Novo-Botao (T 'org.mover') 'primario'
$btnAbrirDest = Novo-Botao (T 'org.abrirDestino') 'secundario'
$btnLixOrig = Novo-Botao (T 'org.origensLixeira') 'perigo'
$lblOrgInfo = Novo-Rotulo (T 'org.info') $FonteBase $Paleta.Suave; [void](Alinhar $lblOrgInfo)
$barOrg.Controls.AddRange(@($btnAnalOrg, $btnMover, $btnAbrirDest, $btnLixOrig, $lblOrgInfo))

$cartOrg = Novo-Cartao; $cartOrg.Dock = 'Fill'
$gOrg = Nova-Grade
Coluna $gOrg 'Mover' '' 5 $false $true; Coluna $gOrg 'Origem' (T 'col.origem') 11; Coluna $gOrg 'Item' (T 'col.item') 33; Coluna $gOrg 'Tipo' (T 'col.tipo') 7
Coluna $gOrg 'Destino' (T 'col.destino') 17 $false; Coluna $gOrg 'Regra' (T 'col.regra') 27; Coluna $gOrg 'Caminho' 'Path' 1
$gOrg.Columns['Caminho'].Visible = $false; $gOrg.Columns['Destino'].DefaultCellStyle.BackColor = Cor '#EFF6FF'
$cartOrg.Controls.Add($gOrg)
$corpoOrg.Controls.Add($cartOrg); $corpoOrg.Controls.Add($barOrg); $corpoOrg.Controls.Add($cartCfg)

function Origens { return @($lbOrig.Items | ForEach-Object { [string]$_ }) }
function Modo { if ($rbTipo.Checked) { return 'tipo' } else { return 'nomes' } }
function Salvar-Org { if ($script:SalvarDesligado) { return }; Salvar-Config (Origens) $txtDest.Text.Trim() (Modo) $cfg.Idioma }

$bAdd.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = (T 'org.dlgOrigem'); $dlg.ShowNewFolderButton = $false
    if ($dlg.ShowDialog() -eq 'OK' -and -not $lbOrig.Items.Contains($dlg.SelectedPath)) { [void]$lbOrig.Items.Add($dlg.SelectedPath); Salvar-Org }
})
$bRem.Add_Click({ foreach ($i in @($lbOrig.SelectedItems)) { $lbOrig.Items.Remove($i) }; Salvar-Org })
$bDest.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = (T 'org.dlgDestino'); $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -eq 'OK') { $txtDest.Text = $dlg.SelectedPath; Salvar-Org }
})
$lnkLista.Add_LinkClicked({ [void](Carregar-Instancias); Start-Process notepad.exe -ArgumentList "`"$ArqInst`"" })

function Analisar-Org {
    if (Esperando) { return }
    $orig = Origens; $dest = $txtDest.Text.Trim()
    if (-not $orig) { [void](Msg (T 'msg.adicioneOrigem')); return }
    Salvar-Org
    $script:ModoAnalise = Modo
    $insts = @()
    if ($script:ModoAnalise -eq 'nomes') {
        $insts = Carregar-Instancias
        if (-not $insts) { [void](Msg (T 'msg.listaVazia') 'OK' 'Warning'); return }
    }
    Ocupar (T 'org.analisando'); $gOrg.Rows.Clear(); $nOk = 0; $nAmb = 0; $faltam = @()
    foreach ($o in $orig) {
        if (-not (Test-Path -LiteralPath $o)) { $faltam += $o; continue }
        $leaf = Split-Path $o -Leaf; if (-not $leaf) { $leaf = $o.TrimEnd('\').TrimEnd(':') }
        foreach ($it in Get-ChildItem -LiteralPath $o -Force -ErrorAction SilentlyContinue) {
            if ($dest -and $it.FullName.TrimEnd('\') -eq $dest.TrimEnd('\')) { continue }
            if ($it.Name -in 'desktop.ini', 'Thumbs.db') { continue }
            if ($script:ModoAnalise -eq 'tipo') {
                if ($it.PSIsContainer) { continue }
                $cat = Categoria-Arquivo $it.Name
                [void]$gOrg.Rows.Add([object[]]@(($cat -ne 'outros'), $leaf, $it.Name, (T 'org.tipoArquivo'), (T "cat.$cat"), (T 'org.extensao' $it.Extension.ToLowerInvariant()), $it.FullName))
                if ($cat -ne 'outros') { $nOk++ } else { $nAmb++ }
            } else {
                $r = Encontrar-Instancia $it.Name (-not $it.PSIsContainer) $insts
                if (-not $r.Achou) { continue }
                $tipo = if ($it.PSIsContainer) { T 'org.tipoPasta' } else { T 'org.tipoArquivo' }
                $i = $gOrg.Rows.Add([object[]]@(($r.Instancia -ne ''), $leaf, $it.Name, $tipo, $r.Instancia, $r.Regra, $it.FullName))
                if ($r.Instancia) { $nOk++ } else { $nAmb++; $gOrg.Rows[$i].DefaultCellStyle.ForeColor = Cor $Paleta.Alerta }
            }
        }
        [Windows.Forms.Application]::DoEvents()
    }
    $txt = if ($script:ModoAnalise -eq 'tipo') { T 'org.resumoTipo' $nOk $nAmb } else { T 'org.resumoNomes' $nOk $nAmb }
    if ($faltam) { $txt += ' ' + (T 'org.naoExistem' ($faltam -join ', ')) }
    Liberar $txt
}
$btnAnalOrg.Add_Click({ Analisar-Org })

$btnMover.Add_Click({
    if (Esperando) { return }
    $gOrg.EndEdit()
    $dest = $txtDest.Text.Trim()
    if (-not $dest) { [void](Msg (T 'msg.escolhaDestino')); return }
    $rows = @($gOrg.Rows | Where-Object { $_.Cells['Mover'].Value -eq $true })
    if (-not $rows) { [void](Msg (T 'msg.nadaMarcado')); return }
    $estrutura = if ($script:ModoAnalise -eq 'tipo') { "$dest\<$(T 'col.tipo')>\" } else { "$dest\<$(T 'org.nome')>\<$(T 'col.origem')>\" }
    if ((Msg (T 'msg.confMover' $rows.Count $estrutura) 'YesNo' 'Question') -ne 'Yes') { return }
    Ocupar (T 'org.movendo' 0 0)
    New-Item -ItemType Directory -Force $dest | Out-Null
    $log = Join-Path $dest '_log_movimentacao.txt'; $ok = 0; $err = 0
    foreach ($row in $rows) {
        $alvoNome = ([string]$row.Cells['Destino'].Value).Trim()
        $src = [string]$row.Cells['Caminho'].Value; $item = [string]$row.Cells['Item'].Value
        if (-not $alvoNome) { $row.Cells['Regra'].Value = (T 'org.pulado'); continue }
        try {
            if ($script:ModoAnalise -eq 'tipo') {
                $dd = Join-Path $dest $alvoNome; $alvo = Join-Path $dd $item; $n = 2
                while (Test-Path -LiteralPath $alvo) { $alvo = Join-Path $dd ('{0} ({1}){2}' -f [IO.Path]::GetFileNameWithoutExtension($item), $n, [IO.Path]::GetExtension($item)); $n++ }
            } else {
                $dd = Join-Path (Join-Path $dest $alvoNome) ([string]$row.Cells['Origem'].Value); $alvo = Join-Path $dd $item
                if (Test-Path -LiteralPath $alvo) { throw (T 'org.jaExiste') }
            }
            New-Item -ItemType Directory -Force $dd | Out-Null
            Move-Item -LiteralPath $src -Destination $alvo -ErrorAction Stop
            Add-Content $log ("{0:yyyy-MM-dd HH:mm} OK    {1} -> {2}" -f (Get-Date), $src, $alvo) -Encoding UTF8
            $row.Cells['Regra'].Value = (T 'org.movido'); $row.Cells['Mover'].Value = $false; $row.DefaultCellStyle.ForeColor = Cor $Paleta.Ok; $ok++
        } catch {
            $err++; $row.Cells['Regra'].Value = (T 'comum.erro' $_.Exception.Message); $row.DefaultCellStyle.ForeColor = Cor $Paleta.Perigo
            Add-Content $log ("{0:yyyy-MM-dd HH:mm} ERROR {1} : {2}" -f (Get-Date), $src, $_.Exception.Message) -Encoding UTF8
        }
        Status (T 'org.movendo' $ok $err); [Windows.Forms.Application]::DoEvents()
    }
    Liberar (T 'org.movidos' $ok $err $log)
})
$btnAbrirDest.Add_Click({ $d = $txtDest.Text.Trim(); if ($d -and (Test-Path -LiteralPath $d)) { Start-Process explorer.exe -ArgumentList "`"$d`"" } else { [void](Msg (T 'msg.destinoNaoExiste')) } })
$btnLixOrig.Add_Click({
    if (Esperando) { return }
    $orig = @(Origens | Where-Object { Test-Path -LiteralPath $_ })
    if (-not $orig) { [void](Msg (T 'msg.nenhumaOrigem')); return }
    $prot = @($orig | Where-Object { Protegido $_ })
    if ($prot) { [void](Msg ((T 'msg.protegido') + "`n" + ($prot -join "`n")) 'OK' 'Warning'); return }
    Ocupar (T 'org.medindo'); $linhas = @(); $total = 0
    foreach ($o in $orig) { $b = Tamanho $o; $total += $b; $linhas += "• $o  ($(Fmt $b))" }
    Liberar ''
    $aviso = ''; if ($total -gt 20GB) { $aviso = "`n`n" + (T 'msg.lixeiraGrande' (Fmt $total)) }
    if ((Msg ((T 'msg.confOrigensLixeira') + "`n`n" + ($linhas -join "`n") + $aviso) 'YesNo' 'Warning') -ne 'Yes') { return }
    foreach ($o in $orig) {
        try { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($o, 'OnlyErrorDialogs', 'SendToRecycleBin'); $lbOrig.Items.Remove($o) }
        catch { [void](Msg ((T 'msg.erroLixeira' $o) + "`n" + $_.Exception.Message) 'OK' 'Error') }
    }
    Salvar-Org
    Status (T 'org.origensEnviadas')
})

# ============================ Pagina: Seguranca ===============================
$corpoSeg = Nova-Pagina 'seguranca' (T 'sec.titulo') (T 'sec.sub')
$barSeg = Nova-Barra
$btnSeg = Novo-Botao (T 'sec.verificar') 'primario'
$btnRap = Novo-Botao (T 'sec.rapida') 'secundario'
$btnComp = Novo-Botao (T 'sec.completa') 'secundario'
$barSeg.Controls.AddRange(@($btnSeg, $btnRap, $btnComp))
$cartSeg = Novo-Cartao; $cartSeg.Dock = 'Fill'; $cartSeg.Padding = New-Object Windows.Forms.Padding((px 16))
$rtSeg = Novo-Texto; $cartSeg.Controls.Add($rtSeg)
Mostrar-Relatorio $rtSeg ('=== ' + (T 'sec.intro1') + "`n" + (T 'sec.intro2'))
$corpoSeg.Controls.Add($cartSeg); $corpoSeg.Controls.Add($barSeg)

function Rodar-Seguranca([bool]$varredura) {
    if (Esperando) { return }
    if ($varredura) { Ocupar (T 'sec.rapidaAndamento'); $cmd = 'Start-MpScan -ScanType QuickScan; Relatorio-Seguranca' }
    else { Ocupar (T 'sec.verificando'); $cmd = 'Relatorio-Seguranca' }
    $r = Executar-Async $cmd
    if ($script:ErroAsync) { Mostrar-Relatorio $rtSeg ("!! " + (T 'comum.erro' $script:ErroAsync)); Liberar (T 'comum.erro' ''); return }
    $txt = (@($r) | Where-Object { $_ -is [string] }) -join "`r`n"
    if ($varredura) { $txt = '=== ' + (T 'sec.rapidaConcluida' (Data (Get-Date))) + "`r`n`r`n" + $txt }
    Mostrar-Relatorio $rtSeg $txt
    Liberar (T 'sec.concluida')
}
$btnSeg.Add_Click({ Rodar-Seguranca $false })
$btnRap.Add_Click({ Rodar-Seguranca $true })
$btnComp.Add_Click({
    if ((Msg (T 'sec.confCompleta') 'YesNo' 'Question') -ne 'Yes') { return }
    $mp = Join-Path $env:ProgramFiles 'Windows Defender\MpCmdRun.exe'
    if (Test-Path $mp) { Start-Process $mp -ArgumentList '-Scan -ScanType 2' -WindowStyle Hidden }
    else { [void](Start-MpScan -ScanType FullScan -AsJob) }
    Status (T 'sec.completaIniciada')
})

# ============================ Pagina: Atualizar ===============================
$corpoUpd = Nova-Pagina 'atualizar' (T 'upd.titulo') (T 'upd.sub')
$barUpd = Nova-Barra
$btnBusc = Novo-Botao (T 'btn.procurarAtual') 'primario'
$btnInstUp = Novo-Botao (T 'upd.instalarTudo') 'secundario'
$btnWU = Novo-Botao (T 'upd.abrirWU') 'secundario'
$barUpd.Controls.AddRange(@($btnBusc, $btnInstUp, $btnWU))
$cartUpd = Novo-Cartao; $cartUpd.Dock = 'Fill'; $cartUpd.Padding = New-Object Windows.Forms.Padding((px 16))
$rtUpd = Novo-Texto; $cartUpd.Controls.Add($rtUpd)
Mostrar-Relatorio $rtUpd ('=== ' + (T 'upd.intro1') + "`n" + (T 'upd.intro2'))
$corpoUpd.Controls.Add($cartUpd); $corpoUpd.Controls.Add($barUpd)

function Rodar-Busca {
    if (Esperando) { return }
    Ocupar (T 'upd.procurandoStatus')
    $r = Executar-Async 'Buscar-Atualizacoes'
    if ($script:ErroAsync) { Mostrar-Relatorio $rtUpd ("!! " + (T 'comum.erro' $script:ErroAsync)) } else { Mostrar-Relatorio $rtUpd ((@($r) | Where-Object { $_ -is [string] }) -join "`r`n") }
    Liberar (T 'upd.buscaConcluida')
}
$btnBusc.Add_Click({ Rodar-Busca })
$btnInstUp.Add_Click({
    if (Esperando) { return }
    if ((Msg (T 'upd.confInstalar') 'YesNo' 'Question') -ne 'Yes') { return }
    Ocupar (T 'upd.instalandoStatus')
    try {
        $p = Start-Process powershell.exe -Verb RunAs -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`" -InstalarAtualizacoes -Idioma $Lang"
        while (-not $p.HasExited) {
            $ult = Get-Content $LogUpd -Encoding UTF8 -ErrorAction SilentlyContinue | Select-Object -Last 1
            if ($ult) { Status ($ult -replace '^(\+\+|!!) ', '') }
            [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 200
        }
        Mostrar-Relatorio $rtUpd ('=== ' + (T 'upd.resultado') + "`n" + ((Get-Content $LogUpd -Encoding UTF8 -ErrorAction SilentlyContinue) -join "`n"))
        Liberar (T 'upd.terminada')
    } catch { Mostrar-Relatorio $rtUpd ('=== ' + (T 'comum.cancelar') + "`n" + (T 'upd.semAdmin')); Liberar (T 'comum.cancelar') }
})
$btnWU.Add_Click({ Start-Process 'ms-settings:windowsupdate' })

# ============================== Pagina: Sobre =================================
$corpoSobre = Nova-Pagina 'sobre' (T 'sobre.titulo') (T 'sobre.sub')
$cartSobre = Novo-Cartao; $cartSobre.Location = New-Object Drawing.Point(0, 0); $cartSobre.Size = New-Object Drawing.Size((px 700), (px 380))
$icoG = New-Object Windows.Forms.PictureBox; $icoG.Location = New-Object Drawing.Point((px 24), (px 24)); $icoG.Size = New-Object Drawing.Size((px 72), (px 72)); $icoG.SizeMode = 'Zoom'
if (Test-Path $ArqIcone) { try { $icoG.Image = (New-Object Drawing.Icon($ArqIcone, 128, 128)).ToBitmap() } catch {} }
$sT = Novo-Rotulo (T 'app.nome') (New-Object Drawing.Font('Segoe UI Semibold', 16)); $sT.Location = New-Object Drawing.Point((px 112), (px 28))
$sV = Novo-Rotulo (T 'sobre.versao' $Versao) $FonteBase $Paleta.Suave; $sV.Location = New-Object Drawing.Point((px 114), (px 62))
$sD = Novo-Rotulo (T 'sobre.descricao') $FonteBase $Paleta.Texto
$sD.MaximumSize = New-Object Drawing.Size((px 650), 0); $sD.Location = New-Object Drawing.Point((px 26), (px 116))
$fluxoSobre = New-Object Windows.Forms.FlowLayoutPanel; $fluxoSobre.Location = New-Object Drawing.Point((px 26), (px 270)); $fluxoSobre.Size = New-Object Drawing.Size((px 660), (px 96)); $fluxoSobre.WrapContents = $true
$bAtalho = Novo-Botao (T 'sobre.atalho') 'primario'
$bPastaApp = Novo-Botao (T 'sobre.pastaApp') 'secundario'
$bGit = Novo-Botao (T 'sobre.github') 'secundario'
$bItch = Novo-Botao (T 'sobre.itch') 'secundario'
$fluxoSobre.Controls.AddRange(@($bAtalho, $bPastaApp, $bGit, $bItch))
$cartSobre.Controls.AddRange(@($icoG, $sT, $sV, $sD, $fluxoSobre))
$corpoSobre.Controls.Add($cartSobre); Arredondar $cartSobre 10

$bAtalho.Add_Click({
    $desk = [Environment]::GetFolderPath('Desktop'); $ws = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut((Join-Path $desk ((T 'app.nome') + '.lnk')))
    if (Test-Path $ArqExe) { $lnk.TargetPath = $ArqExe; $lnk.Arguments = '' }
    else { $lnk.TargetPath = "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe"; $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`"" }
    $lnk.WorkingDirectory = $Base; $lnk.Description = (T 'app.nome')
    if (Test-Path $ArqIcone) { $lnk.IconLocation = $ArqIcone }
    $lnk.Save(); [void](Msg (T 'sobre.atalhoCriado'))
})
$bPastaApp.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$Base`"" })
$bGit.Add_Click({ Start-Process $UrlGitHub })
$bItch.Add_Click({ Start-Process $UrlItch })

# Trocar de idioma: salva e reabre o app
$cbIdioma.Add_SelectionChangeCommitted({
    $novo = $IdiomasDisponiveis[$cbIdioma.SelectedIndex]
    if ($novo -eq $Lang -or $script:Ocupado) { return }
    $cfg.Idioma = $novo
    Salvar-Config (Origens) $txtDest.Text.Trim() (Modo) $novo
    if (Test-Path $ArqExe) { Start-Process $ArqExe }
    else { Start-Process powershell.exe -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`"" }
    $form.Close()
})

# ================================== Inicio ====================================
$barraStatus.SendToBack()
Atualizar-Inicio
Preencher-Discos $cbDisco
Preencher-Discos $cbLimpDisco
Selecionar-Combo $cbLimpDisco $env:SystemDrive
Atualizar-Livre
Mostrar-Pagina 'inicio'
$form.Add_FormClosing({ [ManutScan]::Cancel() })

if ($TestarJanela) { "OK: $($script:Paginas.Count) pages, $($script:ListaDiscos.Count) disks, lang=$Lang"; $form.Dispose(); return }

if ($Captura) {
    # Gera capturas de tela das paginas (para a pagina do itch.io e o README)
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
        Analisar-Org; Capturar '4-organizar'
    }
    $form.Close(); return
}

[void]$form.ShowDialog()
