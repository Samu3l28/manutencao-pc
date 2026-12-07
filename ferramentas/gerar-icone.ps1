# Gera o icone do app (icone.ico) e as imagens da pagina (docs\icone-512.png, docs\capa-itch.png).
# Uso: powershell -ExecutionPolicy Bypass -File ferramentas\gerar-icone.ps1
Add-Type -AssemblyName System.Drawing
$raiz = Split-Path -Parent (Split-Path -Parent $PSCommandPath)
$docs = Join-Path $raiz 'docs'; New-Item -ItemType Directory -Force $docs | Out-Null

$fonteIcone = 'Segoe MDL2 Assets'
if ((New-Object Drawing.Text.InstalledFontCollection).Families.Name -contains 'Segoe Fluent Icons') { $fonteIcone = 'Segoe Fluent Icons' }
function Cor($h, $a = 255) { $c = [Drawing.ColorTranslator]::FromHtml($h); [Drawing.Color]::FromArgb($a, $c) }

function Arredondado([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath; $d = $r * 2
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); return $p
}
function Glifo($g, [string]$glyph, [float]$tam, [float]$cx, [float]$cy, $pincel) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddString($glyph, (New-Object Drawing.FontFamily($fonteIcone)), 0, $tam, (New-Object Drawing.PointF(0, 0)), [Drawing.StringFormat]::GenericTypographic)
    $b = $p.GetBounds()
    $m = New-Object Drawing.Drawing2D.Matrix; $m.Translate($cx - $b.X - $b.Width / 2, $cy - $b.Y - $b.Height / 2); $p.Transform($m)
    $g.FillPath($pincel, $p)
}

function Desenhar-Icone([int]$s) {
    $bmp = New-Object Drawing.Bitmap($s, $s, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'; $g.Clear([Drawing.Color]::Transparent)
    $k = $s / 256.0
    $m = [Math]::Max(1, 8 * $k)
    $fundo = Arredondado $m $m ($s - 2 * $m) ($s - 2 * $m) (54 * $k)
    $grad = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.PointF(0, 0)), (New-Object Drawing.PointF($s, $s)), (Cor '#1D4ED8'), (Cor '#06B6D4'))
    $g.FillPath($grad, $fundo)
    # brilho suave no topo
    $g.SetClip($fundo)
    $g.FillEllipse((New-Object Drawing.SolidBrush (Cor '#FFFFFF' 28)), (-60 * $k), (-150 * $k), (380 * $k), (260 * $k))
    $g.ResetClip()
    # chave inglesa com sombra
    Glifo $g ([string][char]0xE90F) (150 * $k) (126 * $k + 4 * $k) (124 * $k + 5 * $k) (New-Object Drawing.SolidBrush (Cor '#0F172A' 70))
    Glifo $g ([string][char]0xE90F) (150 * $k) (126 * $k) (124 * $k) (New-Object Drawing.SolidBrush ([Drawing.Color]::White))
    # selo verde com check (so nos tamanhos maiores)
    if ($s -ge 32) {
        $r = 46 * $k; $cx = 190 * $k; $cy = 190 * $k
        $g.FillEllipse((New-Object Drawing.SolidBrush ([Drawing.Color]::White)), ($cx - $r - 6 * $k), ($cy - $r - 6 * $k), (2 * $r + 12 * $k), (2 * $r + 12 * $k))
        $g.FillEllipse((New-Object Drawing.SolidBrush (Cor '#22C55E')), ($cx - $r), ($cy - $r), (2 * $r), (2 * $r))
        Glifo $g ([string][char]0xE73E) (54 * $k) $cx $cy (New-Object Drawing.SolidBrush ([Drawing.Color]::White))
    }
    $g.Dispose(); return $bmp
}

function Bytes-Png($bmp) { $ms = New-Object IO.MemoryStream; $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png); return $ms.ToArray() }
function Bytes-Dib($bmp) {
    $w = $bmp.Width; $h = $bmp.Height
    $ms = New-Object IO.MemoryStream; $bw = New-Object IO.BinaryWriter($ms)
    $mascara = [int]([Math]::Ceiling($w / 32.0) * 4) * $h
    $bw.Write([int]40); $bw.Write([int]$w); $bw.Write([int]($h * 2)); $bw.Write([int16]1); $bw.Write([int16]32)
    $bw.Write([int]0); $bw.Write([int]($w * $h * 4 + $mascara)); $bw.Write([int]0); $bw.Write([int]0); $bw.Write([int]0); $bw.Write([int]0)
    $dados = $bmp.LockBits((New-Object Drawing.Rectangle(0, 0, $w, $h)), 'ReadOnly', [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $linha = New-Object byte[] ($w * 4)
    for ($y = $h - 1; $y -ge 0; $y--) {
        [Runtime.InteropServices.Marshal]::Copy([IntPtr]($dados.Scan0.ToInt64() + $y * $dados.Stride), $linha, 0, $w * 4)
        $bw.Write($linha)
    }
    $bmp.UnlockBits($dados)
    $bw.Write((New-Object byte[] $mascara)); $bw.Flush()
    return $ms.ToArray()
}

# ---- ICO multi-tamanho ----
$tamanhos = 256, 64, 48, 40, 32, 24, 20, 16
$imgs = New-Object 'System.Collections.Generic.List[byte[]]'
foreach ($t in $tamanhos) {
    $b = Desenhar-Icone $t
    if ($t -eq 256) { $imgs.Add([byte[]](Bytes-Png $b)) } else { $imgs.Add([byte[]](Bytes-Dib $b)) }
    $b.Dispose()
}
$ms = New-Object IO.MemoryStream; $bw = New-Object IO.BinaryWriter($ms)
$bw.Write([int16]0); $bw.Write([int16]1); $bw.Write([int16]$tamanhos.Count)
$offset = 6 + 16 * $tamanhos.Count
for ($i = 0; $i -lt $tamanhos.Count; $i++) {
    $t = $tamanhos[$i]; $d = $imgs[$i]
    $bw.Write([byte]($t % 256)); $bw.Write([byte]($t % 256)); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([int16]1); $bw.Write([int16]32); $bw.Write([int]$d.Length); $bw.Write([int]$offset)
    $offset += $d.Length
}
foreach ($d in $imgs) { $bw.Write($d) }
$bw.Flush(); [IO.File]::WriteAllBytes((Join-Path $raiz 'icone.ico'), $ms.ToArray())

# ---- PNG 512 ----
$b = Desenhar-Icone 512; $b.Save((Join-Path $docs 'icone-512.png'), [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()

# ---- Capa do itch.io (630x500) ----
$W = 630; $H = 500
$capa = New-Object Drawing.Bitmap($W, $H); $g = [Drawing.Graphics]::FromImage($capa)
$g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'
$g.FillRectangle((New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.Point(0, 0)), (New-Object Drawing.Point($W, $H)), (Cor '#0F172A'), (Cor '#1E3A8A'))), 0, 0, $W, $H)
$g.FillEllipse((New-Object Drawing.SolidBrush (Cor '#06B6D4' 30)), 380, -120, 360, 360)
$g.FillEllipse((New-Object Drawing.SolidBrush (Cor '#2563EB' 40)), -140, 300, 360, 360)
$ic = Desenhar-Icone 150; $g.DrawImage($ic, [int](($W - 150) / 2), 52); $ic.Dispose()
$fmt = New-Object Drawing.StringFormat; $fmt.Alignment = 'Center'
$g.DrawString('PC Maintenance', (New-Object Drawing.Font('Segoe UI Semibold', 34)), [Drawing.Brushes]::White, (New-Object Drawing.RectangleF(0, 220, $W, 60)), $fmt)
$g.DrawString("Analyze disks, find duplicates, organize folders,`nclean caches and update Windows.", (New-Object Drawing.Font('Segoe UI', 15)), (New-Object Drawing.SolidBrush (Cor '#CBD5E1')), (New-Object Drawing.RectangleF(0, 288, $W, 70)), $fmt)
$chips = 'Free', 'Open source', '12 languages', 'Windows 10 & 11'
$fc = New-Object Drawing.Font('Segoe UI Semibold', 11.5)
$larg = $chips | ForEach-Object { [int]$g.MeasureString($_, $fc).Width + 28 }
$x = ($W - (($larg | Measure-Object -Sum).Sum + 12 * ($chips.Count - 1))) / 2
for ($i = 0; $i -lt $chips.Count; $i++) {
    $g.FillPath((New-Object Drawing.SolidBrush (Cor '#FFFFFF' 28)), (Arredondado $x 392 $larg[$i] 36 18))
    $g.DrawString($chips[$i], $fc, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF($x, 400, $larg[$i], 30)), $fmt)
    $x += $larg[$i] + 12
}
$g.Dispose(); $capa.Save((Join-Path $docs 'capa-itch.png'), [Drawing.Imaging.ImageFormat]::Png); $capa.Dispose()
"Gerados: icone.ico, docs\icone-512.png, docs\capa-itch.png"
