param([string]$listPath, [string]$outDir, [int]$worker = 0, [int]$workers = 1)
$NL = [Environment]::NewLine
$env:OMP_THREAD_LIMIT = '1'
try {
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
Function Await($WinRtTask, $ResultType) {
    $netTask = $asTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder,Windows.Foundation,ContentType=WindowsRuntime] | Out-Null
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
$maxDim = [Math]::Min(2500, [int][Windows.Media.Ocr.OcrEngine]::MaxImageDimension)
if ($maxDim -le 0) { $maxDim = 2500 }
$fmtBmp = [System.Drawing.Imaging.ImageFormat]::Bmp
Function Build-ProcessedImage($srcPath, $rot, $mode, $destPath) {
    $img = [System.Drawing.Image]::FromFile($srcPath)
    if ($img.PropertyIdList -contains 274) {
        $v = $img.GetPropertyItem(274).Value; $o = [int]$v[0]; if ($o -eq 0) { $o = [int]$v[1] }
        if ($o -eq 3) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
        elseif ($o -eq 6) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
        elseif ($o -eq 8) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
    }
    if ($rot -eq 270) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
    elseif ($rot -eq 90) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
    elseif ($rot -eq 180) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
    $scale = $maxDim / [Math]::Max($img.Width, $img.Height)
    $newW = [int]($img.Width * $scale); $newH = [int]($img.Height * $scale)
    $bmp = New-Object System.Drawing.Bitmap($newW, $newH)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $rect = New-Object System.Drawing.Rectangle(0, 0, $newW, $newH)
    if ($mode -eq 0) {
        $g.DrawImage($img, $rect)
    } else {
        $ia = New-Object System.Drawing.Imaging.ImageAttributes
        $cm = New-Object System.Drawing.Imaging.ColorMatrix
        $c = if ($mode -eq 1) { 1.85 } else { 2.65 }
        $b = if ($mode -eq 1) { -0.42 } else { -0.82 }
        $cm.Matrix00 = 0.30 * $c; $cm.Matrix01 = 0.30 * $c; $cm.Matrix02 = 0.30 * $c
        $cm.Matrix10 = 0.59 * $c; $cm.Matrix11 = 0.59 * $c; $cm.Matrix12 = 0.59 * $c
        $cm.Matrix20 = 0.11 * $c; $cm.Matrix21 = 0.11 * $c; $cm.Matrix22 = 0.11 * $c
        $cm.Matrix40 = $b; $cm.Matrix41 = $b; $cm.Matrix42 = $b
        $ia.SetColorMatrix($cm)
        $g.DrawImage($img, $rect, 0, 0, $img.Width, $img.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
        $ia.Dispose()
    }
    $g.Dispose(); $img.Dispose()
    $bmp.Save($destPath, $fmtBmp)
    $bmp.Dispose()
}
Function Run-OcrEngine($path) {
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    $bitmap.Dispose(); $stream.Dispose()
    $script:lastResult = $result
    $words = New-Object System.Collections.ArrayList
    foreach ($line in $result.Lines) { foreach ($w in $line.Words) {
        [void]$words.Add([PSCustomObject]@{ Text = $w.Text; X = $w.BoundingRect.X; Y = $w.BoundingRect.Y; H = $w.BoundingRect.Height })
    } }
    $outText = ''
    foreach ($mult in @(0.75, 1.45)) {
        $rows = New-Object System.Collections.ArrayList
        foreach ($w in ($words | Sort-Object Y)) {
            $placed = $false
            foreach ($r in $rows) {
                if ([Math]::Abs($w.Y - $r.Y) -le ([Math]::Max($r.H, $w.H) * $mult)) { [void]$r.Words.Add($w); $placed = $true; break }
            }
            if (-not $placed) { $lst = New-Object System.Collections.ArrayList; [void]$lst.Add($w); [void]$rows.Add([PSCustomObject]@{ Y = $w.Y; H = $w.H; Words = $lst }) }
        }
        $sp = foreach ($r in ($rows | Sort-Object Y)) { (($r.Words | Sort-Object X) | ForEach-Object { $_.Text }) -join ' ' }
        $outText += ($sp -join $NL) + $NL
    }
    $raw = $result.Lines | ForEach-Object { $_.Text }
    return $outText + $NL + '===RAW===' + $NL + ($raw -join $NL)
}
$tess = Join-Path $env:ProgramFiles 'Tesseract-OCR\tesseract.exe'
$temTess = Test-Path -LiteralPath $tess
$Q = [string][char]34
Function Save-MtrCrop($src, $cx, $cy, $w, $h, $ang, $sc, $k, $b, $thr, $dest) {
    $pad = 0
    $W = [int]($w * $sc); $H = [int]($h * $sc)
    $tmp = New-Object System.Drawing.Bitmap($W, $H)
    $g = [System.Drawing.Graphics]::FromImage($tmp); $g.Clear([System.Drawing.Color]::White)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $rr = [Math]::Sqrt($W * $W + $H * $H) / (2 * $sc) + 16
    $sx = [Math]::Max(0, [int][Math]::Floor($cx - $rr)); $sy = [Math]::Max(0, [int][Math]::Floor($cy - $rr))
    $ex = [Math]::Min($src.Width, [int][Math]::Ceiling($cx + $rr)); $ey = [Math]::Min($src.Height, [int][Math]::Ceiling($cy + $rr))
    if ((($ex - $sx) -lt 2) -or (($ey - $sy) -lt 2)) { $sx = 0; $sy = 0; $ex = $src.Width; $ey = $src.Height }
    $piece = $src.Clone((New-Object System.Drawing.Rectangle($sx, $sy, ($ex - $sx), ($ey - $sy))), $src.PixelFormat)
    $g.TranslateTransform($W / 2, $H / 2); $g.ScaleTransform($sc, $sc); $g.RotateTransform(-$ang); $g.TranslateTransform((-$cx + $sx), (-$cy + $sy))
    $g.DrawImage($piece, 0, 0, $piece.Width, $piece.Height); $g.Dispose(); $piece.Dispose()
    $bmp = New-Object System.Drawing.Bitmap(($W + 2 * $pad), ($H + 2 * $pad))
    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::White)
    $ia = New-Object System.Drawing.Imaging.ImageAttributes
    $cm = New-Object System.Drawing.Imaging.ColorMatrix
    $cm.Matrix00 = 0.30 * $k; $cm.Matrix01 = 0.30 * $k; $cm.Matrix02 = 0.30 * $k
    $cm.Matrix10 = 0.59 * $k; $cm.Matrix11 = 0.59 * $k; $cm.Matrix12 = 0.59 * $k
    $cm.Matrix20 = 0.11 * $k; $cm.Matrix21 = 0.11 * $k; $cm.Matrix22 = 0.11 * $k
    $cm.Matrix40 = $b; $cm.Matrix41 = $b; $cm.Matrix42 = $b
    $ia.SetColorMatrix($cm)
    if ($thr -gt 0) { $ia.SetThreshold($thr) }
    $g.DrawImage($tmp, (New-Object System.Drawing.Rectangle($pad, $pad, $W, $H)), 0, 0, $W, $H, [System.Drawing.GraphicsUnit]::Pixel, $ia)
    $ia.Dispose(); $g.Dispose(); $tmp.Dispose()
    $bmp.Save($dest, $fmtBmp); $bmp.Dispose()
}
# Rapidez: cada recorte vira um processo do Tesseract, todos rodando ao mesmo tempo
Function Start-Tess($img, $outBase) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $tess
    $psi.Arguments = $Q + $img + $Q + ' ' + $Q + $outBase + $Q + ' --psm 7 -l eng -c tessedit_char_whitelist=0123456789MTR: quiet'
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    return [System.Diagnostics.Process]::Start($psi)
}
Function Wait-Tess($jobs, $rotulo) {
    $saida = New-Object System.Collections.ArrayList
    foreach ($jb in $jobs) {
        [void]$jb.P.WaitForExit(60000)
        $txt = ''
        if (Test-Path -LiteralPath ($jb.O + '.txt')) { $txt = (Get-Content -LiteralPath ($jb.O + '.txt') -Raw) }
        $mm = [regex]::Match(([string]$txt -replace '\s', ''), '2[5-7]\d{8}')
        if ($mm.Success) { [void]$saida.Add($rotulo + $mm.Value) }
    }
    return ,$saida
}
# Parte 1: localiza a linha do MTR pelo resultado do OCR do Windows (já feito na
# melhor rotação, sem ler a foto de novo) e dispara os Tesseract do recorte justo
Function Start-MtrTesseract($basePath, $res, $workDir, $tag) {
    if (-not $temTess) { return $null }
    $mtr = $null; $dep = $null; $tec = $null
    foreach ($ln in $res.Lines) {
        $ws = @($ln.Words | ForEach-Object { $_.BoundingRect })
        if ($ws.Count -eq 0) { continue }
        if (($mtr -eq $null) -and ($ln.Text -match '^\W*M\W?T\W?R')) { $mtr = $ws }
        if (($dep -eq $null) -and ($ln.Text -match 'Dep[o0a]s')) { $dep = $ws }
        if (($tec -eq $null) -and ($ln.Text -match 'TECN')) { $tec = $ws }
    }
    $ref = if ($tec -ne $null) { $tec } elseif ($dep -ne $null) { $dep } else { $mtr }
    if ($ref -eq $null) { return $null }
    $ang = 0
    if ($ref.Count -ge 2) {
        $a = $ref[0]; $z = $ref[$ref.Count - 1]
        $ang = [Math]::Atan2(($z.Y + $z.Height) - ($a.Y + $a.Height), ($z.X + $z.Width) - $a.X) * 180 / [Math]::PI
        if ([Math]::Abs($ang) -gt 8) { $ang = 0 }
    }
    if (($dep -ne $null) -and ($tec -ne $null) -and ($tec[0].Y -gt $dep[0].Y)) {
        $hL = $dep[0].Height; $cy = (($dep[0].Y + $dep[0].Height) + $tec[0].Y) / 2; $x0 = ($dep[0].X + $tec[0].X) / 2
    } elseif ($mtr -ne $null) {
        $hL = $mtr[0].Height; $cy = $mtr[0].Y + $mtr[0].Height / 2; $x0 = $mtr[0].X
    } else { return $null }
    $w = 13 * $hL; $h = 2.2 * $hL
    $cx = $x0 - 0.5 * $hL + $w / 2
    $cy = $cy + [Math]::Tan($ang * [Math]::PI / 180) * ($cx - $x0)
    $jw = $null
    foreach ($ln in $res.Lines) {
        $wl = @($ln.Words)
        for ($i = 0; $i -lt $wl.Count; $i++) {
            if ($wl[$i].Text -match '^\W*M\W?T\W?R') {
                $r0 = $wl[$i].BoundingRect; $x1 = $r0.X + $r0.Width; $j = $i; $okNum = $false
                while ($j -lt $wl.Count -and $j -le $i + 3) {
                    $rj = $wl[$j].BoundingRect
                    if (($rj.X - $x1) -gt (2 * $r0.Height)) { break }
                    $x1 = $rj.X + $rj.Width
                    if (($wl[$j].Text -replace '\D', '').Length -ge 8) { $okNum = $true; break }
                    $j++
                }
                if ($okNum) { $jw = @($r0.X, $r0.Y, $x1, $r0.Height) }
                break
            }
        }
        if ($jw -ne $null) { break }
    }
    if ($jw -eq $null) {
        foreach ($ln in $res.Lines) { foreach ($wd in $ln.Words) {
            if (($jw -eq $null) -and ($wd.Text -match '^\W*2[5-7][0-9Il|]{8}\W*$')) { $r0 = $wd.BoundingRect; $jw = @(($r0.X - 0.3 * $r0.Height), $r0.Y, ($r0.X + $r0.Width), $r0.Height) }
        } }
    }
    $jobs = New-Object System.Collections.ArrayList
    if ($jw -ne $null) {
        $src = [System.Drawing.Bitmap]::FromFile($basePath)
        $jcx = ($jw[0] + $jw[2]) / 2; $jcy = $jw[1] + $jw[3] / 2
        $jLarg = ($jw[2] - $jw[0]) + 2 * $jw[3]; $jAlt = 2.2 * $jw[3]
        $n = 0
        foreach ($sc in @(2, 3, 4)) { foreach ($kk in @(1, 1.6)) {
            $n++; $bb = 0; if ($kk -gt 1) { $bb = -0.35 }
            $crop = Join-Path $workDir ($tag + '_j' + $n + '.bmp')
            Save-MtrCrop $src $jcx $jcy $jLarg $jAlt $ang $sc $kk $bb 0 $crop
            $ob = Join-Path $workDir ($tag + '_j' + $n)
            [void]$jobs.Add([PSCustomObject]@{ P = (Start-Tess $crop $ob); O = $ob })
        } }
        $src.Dispose()
    }
    return [PSCustomObject]@{ Jobs = $jobs; Base = $basePath; Dir = $workDir; Tag = $tag; Cx = $cx; Cy = $cy; W = $w; H = $h; Ang = $ang }
}
# Parte 2: recolhe as leituras; só se o recorte justo não leu nada, usa o
# recorte antigo (faixa entre Deposito e TECNO) como reserva
Function Finish-MtrTesseract($st) {
    if ($st -eq $null) { return '' }
    $saida = New-Object System.Collections.ArrayList
    if ($st.Jobs.Count -gt 0) { $saida = Wait-Tess $st.Jobs 'MTR_TESS2: ' }
    if ($saida.Count -eq 0) {
        $src = [System.Drawing.Bitmap]::FromFile($st.Base)
        $cx = $st.Cx; $cy = $st.Cy; $w = $st.W; $h = $st.H; $ang = $st.Ang
        # Estica o contraste: papel (percentil 60) -> branco, tinta (percentil 2) -> preto
        $probe = Join-Path $st.Dir ($st.Tag + '_probe.bmp')
        Save-MtrCrop $src $cx $cy $w $h $ang 1 1 0 0 $probe
        $pb = [System.Drawing.Bitmap]::FromFile($probe)
        $hist = New-Object int[] 256; $tot = 0
        for ($yy = 0; $yy -lt $pb.Height; $yy += 2) { for ($xx = 0; $xx -lt $pb.Width; $xx += 2) {
            $c = $pb.GetPixel($xx, $yy); $hist[[int](0.30 * $c.R + 0.59 * $c.G + 0.11 * $c.B)]++; $tot++ } }
        $pb.Dispose()
        $acc = 0; $lo = 0; $hi = 255
        for ($q = 0; $q -lt 256; $q++) { $acc += $hist[$q]; if ($acc -lt 0.02 * $tot) { $lo = $q }; if ($acc -lt 0.60 * $tot) { $hi = $q } }
        if ($hi -le $lo + 10) { $hi = $lo + 10 }
        $k = 255 / ($hi - $lo); $b = -$lo / ($hi - $lo)
        $jobs = New-Object System.Collections.ArrayList; $n = 0
        foreach ($sc in @(1, 1.4, 2)) { foreach ($thr in @(0, 0.43, 0.59)) {
            $n++
            $crop = Join-Path $st.Dir ($st.Tag + '_r' + $n + '.bmp')
            Save-MtrCrop $src $cx $cy $w $h $ang $sc $k $b $thr $crop
            $ob = Join-Path $st.Dir ($st.Tag + '_r' + $n)
            [void]$jobs.Add([PSCustomObject]@{ P = (Start-Tess $crop $ob); O = $ob })
        } }
        $src.Dispose()
        $saida = Wait-Tess $jobs 'MTR_TESS: '
    }
    return ($saida -join $NL)
}
# Motorista: quando o Windows não achou o rótulo Motorista (letra cinza e pequena),
# o Tesseract lê um recorte da linha logo abaixo do Peso Líquido
Function Start-MotTesseract($basePath, $res, $workDir, $tag) {
    if (-not $temTess) { return $null }
    foreach ($ln in $res.Lines) { if ($ln.Text -match 'M[o0]t[o0]r[i1lI]st') { return $null } }
    $liq = $null
    foreach ($ln in $res.Lines) { if (($liq -eq $null) -and ($ln.Text -match 'L\S?qu\S?d')) { $liq = @($ln.Words | ForEach-Object { $_.BoundingRect }) } }
    if (($liq -eq $null) -or ($liq.Count -eq 0)) { return $null }
    $a = $liq[0]; $z = $liq[$liq.Count - 1]; $hL = $a.Height
    $ang = 0
    if ($liq.Count -ge 2) {
        $ang = [Math]::Atan2(($z.Y + $z.Height) - ($a.Y + $a.Height), ($z.X + $z.Width) - $a.X) * 180 / [Math]::PI
        if ([Math]::Abs($ang) -gt 8) { $ang = 0 }
    }
    $x0 = $a.X - 1.2 * $hL; $x1 = [Math]::Max(($z.X + $z.Width + 0.5 * $hL), ($a.X + 13 * $hL))
    $cx = ($x0 + $x1) / 2
    $cy = $a.Y + 0.5 * $hL + 1.7 * $hL + [Math]::Tan($ang * [Math]::PI / 180) * ($cx - $a.X)
    $src = [System.Drawing.Bitmap]::FromFile($basePath)
    $jobs = New-Object System.Collections.ArrayList; $n = 0
    foreach ($sc in @(2, 3)) { foreach ($kk in @(1, 1.6)) {
        $n++; $bb = 0; if ($kk -gt 1) { $bb = -0.35 }
        $crop = Join-Path $workDir ($tag + '_m' + $n + '.bmp')
        Save-MtrCrop $src $cx $cy ($x1 - $x0) (1.7 * $hL) $ang $sc $kk $bb 0 $crop
        $ob = Join-Path $workDir ($tag + '_m' + $n)
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $tess
        $psi.Arguments = $Q + $crop + $Q + ' ' + $Q + $ob + $Q + ' --psm 7 -l eng quiet'
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        [void]$jobs.Add([PSCustomObject]@{ P = [System.Diagnostics.Process]::Start($psi); O = $ob })
    } }
    $src.Dispose()
    return $jobs
}
Function Finish-MotTesseract($jobs) {
    if ($jobs -eq $null) { return '' }
    $saida = New-Object System.Collections.ArrayList
    foreach ($jb in $jobs) {
        [void]$jb.P.WaitForExit(60000)
        if (Test-Path -LiteralPath ($jb.O + '.txt')) {
            $txt = ((Get-Content -LiteralPath ($jb.O + '.txt') -Raw -Encoding UTF8) -replace '\s+', ' ').Trim()
            if ($txt -ne '') { [void]$saida.Add('MOT_TESS: ' + $txt) }
        }
    }
    return ($saida -join $NL)
}
Function Score-Text($t) {
    $s = 0
    foreach ($k in @('MTR','Placa','Motorista','Entrada','Tara','Bruto','Ticket','Contrato','Residuo')) { if ($t -match $k) { $s++ } }
    return $s
}
$lista = @(Get-Content -LiteralPath $listPath -Encoding UTF8)
$idx = 0
foreach ($imagePath in $lista) {
    if ([string]::IsNullOrWhiteSpace($imagePath)) { continue }
    $idx++
    # Com vários processos, cada um lê só a sua parte das fotos
    if ((($idx - 1) % $workers) -ne $worker) { continue }
    $outFile = Join-Path $outDir ([string]$idx + '.txt')
    $tag = '_f' + $idx
    try {
        if ($engine -eq $null) { throw 'Nenhum idioma de OCR instalado no Windows.' }
        $bestRot = 0; $bestScore = -1; $combined = ''; $bestImg = $null; $bestRes = $null
        foreach ($rot in @(0, 90, 270, 180)) {
            $img = Join-Path $outDir ($tag + '_rot' + $rot + '.bmp')
            Build-ProcessedImage $imagePath $rot 0 $img
            $t = Run-OcrEngine $img
            $sc = Score-Text $t
            if ($sc -gt $bestScore) { $bestScore = $sc; $bestRot = $rot; $combined = $t; $bestImg = $img; $bestRes = $script:lastResult }
            if ($sc -ge 7) { break }
        }
        # Os Tesseract do MTR rodam enquanto o Windows lê as versões com contraste
        $st = $null
        try { $st = Start-MtrTesseract $bestImg $bestRes $outDir $tag } catch { $st = $null }
        $mot = $null
        try { $mot = Start-MotTesseract $bestImg $bestRes $outDir $tag } catch { $mot = $null }
        $tempImg = Join-Path $outDir ($tag + '_proc.bmp')
        Build-ProcessedImage $imagePath $bestRot 1 $tempImg
        $combined += $NL + '===CONTRASTE1===' + $NL + (Run-OcrEngine $tempImg)
        Build-ProcessedImage $imagePath $bestRot 2 $tempImg
        $combined += $NL + '===CONTRASTE2===' + $NL + (Run-OcrEngine $tempImg)
        $mtrTxt = ''
        try { $mtrTxt = Finish-MtrTesseract $st } catch { }
        $combined += $NL + '===MTR_TESS===' + $NL + $mtrTxt
        $motTxt = ''
        try { $motTxt = Finish-MotTesseract $mot } catch { }
        if ($motTxt -ne '') { $combined += $NL + '===MOT_TESS===' + $NL + $motTxt }
        $combined | Out-File -LiteralPath $outFile -Encoding utf8
    } catch {
        ('ERRO_OCR: ' + $_.Exception.Message) | Out-File -LiteralPath $outFile -Encoding utf8
    }
    Get-ChildItem -LiteralPath $outDir -Filter ($tag + '_*') -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
}
} finally {
    'ok' | Out-File -LiteralPath (Join-Path $outDir ('_fim' + $worker + '.txt')) -Encoding utf8
}



