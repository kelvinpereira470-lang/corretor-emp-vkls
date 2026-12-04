Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$form = New-Object System.Windows.Forms.Form
$form.Text = "Corretor Automatico em Lote - Arquivos EMP (VKLS)"
$form.Size = New-Object System.Drawing.Size(780, 645)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

$lblPasta = New-Object System.Windows.Forms.Label; $lblPasta.Text = "Pasta dos arquivos .emp:"; $lblPasta.Location = New-Object System.Drawing.Point(20, 15); $lblPasta.AutoSize = $true; $form.Controls.Add($lblPasta)
$txtPasta = New-Object System.Windows.Forms.TextBox; $txtPasta.Text = "C:\Correcao_EMP"; $txtPasta.Location = New-Object System.Drawing.Point(20, 38); $txtPasta.Size = New-Object System.Drawing.Size(520, 25); $form.Controls.Add($txtPasta)
$btnProcurar = New-Object System.Windows.Forms.Button; $btnProcurar.Text = "Procurar..."; $btnProcurar.Location = New-Object System.Drawing.Point(550, 37); $btnProcurar.Size = New-Object System.Drawing.Size(95, 27); $form.Controls.Add($btnProcurar)
$btnRecarregar = New-Object System.Windows.Forms.Button; $btnRecarregar.Text = "Analisar Pasta"; $btnRecarregar.Location = New-Object System.Drawing.Point(652, 37); $btnRecarregar.Size = New-Object System.Drawing.Size(100, 27); $form.Controls.Add($btnRecarregar)

$chkCronologico = New-Object System.Windows.Forms.CheckBox; $chkCronologico.Text = "Descontar tempo em 2000 (ordem cronologica)"; $chkCronologico.Checked = $true; $chkCronologico.Location = New-Object System.Drawing.Point(20, 72); $chkCronologico.Size = New-Object System.Drawing.Size(315, 22); $form.Controls.Add($chkCronologico)
$chkSalto = New-Object System.Windows.Forms.CheckBox; $chkSalto.Text = "Nivelar saltos (+1h)"; $chkSalto.Checked = $true; $chkSalto.Location = New-Object System.Drawing.Point(340, 72); $chkSalto.Size = New-Object System.Drawing.Size(145, 22); $form.Controls.Add($chkSalto)
$lblOffset = New-Object System.Windows.Forms.Label; $lblOffset.Text = "Ajuste Sessao (seg):"; $lblOffset.Location = New-Object System.Drawing.Point(490, 74); $lblOffset.AutoSize = $true; $form.Controls.Add($lblOffset)
$numOffset = New-Object System.Windows.Forms.NumericUpDown; $numOffset.Location = New-Object System.Drawing.Point(610, 71); $numOffset.Size = New-Object System.Drawing.Size(60, 23); $numOffset.Minimum = -3600; $numOffset.Maximum = 3600; $numOffset.Value = 0; $numOffset.Visible = $false; $lblOffset.Visible = $false; $form.Controls.Add($numOffset)
$btnLimparHist = New-Object System.Windows.Forms.Button; $btnLimparHist.Text = "Liberar Reproc."; $btnLimparHist.Location = New-Object System.Drawing.Point(675, 70); $btnLimparHist.Size = New-Object System.Drawing.Size(78, 25); $btnLimparHist.Font = New-Object System.Drawing.Font("Segoe UI", 8); $form.Controls.Add($btnLimparHist)

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Location = New-Object System.Drawing.Point(20, 100); $grid.Size = New-Object System.Drawing.Size(732, 230)
$grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false; $grid.RowHeadersVisible = $false; $grid.SelectionMode = "FullRowSelect"; $grid.BackgroundColor = [System.Drawing.Color]::White; $grid.AutoSizeColumnsMode = "Fill"
$c0 = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn; $c0.HeaderText = "Corrigir"; $c0.FillWeight = 12; $grid.Columns.Add($c0) | Out-Null
$c1 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c1.HeaderText = "Arquivo .emp"; $c1.ReadOnly = $true; $c1.FillWeight = 38; $grid.Columns.Add($c1) | Out-Null
$c2 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c2.HeaderText = "Sincronia Detectada"; $c2.ReadOnly = $true; $c2.FillWeight = 20; $grid.Columns.Add($c2) | Out-Null
$c3 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c3.HeaderText = "Data Base (Editavel)"; $c3.ReadOnly = $false; $c3.FillWeight = 18; $grid.Columns.Add($c3) | Out-Null
$c4 = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $c4.HeaderText = "Status"; $c4.ReadOnly = $true; $c4.FillWeight = 12; $grid.Columns.Add($c4) | Out-Null
$form.Controls.Add($grid)

$btnProcessar = New-Object System.Windows.Forms.Button; $btnProcessar.Text = "Processar Arquivos Marcados"; $btnProcessar.Location = New-Object System.Drawing.Point(20, 342); $btnProcessar.Size = New-Object System.Drawing.Size(520, 38); $btnProcessar.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215); $btnProcessar.ForeColor = [System.Drawing.Color]::White; $btnProcessar.FlatStyle = "Flat"; $btnProcessar.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold); $form.Controls.Add($btnProcessar)
$btnAbrirPasta = New-Object System.Windows.Forms.Button; $btnAbrirPasta.Text = "Abrir Pasta Corrigidos"; $btnAbrirPasta.Location = New-Object System.Drawing.Point(552, 342); $btnAbrirPasta.Size = New-Object System.Drawing.Size(200, 38); $btnAbrirPasta.BackColor = [System.Drawing.Color]::FromArgb(40, 167, 69); $btnAbrirPasta.ForeColor = [System.Drawing.Color]::White; $btnAbrirPasta.FlatStyle = "Flat"; $btnAbrirPasta.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold); $form.Controls.Add($btnAbrirPasta)
$lblLog = New-Object System.Windows.Forms.Label; $lblLog.Text = "Log de Execucao:"; $lblLog.Location = New-Object System.Drawing.Point(20, 390); $lblLog.AutoSize = $true; $form.Controls.Add($lblLog)
$txtLog = New-Object System.Windows.Forms.TextBox; $txtLog.Location = New-Object System.Drawing.Point(20, 412); $txtLog.Size = New-Object System.Drawing.Size(732, 135); $txtLog.Multiline = $true; $txtLog.ScrollBars = "Vertical"; $txtLog.ReadOnly = $true; $txtLog.BackColor = [System.Drawing.Color]::FromArgb(30, 30, 30); $txtLog.ForeColor = [System.Drawing.Color]::FromArgb(220, 220, 220); $txtLog.Font = New-Object System.Drawing.Font("Consolas", 9); $form.Controls.Add($txtLog)
$lblRodape = New-Object System.Windows.Forms.Label; $lblRodape.Text = "Desenvolvido por Kelvin Pereira"; $lblRodape.Location = New-Object System.Drawing.Point(20, 553); $lblRodape.Size = New-Object System.Drawing.Size(732, 20); $lblRodape.TextAlign = "MiddleRight"; $lblRodape.ForeColor = [System.Drawing.Color]::DimGray; $form.Controls.Add($lblRodape)
$script:ultimaPastaDestino = "C:\Correcao_EMP\Corrigidos"
function Escrever-Log($m) { $txtLog.AppendText("$m`r`n"); $txtLog.SelectionStart = $txtLog.Text.Length; $txtLog.ScrollToCaret(); [System.Windows.Forms.Application]::DoEvents() }
function Obter-HashBytes([byte[]]$d) { $s = [System.Security.Cryptography.SHA256]::Create(); try { ([BitConverter]::ToString($s.ComputeHash($d))).Replace("-", "") } finally { $s.Dispose() } }

function Analisar-ArquivoEMP($caminhoArquivo, $usarCronologico) {
    $epochVKLS = New-Object DateTime(2000, 1, 1, 0, 0, 0)
    [uint32]$lim2000 = 31622400; [uint32]$min2024 = 757382400; [uint32]$max2035 = 1104537600
    [byte[]]$bytes = [System.IO.File]::ReadAllBytes($caminhoArquivo)
    $info = [PSCustomObject]@{ ValidoParaCorrigir = $false; Status = "Invalido"; SyncTexto = "-"; DataBaseSugerida = ""; Qtd2000 = 0 }
    if ($bytes.Length -lt 36) { $info.Status = "Muito curto"; return $info }
    if ($bytes[$bytes.Length - 3] -ne 0xFF -or $bytes[$bytes.Length - 2] -ne 0xFF) { $info.Status = "Bloq. CRC"; return $info }

    $pos = 30; [uint16]$seq = 1; [uint32]$maxSeg2000 = 0; $sync = $null; $qtd2000 = 0; $salto = $false; [uint32]$ultVal = 0
    [uint32]$segHdr = [BitConverter]::ToUInt32($bytes, 3)
    if ($segHdr -le $lim2000) { $qtd2000++; if ($segHdr -gt $maxSeg2000 -and $segHdr -le 7200) { $maxSeg2000 = $segHdr } }
    elseif ($segHdr -ge $min2024 -and $segHdr -le $max2035) { $sync = $epochVKLS.AddSeconds($segHdr) }

    while ($pos -lt ($bytes.Length - 6)) {
        [uint16]$seqL = [BitConverter]::ToUInt16($bytes, $pos + 1); [byte]$tp = $bytes[$pos + 3]
        if ($tp -eq 0xFF -or $seqL -ne $seq) { break }
        $tam = switch ($tp) { 0x08 { 13 } 0x03 { 9 } 0x05 { 16 } default {
            $enc = 0; [uint16]$px = $seq + 1
            for ($b = 8; $b -le 256; $b++) { if (($pos + $b + 3) -lt $bytes.Length -and [BitConverter]::ToUInt16($bytes, $pos + $b + 1) -eq $px) { $enc = $b; break } }
            if ($enc -gt 0) { $enc } else { 13 }
        }}
        if (($pos + $tam) -gt $bytes.Length) { break }
        [uint32]$seg = [BitConverter]::ToUInt32($bytes, $pos + 4)
        if ($seg -le $lim2000) { $qtd2000++; if ($seg -gt $maxSeg2000 -and $seg -le 7200) { $maxSeg2000 = $seg } }
        elseif ($seg -ge $min2024 -and $seg -le $max2035) {
            if ($null -eq $sync) { $sync = $epochVKLS.AddSeconds($seg) }
            if ($ultVal -gt 0 -and $seg -gt ($ultVal + 3600)) { $salto = $true }
            $ultVal = $seg
        }
        $pos += $tam; $seq++
    }

    $info.Qtd2000 = $qtd2000
    if ($qtd2000 -eq 0 -and -not $salto) {
        $info.Status = "Ja valido"
        if ($null -ne $sync) { $info.SyncTexto = $sync.ToString("dd/MM/yyyy HH:mm:ss"); $info.DataBaseSugerida = $info.SyncTexto }
        return $info
    }
    $lbl = if ($qtd2000 -gt 0) { "Pronto ($qtd2000)" } else { "Salto (+1h)" }
    if ($null -ne $sync) {
        $info.SyncTexto = $sync.ToString("dd/MM/yyyy HH:mm:ss")
        $base = if ($usarCronologico -and $qtd2000 -gt 0) { $sync.AddSeconds(-([double]$maxSeg2000 + 1)) } elseif ($qtd2000 -gt 0) { New-Object DateTime($sync.Year, $sync.Month, $sync.Day, $sync.Hour, $sync.Minute, 0) } else { $sync }
        $info.DataBaseSugerida = $base.ToString("dd/MM/yyyy HH:mm:ss"); $info.ValidoParaCorrigir = $true; $info.Status = $lbl
    } else {
        $dtArq = (Get-Item $caminhoArquivo).LastWriteTime
        $info.SyncTexto = "Arq: " + $dtArq.ToString("dd/MM/yy HH:mm")
        $base = if ($usarCronologico) { $dtArq.AddSeconds(-([double]$maxSeg2000 + 1)) } else { $dtArq }
        $info.DataBaseSugerida = $base.ToString("dd/MM/yyyy HH:mm:ss"); $info.ValidoParaCorrigir = $true; $info.Status = $lbl
    }
    return $info
}

function Carregar-Grade {
    $grid.Rows.Clear()
    $pasta = $txtPasta.Text.Trim(); if (-not (Test-Path $pasta)) { return }
    $pastaDest = Join-Path $pasta "Corrigidos"; $script:ultimaPastaDestino = $pastaDest
    $arqH = Join-Path $pastaDest "historico_hashes.txt"
    $hashes = New-Object 'System.Collections.Generic.HashSet[string]'
    if (Test-Path $arqH) { foreach ($h in (Get-Content $arqH -ErrorAction SilentlyContinue)) { if ($h.Trim()) { [void]$hashes.Add($h.Trim()) } } }
    $arqs = Get-ChildItem -Path $pasta -Filter "*.emp"
    foreach ($a in $arqs) {
        $h = Obter-HashBytes ([System.IO.File]::ReadAllBytes($a.FullName))
        $an = Analisar-ArquivoEMP $a.FullName $chkCronologico.Checked
        $m = $an.ValidoParaCorrigir; $st = $an.Status
        if ($hashes.Contains($h)) { $m = $false; $st = "Ja corrigido" }
        $idx = $grid.Rows.Add($m, $a.Name, $an.SyncTexto, $an.DataBaseSugerida, $st)
        if (-not $m) { $grid.Rows[$idx].DefaultCellStyle.ForeColor = [System.Drawing.Color]::Gray }
    }
    Escrever-Log "[SCAN] $($arqs.Count) arquivo(s) analisado(s)."
}
$btnLimparHist.Add_Click({ $h = Join-Path (Join-Path $txtPasta.Text.Trim() "Corrigidos") "historico_hashes.txt"; if (Test-Path $h) { Remove-Item $h -Force }; Escrever-Log "[INFO] Historico limpo."; Carregar-Grade })
$btnAbrirPasta.Add_Click({ if (Test-Path $script:ultimaPastaDestino) { Start-Process "explorer.exe" $script:ultimaPastaDestino } })
$btnProcurar.Add_Click({ $d = New-Object System.Windows.Forms.FolderBrowserDialog; if ($d.ShowDialog() -eq "OK") { $txtPasta.Text = $d.SelectedPath; Carregar-Grade } })
$btnRecarregar.Add_Click({ Carregar-Grade })
$chkCronologico.Add_CheckedChanged({ Carregar-Grade })

$btnProcessar.Add_Click({
    $pastaOrigem = $txtPasta.Text.Trim(); $epochVKLS = New-Object DateTime(2000, 1, 1, 0, 0, 0); [uint32]$lim2000 = 31622400
    $sels = @(); foreach ($r in $grid.Rows) { if ($r.Cells[0].Value -eq $true) { $sels += $r } }
    if ($sels.Count -eq 0) { return }
    $btnProcessar.Enabled = $false
    $pastaDest = Join-Path $pastaOrigem "Corrigidos"; if (!(Test-Path $pastaDest)) { New-Item -ItemType Directory -Path $pastaDest | Out-Null }
    $arqH = Join-Path $pastaDest "historico_hashes.txt"
    $hashes = New-Object 'System.Collections.Generic.HashSet[string]'
    if (Test-Path $arqH) { foreach ($h in (Get-Content $arqH -ErrorAction SilentlyContinue)) { if ($h.Trim()) { [void]$hashes.Add($h.Trim()) } } }

    $ok = 0
    foreach ($row in $sels) {
        $nome = $row.Cells[1].Value.ToString(); $txtDt = $row.Cells[3].Value.ToString().Trim(); $cam = Join-Path $pastaOrigem $nome
        try { $dtObj = [DateTime]::ParseExact($txtDt, "dd/MM/yyyy HH:mm:ss", $null) } catch { Escrever-Log "[ERRO DATA] $nome"; continue }
        [byte[]]$bytes = [System.IO.File]::ReadAllBytes($cam); $hOrig = Obter-HashBytes $bytes
        if ($hashes.Contains($hOrig)) { Escrever-Log "[DUPLICADO] $nome"; continue }

        [uint32]$novaBase = [Convert]::ToUInt32(($dtObj - $epochVKLS).TotalSeconds)
        [int]$offSessao = [int]$numOffset.Value
        $alt = 0; $pos = 30; [uint16]$seq = 1; [uint32]$ultVal = 0; [uint32]$menorTs = [uint32]::MaxValue

        while ($pos -lt ($bytes.Length - 6)) {
            [uint16]$seqL = [BitConverter]::ToUInt16($bytes, $pos + 1); [byte]$tp = $bytes[$pos + 3]
            if ($tp -eq 0xFF -or $seqL -ne $seq) { break }
            $tam = switch ($tp) { 0x08 { 13 } 0x03 { 9 } 0x05 { 16 } default {
                $enc = 0; [uint16]$px = $seq + 1
                for ($b = 8; $b -le 256; $b++) { if (($pos + $b + 3) -lt $bytes.Length -and [BitConverter]::ToUInt16($bytes, $pos + $b + 1) -eq $px) { $enc = $b; break } }
                if ($enc -gt 0) { $enc } else { 13 }
            }}
            if (($pos + $tam) -gt $bytes.Length) { break }
            $pData = $pos + 4; [uint32]$seg = [BitConverter]::ToUInt32($bytes, $pData); [uint32]$tsF = $seg
            if ($seg -le $lim2000) {
                $tsF = [Convert]::ToUInt32([Math]::Max(0, ([int64]$novaBase + [int64]$seg)))
                if ($offSessao -ne 0 -and ($tp -eq 0x03 -or $tp -eq 0x05 -or $tp -eq 0x04 -or $tp -eq 0x06 -or $tp -eq 0x07 -or $tp -eq 0x09 -or $tp -eq 0x0A -or $tp -eq 0x10 -or $tp -eq 0x14 -or $tp -eq 0x20 -or $tp -eq 0x40 -or $seq -gt 1)) { $tsF = [Convert]::ToUInt32([Math]::Max(0, ([int64]$tsF + $offSessao))) }
                [Array]::Copy([BitConverter]::GetBytes($tsF), 0, $bytes, $pData, 4); $alt++
            } elseif ($seg -ge 757382400 -and $seg -le 1104537600) {
                if ($chkSalto.Checked -and $ultVal -gt 0 -and $seg -gt ($ultVal + 3600)) {
                    $tsF = $ultVal + 1
                    if ($offSessao -ne 0 -and ($tp -eq 0x03 -or $tp -eq 0x05 -or $tp -eq 0x04 -or $tp -eq 0x06 -or $tp -eq 0x07 -or $tp -eq 0x09 -or $tp -eq 0x0A -or $tp -eq 0x10 -or $tp -eq 0x14 -or $tp -eq 0x20 -or $tp -eq 0x40 -or $seq -gt 1)) { $tsF = [Convert]::ToUInt32([Math]::Max(0, ([int64]$tsF + $offSessao))) }
                    [Array]::Copy([BitConverter]::GetBytes($tsF), 0, $bytes, $pData, 4); $alt++
                } else {
                    if (($tp -eq 0x03 -or $tp -eq 0x05) -and $offSessao -ne 0) {
                        $tsF = [Convert]::ToUInt32([Math]::Max(0, ([int64]$seg + $offSessao)))
                        [Array]::Copy([BitConverter]::GetBytes($tsF), 0, $bytes, $pData, 4); $alt++
                    }
                    $ultVal = $tsF
                }
            }
            if ($tsF -ge 757382400 -and $tsF -lt $menorTs) { $menorTs = $tsF }
            $pos += $tam; $seq++
        }

                if ($offSessao -ne 0) {
            for ($k = 30; $k -lt ($bytes.Length - 8); $k++) {
                [uint16]$sK = [BitConverter]::ToUInt16($bytes, $k + 1)
                [byte]$tK = $bytes[$k + 3]
                if ($sK -gt 0 -and $sK -lt 5000 -and $tK -ne 0x00 -and $tK -ne 0xFF) {
                    [uint32]$tsK = [BitConverter]::ToUInt32($bytes, $k + 4)
                    if ($tsK -ge 757382400 -and $tsK -le 1104537600) {
                        [uint32]$tsNovoK = [Convert]::ToUInt32([Math]::Max(0, ([int64]$tsK + $offSessao)))
                        [Array]::Copy([BitConverter]::GetBytes($tsNovoK), 0, $bytes, $k + 4, 4)
                        if ($tsNovoK -lt $menorTs) { $menorTs = $tsNovoK }
                        $alt++
                    }
                }
            }
        }

        [uint32]$hdrAtual = [BitConverter]::ToUInt32($bytes, 3)
        [uint32]$refHdr = if ($menorTs -lt [uint32]::MaxValue) { $menorTs } else { $novaBase }
        [uint32]$novoHdr = $hdrAtual
        if ($hdrAtual -le $lim2000 -or $hdrAtual -gt $refHdr) {
            $novoHdr = [Convert]::ToUInt32([Math]::Max(0, ([int64]$refHdr - 5)))
            [Array]::Copy([BitConverter]::GetBytes($novoHdr), 0, $bytes, 3, 4); $alt++
        }

        if ($alt -gt 0) {
            [System.IO.File]::WriteAllBytes((Join-Path $pastaDest $nome), $bytes)
            [void]$hashes.Add($hOrig); Add-Content $arqH $hOrig
            Escrever-Log "[OK] $nome -> $alt reg(s) | Header: $($epochVKLS.AddSeconds($novoHdr).ToString('dd/MM/yyyy HH:mm:ss'))"
            $row.Cells[0].Value = $false; $row.Cells[4].Value = "Corrigido!"; $ok++
        }
    }
    Escrever-Log "Concluido! $ok arquivo(s) corrigido(s)."
    $btnProcessar.Enabled = $true
})

$form.Add_Shown({ $form.Activate(); Carregar-Grade })
[void]$form.ShowDialog()


