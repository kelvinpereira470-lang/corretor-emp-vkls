Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$pastaControleCentral = "\\SERVIDOR\Compartilhado\Controle_EMP"

$form = New-Object System.Windows.Forms.Form
$form.Text = "Corretor Automatico em Lote - Arquivos EMP (VKLS)"
$form.Size = New-Object System.Drawing.Size(780, 645)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

$lblPasta = New-Object System.Windows.Forms.Label
$lblPasta.Text = "Pasta dos arquivos .emp:"
$lblPasta.Location = New-Object System.Drawing.Point(20, 15)
$lblPasta.AutoSize = $true
$form.Controls.Add($lblPasta)

$txtPasta = New-Object System.Windows.Forms.TextBox
$txtPasta.Text = "C:\Correcao_EMP"
$txtPasta.Location = New-Object System.Drawing.Point(20, 38)
$txtPasta.Size = New-Object System.Drawing.Size(520, 25)
$form.Controls.Add($txtPasta)

$btnProcurar = New-Object System.Windows.Forms.Button
$btnProcurar.Text = "Procurar..."
$btnProcurar.Location = New-Object System.Drawing.Point(550, 37)
$btnProcurar.Size = New-Object System.Drawing.Size(95, 27)
$form.Controls.Add($btnProcurar)

$btnRecarregar = New-Object System.Windows.Forms.Button
$btnRecarregar.Text = "Analisar Pasta"
$btnRecarregar.Location = New-Object System.Drawing.Point(652, 37)
$btnRecarregar.Size = New-Object System.Drawing.Size(100, 27)
$form.Controls.Add($btnRecarregar)

$chkCronologico = New-Object System.Windows.Forms.CheckBox
$chkCronologico.Text = "Descontar tempo em 2000 (ordem cronologica)"
$chkCronologico.Checked = $true
$chkCronologico.Location = New-Object System.Drawing.Point(20, 72)
$chkCronologico.Size = New-Object System.Drawing.Size(315, 22)

$lblOffset = New-Object System.Windows.Forms.Label
$lblOffset.Text = "Ajuste Sessao (seg):"
$chkSalto = New-Object System.Windows.Forms.CheckBox
$chkSalto.Text = "Nivelar saltos (+1h)"
$chkSalto.Checked = $true
$chkSalto.Location = New-Object System.Drawing.Point(340, 72)
$chkSalto.Size = New-Object System.Drawing.Size(145, 22)
$form.Controls.Add($chkSalto)

$lblOffset.Location = New-Object System.Drawing.Point(490, 74)
$lblOffset.AutoSize = $true
$form.Controls.Add($lblOffset)

$numOffset = New-Object System.Windows.Forms.NumericUpDown
$numOffset.Location = New-Object System.Drawing.Point(610, 71)
$numOffset.Size = New-Object System.Drawing.Size(60, 23)
$numOffset.Minimum = -3600
$numOffset.Maximum = 3600
$numOffset.Value = 0
$form.Controls.Add($numOffset)

$btnLimparHist = New-Object System.Windows.Forms.Button
$btnLimparHist.Text = "Liberar Reproc."
$btnLimparHist.Location = New-Object System.Drawing.Point(675, 70)
$btnLimparHist.Size = New-Object System.Drawing.Size(78, 25)
$btnLimparHist.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$form.Controls.Add($btnLimparHist)

$btnLimparHist.Add_Click({
    $hist = Join-Path (Join-Path $txtPasta.Text.Trim() "Corrigidos") "historico_hashes.txt"
    if (Test-Path $hist) { Remove-Item $hist -Force }
    Escrever-Log "[INFO] Historico de hashes limpo. Arquivos liberados para reprocessamento."
    Carregar-Grade
})
$form.Controls.Add($chkCronologico)

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Location = New-Object System.Drawing.Point(20, 100)
$grid.Size = New-Object System.Drawing.Size(732, 230)
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.RowHeadersVisible = $false
$grid.SelectionMode = "FullRowSelect"
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.AutoSizeColumnsMode = "Fill"

$colCheck = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$colCheck.HeaderText = "Corrigir"
$colCheck.FillWeight = 12
$grid.Columns.Add($colCheck) | Out-Null

$colArquivo = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colArquivo.HeaderText = "Arquivo .emp"
$colArquivo.ReadOnly = $true
$colArquivo.FillWeight = 38
$grid.Columns.Add($colArquivo) | Out-Null

$colSync = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colSync.HeaderText = "Sincronia Detectada"
$colSync.ReadOnly = $true
$colSync.FillWeight = 20
$grid.Columns.Add($colSync) | Out-Null

$colDataBase = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colDataBase.HeaderText = "Data Base (Editavel)"
$colDataBase.ReadOnly = $false
$colDataBase.FillWeight = 18
$grid.Columns.Add($colDataBase) | Out-Null

$colStatus = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colStatus.HeaderText = "Status"
$colStatus.ReadOnly = $true
$colStatus.FillWeight = 12
$grid.Columns.Add($colStatus) | Out-Null

$form.Controls.Add($grid)

$btnProcessar = New-Object System.Windows.Forms.Button
$btnProcessar.Text = "Processar Arquivos Marcados"
$btnProcessar.Location = New-Object System.Drawing.Point(20, 342)
$btnProcessar.Size = New-Object System.Drawing.Size(520, 38)
$btnProcessar.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btnProcessar.ForeColor = [System.Drawing.Color]::White
$btnProcessar.FlatStyle = "Flat"
$btnProcessar.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($btnProcessar)

$btnAbrirPasta = New-Object System.Windows.Forms.Button
$btnAbrirPasta.Text = "Abrir Pasta Corrigidos"
$btnAbrirPasta.Location = New-Object System.Drawing.Point(552, 342)
$btnAbrirPasta.Size = New-Object System.Drawing.Size(200, 38)
$btnAbrirPasta.BackColor = [System.Drawing.Color]::FromArgb(40, 167, 69)
$btnAbrirPasta.ForeColor = [System.Drawing.Color]::White
$btnAbrirPasta.FlatStyle = "Flat"
$btnAbrirPasta.Font = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($btnAbrirPasta)

$script:ultimaPastaDestino = "C:\Correcao_EMP\Corrigidos"
$btnAbrirPasta.Add_Click({
    if (Test-Path $script:ultimaPastaDestino) {
        Start-Process "explorer.exe" -ArgumentList $script:ultimaPastaDestino
    } else {
        [System.Windows.Forms.MessageBox]::Show("A pasta Corrigidos ainda nao foi criada.", "Aviso", "OK", "Information") | Out-Null
    }
})

$lblLog = New-Object System.Windows.Forms.Label
$lblLog.Text = "Log de Execucao:"
$lblLog.Location = New-Object System.Drawing.Point(20, 390)
$lblLog.AutoSize = $true
$form.Controls.Add($lblLog)

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Location = New-Object System.Drawing.Point(20, 412)
$txtLog.Size = New-Object System.Drawing.Size(732, 135)
$txtLog.Multiline = $true
$txtLog.ScrollBars = "Vertical"
$txtLog.ReadOnly = $true
$txtLog.BackColor = [System.Drawing.Color]::FromArgb(30, 30, 30)
$txtLog.ForeColor = [System.Drawing.Color]::FromArgb(220, 220, 220)
$txtLog.Font = New-Object System.Drawing.Font("Consolas", 9)
$form.Controls.Add($txtLog)

$lblRodape = New-Object System.Windows.Forms.Label
$lblRodape.Text = "Desenvolvido por Kelvin Pereira"
$lblRodape.Location = New-Object System.Drawing.Point(20, 553)
$lblRodape.Size = New-Object System.Drawing.Size(732, 20)
$lblRodape.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
$lblRodape.ForeColor = [System.Drawing.Color]::DimGray
$lblRodape.Font = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Italic)
$form.Controls.Add($lblRodape)
function Escrever-Log($mensagem) {
    $txtLog.AppendText("$mensagem`r`n")
    $txtLog.SelectionStart = $txtLog.Text.Length
    $txtLog.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function Obter-HashBytes([byte[]]$dados) {
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hashBytes = $sha256.ComputeHash($dados)
        return ([BitConverter]::ToString($hashBytes)).Replace("-", "")
    } finally {
        $sha256.Dispose()
    }
}

function Analisar-ArquivoEMP($caminhoArquivo, $usarCronologico) {
    $epochVKLS = New-Object DateTime(2000, 1, 1, 0, 0, 0)
    [uint32]$limiteAno2000 = 31622400
    [uint32]$minSync2024 = 757382400
    [uint32]$maxSync2035 = 1104537600
    [byte[]]$bytes = [System.IO.File]::ReadAllBytes($caminhoArquivo)

    $info = [PSCustomObject]@{
        ValidoParaCorrigir = $false
        Status             = "Invalido"
        SyncTexto          = "-"
        DataBaseSugerida   = ""
        Qtd2000            = 0
    }

    if ($bytes.Length -lt 36) { $info.Status = "Muito curto"; return $info }
    if ($bytes[$bytes.Length - 3] -ne 0xFF -or $bytes[$bytes.Length - 2] -ne 0xFF) { $info.Status = "Bloq. CRC"; return $info }

    $pos = 30
    [uint16]$seqEsperada = 1
    [uint32]$maxSeg2000 = 0
    $primeiraDataSync = $null
    $qtd2000 = 0

    # Verifica tambem se o HEADER (bytes 3..6) esta no ano 2000
    [uint32]$segHdr = [BitConverter]::ToUInt32($bytes, 3)
    if ($segHdr -le $limiteAno2000) {
        $qtd2000++
        if ($segHdr -gt $maxSeg2000 -and $segHdr -le 7200) { $maxSeg2000 = $segHdr }
    } elseif ($segHdr -ge $minSync2024 -and $segHdr -le $maxSync2035) {
        $primeiraDataSync = $epochVKLS.AddSeconds($segHdr)
    }

    while ($pos -lt ($bytes.Length - 6)) {
        [uint16]$seqLida = [BitConverter]::ToUInt16($bytes, $pos + 1)
        [byte]$tipoReg = $bytes[$pos + 3]
        if ($tipoReg -eq 0xFF -or $seqLida -ne $seqEsperada) { break }

        $tamReg = switch ($tipoReg) {
            0x08 { 13 }
            0x03 { 9 }
            0x05 { 16 }
            default {
                $enc = 0; [uint16]$prox = $seqEsperada + 1
                for ($b = 8; $b -le 256; $b++) {
                    if (($pos + $b + 3) -lt $bytes.Length -and [BitConverter]::ToUInt16($bytes, $pos + $b + 1) -eq $prox) { $enc = $b; break }
                }
                if ($enc -gt 0) { $enc } else { 13 }
            }
        }
        if (($pos + $tamReg) -gt $bytes.Length) { break }

        [uint32]$seg = [BitConverter]::ToUInt32($bytes, $pos + 4)
        if ($seg -le $limiteAno2000) {
            $qtd2000++
            if ($seg -gt $maxSeg2000 -and $seg -le 7200) { $maxSeg2000 = $seg }
        } elseif ($null -eq $primeiraDataSync -and $seg -ge $minSync2024 -and $seg -le $maxSync2035) {
            $primeiraDataSync = $epochVKLS.AddSeconds($seg)
        }
        $pos += $tamReg
        $seqEsperada++
    }

    if ($null -eq $primeiraDataSync) {
        for ($i = 30; $i -lt ($bytes.Length - 8); $i++) {
            [byte]$tipo = $bytes[$i + 3]
            if ($tipo -eq 0x08 -or $tipo -eq 0x03 -or $tipo -eq 0x05) {
                [uint32]$segCandidato = [BitConverter]::ToUInt32($bytes, $i + 4)
                if ($segCandidato -ge $minSync2024 -and $segCandidato -le $maxSync2035) {
                    [uint16]$seqAtual = [BitConverter]::ToUInt16($bytes, $i + 1)
                    $passo = if ($tipo -eq 0x03) { 9 } elseif ($tipo -eq 0x05) { 16 } else { 13 }
                    if (($i + $passo + 3) -lt $bytes.Length -and [BitConverter]::ToUInt16($bytes, $i + $passo + 1) -eq ($seqAtual + 1)) {
                        $primeiraDataSync = $epochVKLS.AddSeconds($segCandidato)
                        break
                    }
                }
            }
        }
    }

    $info.Qtd2000 = $qtd2000
    if ($qtd2000 -eq 0) { $info.Status = "Ja valido"; return $info }

    if ($null -ne $primeiraDataSync) {
        $info.SyncTexto = $primeiraDataSync.ToString("dd/MM/yyyy HH:mm:ss")
        if ($usarCronologico) {
            $baseCalc = $primeiraDataSync.AddSeconds(-([double]$maxSeg2000 + 1))
        } else {
            $baseCalc = New-Object DateTime($primeiraDataSync.Year, $primeiraDataSync.Month, $primeiraDataSync.Day, $primeiraDataSync.Hour, $primeiraDataSync.Minute, 0)
        }
        $info.DataBaseSugerida = $baseCalc.AddSeconds([double]$numOffset.Value).ToString("dd/MM/yyyy HH:mm:ss")
        $info.ValidoParaCorrigir = $true
        $info.Status = "Pronto ($qtd2000)"
    } else {
        $nome = [System.IO.Path]::GetFileNameWithoutExtension($caminhoArquivo)
        $achouNomeValido = $false
        if ($nome -match "_(\d{12})[a-zA-Z]?$") {
            try {
                $dtNome = [DateTime]::ParseExact($matches[1], "ddMMyyHHmmss", $null)
                if ($dtNome.Year -ge 2024) {
                    $info.SyncTexto = "Nome: " + $dtNome.ToString("dd/MM/yy HH:mm")
                    $baseCalc = if ($usarCronologico) { $dtNome.AddSeconds(-([double]$maxSeg2000 + 1)) } else { $dtNome }
                    $info.DataBaseSugerida = $baseCalc.AddSeconds([double]$numOffset.Value).ToString("dd/MM/yyyy HH:mm:ss")
                    $info.ValidoParaCorrigir = $true
                    $info.Status = "Pronto ($qtd2000)"
                    $achouNomeValido = $true
                }
            } catch {}
        }
        if (-not $achouNomeValido) {
            $dtArq = (Get-Item $caminhoArquivo).LastWriteTime
            $info.SyncTexto = "Arq: " + $dtArq.ToString("dd/MM/yy HH:mm")
            $baseCalc = if ($usarCronologico) { $dtArq.AddSeconds(-([double]$maxSeg2000 + 1)) } else { $dtArq }
            $info.DataBaseSugerida = $baseCalc.AddSeconds([double]$numOffset.Value).ToString("dd/MM/yyyy HH:mm:ss")
            $info.ValidoParaCorrigir = $true
            $info.Status = "Pronto ($qtd2000)"
        }
    }
    return $info
}
function Carregar-Grade {
    $grid.Rows.Clear()
    $pasta = $txtPasta.Text.Trim()
    if (-not (Test-Path $pasta)) { return }

    $pastaDestino = Join-Path $pasta "Corrigidos"
    $script:ultimaPastaDestino = $pastaDestino
    $arquivoHashes = Join-Path $pastaDestino "historico_hashes.txt"
    $hashes = New-Object 'System.Collections.Generic.HashSet[string]'
    if (Test-Path $arquivoHashes) {
        foreach ($h in (Get-Content -Path $arquivoHashes -ErrorAction SilentlyContinue)) {
            if (-not [string]::IsNullOrWhiteSpace($h)) { [void]$hashes.Add($h.Trim()) }
        }
    }

    $arquivos = Get-ChildItem -Path $pasta -Filter "*.emp"
    foreach ($arq in $arquivos) {
        $bytes = [System.IO.File]::ReadAllBytes($arq.FullName)
        $hash = Obter-HashBytes $bytes
        $analise = Analisar-ArquivoEMP $arq.FullName $chkCronologico.Checked

        $marcar = $analise.ValidoParaCorrigir
        $status = $analise.Status
        if ($hashes.Contains($hash)) { $marcar = $false; $status = "Ja corrigido" }

        $idx = $grid.Rows.Add($marcar, $arq.Name, $analise.SyncTexto, $analise.DataBaseSugerida, $status)
        if (-not $marcar) { $grid.Rows[$idx].DefaultCellStyle.ForeColor = [System.Drawing.Color]::Gray }
    }
    Escrever-Log "[SCAN] $($arquivos.Count) arquivo(s) .emp analisado(s) em $pasta."
}

$btnProcurar.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = "Selecione a pasta onde estao os arquivos .emp"
    if (Test-Path $txtPasta.Text) { $dialog.SelectedPath = $txtPasta.Text }
    if ($dialog.ShowDialog() -eq "OK") { $txtPasta.Text = $dialog.SelectedPath; Carregar-Grade }
})

$btnRecarregar.Add_Click({ Carregar-Grade })
$chkCronologico.Add_CheckedChanged({ Carregar-Grade }); $numOffset.Add_ValueChanged({ Carregar-Grade })

$btnProcessar.Add_Click({
    $pastaOrigem = $txtPasta.Text.Trim()
    $agora = Get-Date
    $epochVKLS = New-Object DateTime(2000, 1, 1, 0, 0, 0)
    [uint32]$limiteSegundosAno2000 = 31622400

    $selecionados = @()
    foreach ($row in $grid.Rows) { if ($row.Cells[0].Value -eq $true) { $selecionados += $row } }

    if ($selecionados.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Nenhum arquivo marcado na tabela.", "Aviso", "OK", "Information") | Out-Null; return
    }

    $resp = [System.Windows.Forms.MessageBox]::Show("Confirmar correcao em lote de $($selecionados.Count) arquivo(s)?", "Confirmar Lote", "YesNo", "Question")
    if ($resp -ne "Yes") { return }

    $btnProcessar.Enabled = $false
    $pastaDestino = Join-Path $pastaOrigem "Corrigidos"
    $script:ultimaPastaDestino = $pastaDestino
    if (!(Test-Path $pastaDestino)) { New-Item -ItemType Directory -Path $pastaDestino | Out-Null }

    $dirAuditoria = if (-not [string]::IsNullOrWhiteSpace($pastaControleCentral) -and $pastaControleCentral -notlike "\\SERVIDOR*" -and (Test-Path $pastaControleCentral)) { $pastaControleCentral } else { $pastaDestino }
    $arquivoLog = Join-Path $dirAuditoria "log_correcoes.txt"
    $arquivoHashes = Join-Path $dirAuditoria "historico_hashes.txt"
    if (!(Test-Path $arquivoHashes)) { New-Item -ItemType File -Path $arquivoHashes | Out-Null }

    $hashesProcessados = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($h in (Get-Content -Path $arquivoHashes -ErrorAction SilentlyContinue)) {
        if (-not [string]::IsNullOrWhiteSpace($h)) { [void]$hashesProcessados.Add($h.Trim()) }
    }

    $corrigidos = 0
    $usuarioAtual = "$env:COMPUTERNAME\$env:USERNAME"
    Escrever-Log "------------------------------------------------------------"

    foreach ($row in $selecionados) {
        $nomeArq = $row.Cells[1].Value.ToString()
        $textoData = $row.Cells[3].Value.ToString().Trim()
        $caminhoArq = Join-Path $pastaOrigem $nomeArq

        try { $dataObj = [DateTime]::ParseExact($textoData, "dd/MM/yyyy HH:mm:ss", $null) }
        catch { Escrever-Log "[ERRO DATA] $nomeArq -> Data invalida ($textoData)."; continue }

        if ($dataObj -gt $agora -or $dataObj.Year -lt 2024) { Escrever-Log "[BLOQUEADO DATA] $nomeArq ($textoData)."; continue }

        [byte[]]$bytes = [System.IO.File]::ReadAllBytes($caminhoArq)
        $hashOriginal = Obter-HashBytes $bytes
        if ($hashesProcessados.Contains($hashOriginal)) { Escrever-Log "[DUPLICADO] $nomeArq."; continue }

        [uint32]$novaDataBase = [uint32]($dataObj - $epochVKLS).TotalSeconds
        $registrosAlterados = 0; $pos = 30; [uint16]$seqEsperada = 1; [uint32]$ultimoSegValido = 0; [uint32]$segHeaderAtual = [BitConverter]::ToUInt32($bytes, 3); if ($segHeaderAtual -le $limiteSegundosAno2000) { [Array]::Copy([BitConverter]::GetBytes([uint32]([Math]::Max(0, ($novaDataBase + $segHeaderAtual - 10)))), 0, $bytes, 3, 4); $registrosAlterados++ }

        while ($pos -lt ($bytes.Length - 6)) {
            [uint16]$seqLida = [BitConverter]::ToUInt16($bytes, $pos + 1)
            [byte]$tipoReg = $bytes[$pos + 3]
            if ($tipoReg -eq 0xFF -or $seqLida -ne $seqEsperada) { break }

            $tamReg = switch ($tipoReg) {
                0x08 { 13 }; 0x03 { 9 }; 0x05 { 16 }
                default {
                    $enc = 0; [uint16]$prox = $seqEsperada + 1
                    for ($b = 8; $b -le 256; $b++) {
                        if (($pos + $b + 3) -lt $bytes.Length -and [BitConverter]::ToUInt16($bytes, $pos + $b + 1) -eq $prox) { $enc = $b; break }
                    }
                    if ($enc -gt 0) { $enc } else { 13 }
                }
            }
            if (($pos + $tamReg) -gt $bytes.Length) { break }

            $posData = $pos + 4
            [uint32]$segundosAtuais = [BitConverter]::ToUInt32($bytes, $posData)
            if ($segundosAtuais -le $limiteSegundosAno2000) {
                [uint32]$segundosCorrigidos = $novaDataBase + $segundosAtuais
                [Array]::Copy([BitConverter]::GetBytes($segundosCorrigidos), 0, $bytes, $posData, 4)
                $registrosAlterados++
            } elseif ($segundosAtuais -ge 757382400 -and $segundosAtuais -le 1104537600) {
                if ($chkSalto.Checked -and $ultimoSegValido -gt 0 -and $segundosAtuais -gt ($ultimoSegValido + 3600)) {
                    [uint32]$segundosNivelados = $ultimoSegValido + 1
                    [Array]::Copy([BitConverter]::GetBytes($segundosNivelados), 0, $bytes, $posData, 4)
                    $registrosAlterados++
                } else {
                    $ultimoSegValido = $segundosAtuais
                }
            }
            $pos += $tamReg; $seqEsperada++
        }

                if ($chkSalto.Checked) {
            [uint32]$refTempo = 0
            for ($k = 30; $k -lt ($bytes.Length - 8); $k++) {
                [uint16]$sAtual = [BitConverter]::ToUInt16($bytes, $k + 1)
                [byte]$tAtual = $bytes[$k + 3]
                if ($sAtual -gt 0 -and $sAtual -lt 5000 -and ($tAtual -eq 0x08 -or $tAtual -eq 0x03 -or $tAtual -eq 0x05 -or $tAtual -eq 0x0A -or $tAtual -eq 0x0B -or $tAtual -eq 0x0C -or $tAtual -eq 0x0D -or $tAtual -eq 0x0E -or $tAtual -eq 0x0F -or $tAtual -eq 0x10 -or $tAtual -eq 0x11 -or $tAtual -eq 0x12 -or $tAtual -eq 0x13)) {
                    [uint32]$ts = [BitConverter]::ToUInt32($bytes, $k + 4)
                    if ($ts -ge 757382400 -and $ts -le 1104537600) {
                        if ($refTempo -gt 0 -and $ts -gt ($refTempo + 3600)) {
                            [uint32]$tsCorrigido = $refTempo + 1
                            [Array]::Copy([BitConverter]::GetBytes($tsCorrigido), 0, $bytes, $k + 4, 4)
                            $registrosAlterados++
                        } else {
                            $refTempo = $ts
                        }
                    }
                }
                # Corrige eventos INI.JORN. (0x41) onde Seq esta em k+1..k+2, Tipo=0x41 em k+3 e Data em k+4..k+7
                # OU onde Seq esta em k..k+1, Tipo=0x41 em k+2 e Data em k+3..k+6
                if ($bytes[$k + 2] -eq 0x41) {
                    [uint16]$seq41 = [BitConverter]::ToUInt16($bytes, $k)
                    [uint32]$ts41 = [BitConverter]::ToUInt32($bytes, $k + 3)
                    if ($seq41 -gt 0 -and $seq41 -lt 5000 -and $ts41 -ge 757382400 -and $ts41 -le 1104537600) {
                        if ($refTempo -gt 0 -and $ts41 -gt ($refTempo + 3600)) {
                            [uint32]$tsCorrigido41 = $refTempo + 1
                            [Array]::Copy([BitConverter]::GetBytes($tsCorrigido41), 0, $bytes, $k + 3, 4)
                            $registrosAlterados++
                        }
                    }
                }
            }
        }

        if ($registrosAlterados -gt 0) {
            [System.IO.File]::WriteAllBytes((Join-Path $pastaDestino $nomeArq), $bytes)
            [void]$hashesProcessados.Add($hashOriginal)
            Add-Content -Path $arquivoHashes -Value $hashOriginal
            Add-Content -Path $arquivoLog -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | $usuarioAtual | CORRIGIDO | $nomeArq | Registros=$registrosAlterados | DataBase=$textoData | HASH=$hashOriginal"
            Escrever-Log "[OK] $nomeArq -> $registrosAlterados reg(s) (Base: $textoData)"
            $row.Cells[0].Value = $false; $row.Cells[4].Value = "Corrigido!"; $row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::DarkGreen
            $corrigidos++
        }
    }
    Escrever-Log "Concluido! $corrigidos arquivo(s) corrigido(s)."
    $btnProcessar.Enabled = $true
})

$form.Add_Shown({ Carregar-Grade })
[void]$form.ShowDialog()
