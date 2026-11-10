<#
===============================================================================
 Backup-Automatico.ps1  -  Backup e Restauracao com interface grafica (GUI)
 feito por Danilo Americo
-------------------------------------------------------------------------------
 - Interface simples para o usuario final (WinForms, nativo do Windows)
 - Backup de: pastas do usuario, perfil completo dos navegadores
   (favoritos, extensoes, historico e SENHAS cifradas) e .PST do Outlook
 - Restauracao de volta ao local de origem (via manifest.json)
 - Barra de progresso, verificacao de tamanho e aviso de arquivos do OneDrive
 - NAO descriptografa nada: so copia/restaura arquivos. Senhas voltam a
   funcionar apenas no MESMO usuario do Windows / mesma maquina (DPAPI).

 Execucao:
   powershell -ExecutionPolicy Bypass -File .\Backup-Automatico.ps1
 ou pelo comando curto:
   irm "https://raw.githubusercontent.com/theamerico-hub/BackupPC/main/Backup-Automatico.ps1" | iex
===============================================================================
#>

#Requires -Version 5.1
$ErrorActionPreference = 'Continue'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------------------
# Estado / constantes
# ---------------------------------------------------------------------------
$script:OneDriveSkipped = New-Object System.Collections.Generic.List[string]
$script:ErrosCopia      = New-Object System.Collections.Generic.List[string]

$FA_OFFLINE  = 0x00001000
$FA_RECALL_O = 0x00040000
$FA_RECALL_D = 0x00400000

$ExclusaoNavegador = @(
    'Cache','Code Cache','GPUCache','ShaderCache','GrShaderCache',
    'Service Worker','Crashpad','Dictionaries','component_crx_cache',
    'optimization_guide_model_store','Crash Reports','GraphiteDawnCache'
)

# ---------------------------------------------------------------------------
# Utilitarios
# ---------------------------------------------------------------------------
function Format-Tamanho([long]$bytes) {
    if ($bytes -ge 1GB) { return ("{0:N2} GB" -f ($bytes/1GB)) }
    if ($bytes -ge 1MB) { return ("{0:N2} MB" -f ($bytes/1MB)) }
    if ($bytes -ge 1KB) { return ("{0:N2} KB" -f ($bytes/1KB)) }
    return "$bytes B"
}
function Test-SomenteNuvem($item) {
    $a = [int]$item.Attributes
    return ( ($a -band $FA_OFFLINE) -or ($a -band $FA_RECALL_O) -or ($a -band $FA_RECALL_D) )
}
function Test-ExcluidoNavegador($fullPath, $raiz) {
    $rel = $fullPath.Substring($raiz.Length).TrimStart('\','/')
    foreach ($ex in $ExclusaoNavegador) {
        if ($rel -like "$ex\*" -or $rel -match [regex]::Escape("\$ex\")) { return $true }
    }
    return $false
}

function Get-Jobs {
    $jobs = New-Object System.Collections.Generic.List[object]
    $local = $env:LOCALAPPDATA; $roaming = $env:APPDATA

    $pastas = @(
        @{ Sub="PastasUsuario\Desktop";    Origem=[Environment]::GetFolderPath('Desktop') }
        @{ Sub="PastasUsuario\Documentos"; Origem=[Environment]::GetFolderPath('MyDocuments') }
        @{ Sub="PastasUsuario\Downloads";  Origem=(Join-Path $env:USERPROFILE 'Downloads') }
        @{ Sub="PastasUsuario\Imagens";    Origem=[Environment]::GetFolderPath('MyPictures') }
        @{ Sub="PastasUsuario\Videos";     Origem=[Environment]::GetFolderPath('MyVideos') }
        @{ Sub="PastasUsuario\Musicas";    Origem=[Environment]::GetFolderPath('MyMusic') }
        @{ Sub="PastasUsuario\Favoritos";  Origem=[Environment]::GetFolderPath('Favorites') }
    )
    foreach ($p in $pastas) {
        if ($p.Origem -and (Test-Path $p.Origem)) {
            $jobs.Add([pscustomobject]@{ Sub=$p.Sub; Origem=$p.Origem; Filtro='*'; ExcluirCache=$false; Cat='Usuario' })
        }
    }

    $perfis = @(
        @{ Sub="Navegadores\Chrome";  Origem=(Join-Path $local 'Google\Chrome\User Data') }
        @{ Sub="Navegadores\Edge";    Origem=(Join-Path $local 'Microsoft\Edge\User Data') }
        @{ Sub="Navegadores\Brave";   Origem=(Join-Path $local 'BraveSoftware\Brave-Browser\User Data') }
        @{ Sub="Navegadores\Firefox"; Origem=(Join-Path $roaming 'Mozilla\Firefox\Profiles') }
    )
    foreach ($b in $perfis) {
        if (Test-Path $b.Origem) {
            $jobs.Add([pscustomobject]@{ Sub=$b.Sub; Origem=$b.Origem; Filtro='*'; ExcluirCache=$true; Cat='Navegadores' })
        }
    }

    $regPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
    )
    $temOutlook = $false
    foreach ($rp in $regPaths) { if (Test-Path $rp) { $temOutlook = $true } }
    if ($temOutlook) {
        foreach ($lp in @((Join-Path $local 'Microsoft\Outlook'),
                          (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Outlook Files'))) {
            if (Test-Path $lp) {
                $jobs.Add([pscustomobject]@{ Sub="Outlook"; Origem=$lp; Filtro='*.pst'; ExcluirCache=$false; Cat='Outlook' })
            }
        }
    }
    return $jobs
}

function Get-DestinoRestauracao($sub) {
    $local = $env:LOCALAPPDATA; $roaming = $env:APPDATA
    switch -Regex ($sub) {
        '^PastasUsuario\\Desktop'    { return [Environment]::GetFolderPath('Desktop') }
        '^PastasUsuario\\Documentos' { return [Environment]::GetFolderPath('MyDocuments') }
        '^PastasUsuario\\Downloads'  { return (Join-Path $env:USERPROFILE 'Downloads') }
        '^PastasUsuario\\Imagens'    { return [Environment]::GetFolderPath('MyPictures') }
        '^PastasUsuario\\Videos'     { return [Environment]::GetFolderPath('MyVideos') }
        '^PastasUsuario\\Musicas'    { return [Environment]::GetFolderPath('MyMusic') }
        '^PastasUsuario\\Favoritos'  { return [Environment]::GetFolderPath('Favorites') }
        '^Navegadores\\Chrome'       { return (Join-Path $local 'Google\Chrome\User Data') }
        '^Navegadores\\Edge'         { return (Join-Path $local 'Microsoft\Edge\User Data') }
        '^Navegadores\\Brave'        { return (Join-Path $local 'BraveSoftware\Brave-Browser\User Data') }
        '^Navegadores\\Firefox'      { return (Join-Path $roaming 'Mozilla\Firefox\Profiles') }
        '^Outlook'                   { return (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Outlook Files') }
        default                      { return $null }
    }
}

# ---------------------------------------------------------------------------
# Interface grafica
# ---------------------------------------------------------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = "Backup Automatico - feito por Danilo Americo"
$form.Size = New-Object System.Drawing.Size(640, 560)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedSingle"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

$lblTitulo = New-Object System.Windows.Forms.Label
$lblTitulo.Text = "Ferramenta de Backup e Restauracao"
$lblTitulo.Font = New-Object System.Drawing.Font("Segoe UI", 13, [System.Drawing.FontStyle]::Bold)
$lblTitulo.Location = New-Object System.Drawing.Point(20, 15)
$lblTitulo.AutoSize = $true
$form.Controls.Add($lblTitulo)

# --- Grupo: destino ---
$grpDest = New-Object System.Windows.Forms.GroupBox
$grpDest.Text = "Pasta de destino (HD externo recomendado)"
$grpDest.Location = New-Object System.Drawing.Point(20, 55)
$grpDest.Size = New-Object System.Drawing.Size(585, 70)
$form.Controls.Add($grpDest)

$txtDest = New-Object System.Windows.Forms.TextBox
$txtDest.Location = New-Object System.Drawing.Point(15, 30)
$txtDest.Size = New-Object System.Drawing.Size(440, 25)
$grpDest.Controls.Add($txtDest)

$btnProcurar = New-Object System.Windows.Forms.Button
$btnProcurar.Text = "Procurar..."
$btnProcurar.Location = New-Object System.Drawing.Point(465, 28)
$btnProcurar.Size = New-Object System.Drawing.Size(100, 27)
$grpDest.Controls.Add($btnProcurar)

# --- Grupo: o que incluir ---
$grpItens = New-Object System.Windows.Forms.GroupBox
$grpItens.Text = "O que incluir no backup"
$grpItens.Location = New-Object System.Drawing.Point(20, 135)
$grpItens.Size = New-Object System.Drawing.Size(585, 100)
$form.Controls.Add($grpItens)

$chkUsuario = New-Object System.Windows.Forms.CheckBox
$chkUsuario.Text = "Pastas do usuario (Desktop, Documentos, Downloads, Imagens, Videos, Musicas)"
$chkUsuario.Location = New-Object System.Drawing.Point(15, 25)
$chkUsuario.Size = New-Object System.Drawing.Size(560, 22); $chkUsuario.Checked = $true
$grpItens.Controls.Add($chkUsuario)

$chkNav = New-Object System.Windows.Forms.CheckBox
$chkNav.Text = "Navegadores: favoritos, extensoes, historico e senhas (Chrome/Edge/Brave/Firefox)"
$chkNav.Location = New-Object System.Drawing.Point(15, 48)
$chkNav.Size = New-Object System.Drawing.Size(560, 22); $chkNav.Checked = $true
$grpItens.Controls.Add($chkNav)

$chkOutlook = New-Object System.Windows.Forms.CheckBox
$chkOutlook.Text = "Outlook (arquivos .PST), se instalado"
$chkOutlook.Location = New-Object System.Drawing.Point(15, 71)
$chkOutlook.Size = New-Object System.Drawing.Size(560, 22); $chkOutlook.Checked = $true
$grpItens.Controls.Add($chkOutlook)

# --- Barra de progresso + status ---
$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Location = New-Object System.Drawing.Point(20, 250)
$progress.Size = New-Object System.Drawing.Size(585, 22)
$progress.Minimum = 0; $progress.Maximum = 100
$form.Controls.Add($progress)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Pronto."
$lblStatus.Location = New-Object System.Drawing.Point(20, 276)
$lblStatus.Size = New-Object System.Drawing.Size(585, 20)
$form.Controls.Add($lblStatus)

# --- Log ---
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Location = New-Object System.Drawing.Point(20, 300)
$txtLog.Size = New-Object System.Drawing.Size(585, 155)
$txtLog.Multiline = $true; $txtLog.ScrollBars = "Vertical"; $txtLog.ReadOnly = $true
$txtLog.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($txtLog)

# --- Botoes de acao ---
$btnBackup = New-Object System.Windows.Forms.Button
$btnBackup.Text = "Fazer Backup"
$btnBackup.Location = New-Object System.Drawing.Point(20, 465)
$btnBackup.Size = New-Object System.Drawing.Size(185, 40)
$btnBackup.BackColor = [System.Drawing.Color]::FromArgb(46,125,50)
$btnBackup.ForeColor = [System.Drawing.Color]::White
$btnBackup.FlatStyle = "Flat"
$form.Controls.Add($btnBackup)

$btnRestaurar = New-Object System.Windows.Forms.Button
$btnRestaurar.Text = "Restaurar Backup"
$btnRestaurar.Location = New-Object System.Drawing.Point(215, 465)
$btnRestaurar.Size = New-Object System.Drawing.Size(185, 40)
$btnRestaurar.BackColor = [System.Drawing.Color]::FromArgb(21,101,192)
$btnRestaurar.ForeColor = [System.Drawing.Color]::White
$btnRestaurar.FlatStyle = "Flat"
$form.Controls.Add($btnRestaurar)

$btnSair = New-Object System.Windows.Forms.Button
$btnSair.Text = "Sair"
$btnSair.Location = New-Object System.Drawing.Point(505, 465)
$btnSair.Size = New-Object System.Drawing.Size(100, 40)
$btnSair.FlatStyle = "Flat"
$form.Controls.Add($btnSair)

# ---------------------------------------------------------------------------
# Funcoes de apoio da UI
# ---------------------------------------------------------------------------
function Log($msg) {
    $txtLog.AppendText(("[{0}] {1}`r`n" -f (Get-Date -Format "HH:mm:ss"), $msg))
    [System.Windows.Forms.Application]::DoEvents()
}
function Set-Status($pct, $txt) {
    if ($pct -ge 0) { $progress.Value = [math]::Min(100, [math]::Max(0, [int]$pct)) }
    if ($txt) { $lblStatus.Text = $txt }
    [System.Windows.Forms.Application]::DoEvents()
}
function Set-Ocupado($ocupado) {
    $btnBackup.Enabled = -not $ocupado
    $btnRestaurar.Enabled = -not $ocupado
    $btnProcurar.Enabled = -not $ocupado
    [System.Windows.Forms.Application]::DoEvents()
}

# ---------------------------------------------------------------------------
# Evento: Procurar pasta
# ---------------------------------------------------------------------------
$btnProcurar.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Selecione a pasta/HD externo"
    $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtDest.Text = $dlg.SelectedPath }
})

# ---------------------------------------------------------------------------
# Evento: Fazer Backup
# ---------------------------------------------------------------------------
$btnBackup.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtDest.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Escolha a pasta de destino primeiro.","Atencao",0,48) | Out-Null; return
    }
    $aviso = [System.Windows.Forms.MessageBox]::Show(
        "FECHE os navegadores e o Outlook antes de continuar, senao alguns arquivos (incluindo senhas) podem ficar travados.`n`nContinuar?",
        "Antes de comecar", 4, 48)
    if ($aviso -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    Set-Ocupado $true
    $script:OneDriveSkipped = New-Object System.Collections.Generic.List[string]
    $script:ErrosCopia      = New-Object System.Collections.Generic.List[string]
    $txtLog.Clear()

    try {
        $carimbo = Get-Date -Format "yyyy-MM-dd_HH-mm"
        $destino = Join-Path $txtDest.Text ("Backup_{0}_{1}" -f $env:COMPUTERNAME, $carimbo)
        New-Item -ItemType Directory -Path $destino -Force | Out-Null
        Log "Destino: $destino"

        $cats = @()
        if ($chkUsuario.Checked) { $cats += 'Usuario' }
        if ($chkNav.Checked)     { $cats += 'Navegadores' }
        if ($chkOutlook.Checked) { $cats += 'Outlook' }

        Log "Mapeando arquivos..."
        Set-Status 0 "Mapeando arquivos (pode demorar)..."
        $jobs = Get-Jobs | Where-Object { $cats -contains $_.Cat }
        $itens = New-Object System.Collections.Generic.List[object]
        foreach ($job in $jobs) {
            Log "  + $($job.Sub)"
            $destSub = Join-Path $destino $job.Sub
            Get-ChildItem -LiteralPath $job.Origem -Recurse -File -Force -Filter $job.Filtro -ErrorAction SilentlyContinue |
            ForEach-Object {
                if (Test-SomenteNuvem $_) { $script:OneDriveSkipped.Add($_.FullName); return }
                if ($job.ExcluirCache -and (Test-ExcluidoNavegador $_.FullName $job.Origem)) { return }
                $rel = $_.FullName.Substring($job.Origem.Length).TrimStart('\','/')
                $itens.Add([pscustomobject]@{ Source=$_.FullName; Target=(Join-Path $destSub $rel); Length=$_.Length })
            }
        }

        $total = ($itens | Measure-Object -Property Length -Sum).Sum; if (-not $total) { $total = 0 }
        Log ("Copiando {0} arquivos ({1})" -f $itens.Count, (Format-Tamanho $total))
        $copiado = [long]0; $n = 0
        foreach ($it in $itens) {
            $n++
            try {
                $dir = Split-Path $it.Target -Parent
                if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                Copy-Item -LiteralPath $it.Source -Destination $it.Target -Force -ErrorAction Stop
                $copiado += $it.Length
            } catch { $script:ErrosCopia.Add("$($it.Source) -> $($_.Exception.Message)") }
            if ($total -gt 0) {
                Set-Status (($copiado/$total)*100) ("{0}/{1} | {2} de {3}" -f $n,$itens.Count,(Format-Tamanho $copiado),(Format-Tamanho $total))
            }
        }

        # Manifesto
        $subs = $jobs | Select-Object -ExpandProperty Sub -Unique
        $manifest = foreach ($s in $subs) { [pscustomobject]@{ Sub=$s; Destino=(Get-DestinoRestauracao $s) } }
        [pscustomobject]@{ Computador=$env:COMPUTERNAME; Usuario=$env:USERNAME; Data=(Get-Date -Format 'o'); Itens=@($manifest) } |
            ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $destino 'manifest.json') -Encoding UTF8

        # Verificacao de tamanho
        $destBytes = (Get-ChildItem $destino -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
        if (-not $destBytes) { $destBytes = 0 }
        Log ("Verificacao: origem {0} / destino {1}" -f (Format-Tamanho $total), (Format-Tamanho $destBytes))
        if ([math]::Abs($total - $destBytes) -le 1MB) { Log "OK - tamanho confere." }
        else { Log "ATENCAO - diferenca de tamanho (veja OneDrive/erros)." }

        if ($script:OneDriveSkipped.Count -gt 0) {
            Log ("{0} arquivo(s) NAO copiados por estarem so no OneDrive - continuam salvos la." -f $script:OneDriveSkipped.Count)
        }
        if ($script:ErrosCopia.Count -gt 0) { Log ("{0} arquivo(s) com erro." -f $script:ErrosCopia.Count) }

        # Relatorio txt
        $rel = Join-Path $destino "RELATORIO_BACKUP.txt"
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("RELATORIO DE BACKUP - $env:COMPUTERNAME / $env:USERNAME - $(Get-Date)")
        [void]$sb.AppendLine(""); [void]$sb.AppendLine("== SOMENTE NA NUVEM (OneDrive) ==")
        foreach ($f in $script:OneDriveSkipped) { [void]$sb.AppendLine($f) }
        [void]$sb.AppendLine(""); [void]$sb.AppendLine("== ERROS ==")
        foreach ($e in $script:ErrosCopia) { [void]$sb.AppendLine($e) }
        $sb.ToString() | Set-Content -LiteralPath $rel -Encoding UTF8

        Set-Status 100 "Backup concluido!"
        Log "BACKUP CONCLUIDO!"
        [System.Windows.Forms.MessageBox]::Show("Backup concluido com sucesso!","Pronto",0,64) | Out-Null
    } catch {
        Log "ERRO: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Ocorreu um erro: $($_.Exception.Message)","Erro",0,16) | Out-Null
    } finally {
        Set-Ocupado $false
    }
})

# ---------------------------------------------------------------------------
# Evento: Restaurar
# ---------------------------------------------------------------------------
$btnRestaurar.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Selecione a pasta do backup (Backup_...) que contem o manifest.json"
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $root = $dlg.SelectedPath
    $mf = Join-Path $root 'manifest.json'
    if (-not (Test-Path $mf)) {
        [System.Windows.Forms.MessageBox]::Show("manifest.json nao encontrado nessa pasta.","Atencao",0,48) | Out-Null; return
    }
    $conf = [System.Windows.Forms.MessageBox]::Show(
        "Isso vai SOBRESCREVER os arquivos atuais com os do backup.`nFECHE navegadores e Outlook antes.`n`nSenhas so voltam no mesmo usuario/maquina.`n`nContinuar?",
        "Confirmar restauracao", 4, 48)
    if ($conf -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    Set-Ocupado $true
    $script:ErrosCopia = New-Object System.Collections.Generic.List[string]
    $txtLog.Clear()
    try {
        $manifest = Get-Content -LiteralPath $mf -Raw | ConvertFrom-Json
        $itens = New-Object System.Collections.Generic.List[object]
        foreach ($entry in $manifest.Itens) {
            $origemBk = Join-Path $root $entry.Sub
            if (-not $entry.Destino) { Log "(pulado, sem destino) $($entry.Sub)"; continue }
            if (-not (Test-Path $origemBk)) { continue }
            Log "  + $($entry.Sub) -> $($entry.Destino)"
            Get-ChildItem -LiteralPath $origemBk -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
                $rel = $_.FullName.Substring($origemBk.Length).TrimStart('\','/')
                $itens.Add([pscustomobject]@{ Source=$_.FullName; Target=(Join-Path $entry.Destino $rel); Length=$_.Length })
            }
        }
        $total = ($itens | Measure-Object -Property Length -Sum).Sum; if (-not $total) { $total = 0 }
        Log ("Restaurando {0} arquivos ({1})" -f $itens.Count, (Format-Tamanho $total))
        $feito = [long]0; $n = 0
        foreach ($it in $itens) {
            $n++
            try {
                $dir = Split-Path $it.Target -Parent
                if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                Copy-Item -LiteralPath $it.Source -Destination $it.Target -Force -ErrorAction Stop
                $feito += $it.Length
            } catch { $script:ErrosCopia.Add("$($it.Source) -> $($_.Exception.Message)") }
            if ($total -gt 0) {
                Set-Status (($feito/$total)*100) ("{0}/{1} | {2} de {3}" -f $n,$itens.Count,(Format-Tamanho $feito),(Format-Tamanho $total))
            }
        }
        Set-Status 100 "Restauracao concluida!"
        Log "RESTAURACAO CONCLUIDA!"
        if ($script:ErrosCopia.Count -gt 0) { Log ("{0} arquivo(s) com erro." -f $script:ErrosCopia.Count) }
        [System.Windows.Forms.MessageBox]::Show("Restauracao concluida!`nSe restaurou PSTs, reabra-os no Outlook (Arquivo > Abrir).","Pronto",0,64) | Out-Null
    } catch {
        Log "ERRO: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Ocorreu um erro: $($_.Exception.Message)","Erro",0,16) | Out-Null
    } finally {
        Set-Ocupado $false
    }
})

$btnSair.Add_Click({ $form.Close() })

[void]$form.ShowDialog()
