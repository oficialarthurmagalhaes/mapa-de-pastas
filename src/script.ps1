$ErrorActionPreference = 'Stop'

# =====================================================================
#  VARREDURA
#  Somente leitura: nada e criado, alterado ou apagado na pasta varrida.
# =====================================================================

# Observacoes gravadas por item (campo 5 de cada linha):
#   0 normal | 1 atalho/juncao | 2 sem acesso | 3 ignorada | 4 limite de niveis
function Invoke-Varredura {
    param(
        [string]$Raiz,
        [bool]$ComArquivos,
        [bool]$ComOcultos,
        [int]$MaxNiveis,          # 0 = sem limite
        [string[]]$Ignorar,
        [scriptblock]$Progresso,  # recebe (quantidade, pasta atual)
        [hashtable]$Controle      # Controle.Cancelar = $true interrompe
    )

    $ignorados = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $Ignorar) { if ($n -and $n.Trim()) { [void]$ignorados.Add($n.Trim()) } }

    $especiais = New-Object System.Text.RegularExpressions.Regex '[\\"<\x00-\x1f\u2028\u2029\ud800-\udfff]', 'Compiled'
    $sb = New-Object System.Text.StringBuilder
    $fila = New-Object System.Collections.Queue
    $dirRaiz = New-Object System.IO.DirectoryInfo $Raiz

    $nomeRaiz = $dirRaiz.Name.TrimEnd('\')
    if (-not $nomeRaiz) { $nomeRaiz = $Raiz }
    [void]$sb.Append('[-1,1,"').Append((ConvertTo-TextoJson $nomeRaiz)).Append('",0,0]')
    $fila.Enqueue(@($dirRaiz, 0, 0))

    $total = 1
    $ocultos = 0
    $semAcesso = New-Object System.Collections.Generic.List[int]
    $relogio = [Diagnostics.Stopwatch]::StartNew()
    $proximoAviso = 0

    while ($fila.Count -gt 0) {
        if ($Controle.Cancelar) { return $null }
        $atual = $fila.Dequeue()
        $dir = $atual[0]; $pai = $atual[1]; $nivel = $atual[2]

        $itens = $null
        try {
            if ($ComArquivos) { $itens = $dir.GetFileSystemInfos() } else { $itens = $dir.GetDirectories() }
        } catch {
            # Segunda tentativa para caminhos com mais de 260 caracteres
            try {
                $c = $dir.FullName
                if ($c.StartsWith('\\?\')) { throw }
                if ($c.StartsWith('\\')) { $c = '\\?\UNC\' + $c.Substring(2) } else { $c = '\\?\' + $c }
                $longo = New-Object System.IO.DirectoryInfo $c
                if ($ComArquivos) { $itens = $longo.GetFileSystemInfos() } else { $itens = $longo.GetDirectories() }
            } catch {
                $semAcesso.Add($pai)
                continue
            }
        }

        foreach ($item in $itens) {
            if ($relogio.ElapsedMilliseconds -ge $proximoAviso) {
                $proximoAviso = $relogio.ElapsedMilliseconds + 120
                if ($Progresso) { & $Progresso $total $dir.FullName }
                if ($Controle.Cancelar) { return $null }
            }

            $atr = [int]$item.Attributes
            if (-not $ComOcultos -and ($atr -band 6)) { $ocultos++; continue }   # 2 oculto, 4 sistema

            $nome = $item.Name
            if ($especiais.IsMatch($nome)) { $nome = ConvertTo-TextoJson $nome }

            if ($atr -band 16) {
                $obs = 0
                if ($atr -band 1024) {
                    # OneDrive tambem usa este atributo; so juncoes e links de verdade sao pulados
                    if (@('Junction', 'SymbolicLink') -contains [string]$item.LinkType) { $obs = 1 }
                }
                if ($obs -eq 0 -and $ignorados.Contains($item.Name)) { $obs = 3 }
                if ($obs -eq 0 -and $MaxNiveis -gt 0 -and ($nivel + 1) -ge $MaxNiveis) { $obs = 4 }
                if ($obs -eq 0) { $fila.Enqueue(@($item, $total, ($nivel + 1))) }
                [void]$sb.Append(",`n[").Append($pai).Append(',1,"').Append($nome).Append('",0,').Append($obs).Append(']')
            } else {
                $tam = 0
                try { $tam = $item.Length } catch { }
                [void]$sb.Append(",`n[").Append($pai).Append(',0,"').Append($nome).Append('",').Append($tam).Append(',0]')
            }
            $total++
        }
    }

    $modo = 'pastas'; if ($ComArquivos) { $modo = 'arquivos' }
    $meta = '{"raiz":"' + (ConvertTo-TextoJson $Raiz) + '","modo":"' + $modo + '","data":"' +
        (Get-Date).ToString('dd/MM/yyyy HH:mm', [Globalization.CultureInfo]::InvariantCulture) + '","niveis":' + $MaxNiveis +
        ',"ocultosFora":' + $ocultos + ',"semAcesso":[' + ($semAcesso -join ',') + '],"itens":[' + "`n"
    return @{ Json = $meta + $sb.ToString() + "`n]}"; Total = $total; RaizSemAcesso = $semAcesso.Contains(0) }
}

function ConvertTo-TextoJson {
    param([string]$Texto)
    $r = New-Object System.Text.StringBuilder
    foreach ($ch in $Texto.ToCharArray()) {
        $n = [int]$ch
        if ($n -lt 32 -or $n -eq 34 -or $n -eq 60 -or $n -eq 92 -or $n -eq 0x2028 -or $n -eq 0x2029 -or ($n -ge 0xD800 -and $n -le 0xDFFF)) {
            [void]$r.Append('\u').Append($n.ToString('x4'))
        } else { [void]$r.Append($ch) }
    }
    return $r.ToString()
}

function Resolve-PastaDigitada {
    param([string]$Texto)
    $p = [Environment]::ExpandEnvironmentVariables($Texto.Trim().Trim('"').Trim())
    if ($p -match '^[A-Za-z]:$') { $p += '\' }
    return $p
}

function Save-Mapa {
    param([string]$Json, [string]$Raiz, [string]$Destino)
    if (-not [IO.Directory]::Exists($Destino)) { [void][IO.Directory]::CreateDirectory($Destino) }
    $nome = (New-Object IO.DirectoryInfo $Raiz).Name -replace '[^\w\- ]', ''
    $nome = $nome.Trim()
    if (-not $nome) { $nome = 'raiz' }
    if ($nome.Length -gt 60) { $nome = $nome.Substring(0, 60).Trim() }
    $arquivo = [IO.Path]::Combine($Destino, ('Mapa - {0} - {1}.html' -f $nome, (Get-Date).ToString('yyyy-MM-dd HH-mm-ss')))
    $partes = $ModeloHtml -split '__DADOS__', 2, 'SimpleMatch'
    $w = New-Object IO.StreamWriter $arquivo, $false, (New-Object Text.UTF8Encoding $true)
    try { $w.Write($partes[0]); $w.Write($Json); $w.Write($partes[1]) } finally { $w.Dispose() }
    return $arquivo
}

# =====================================================================
#  PAGINA DO MAPA
# =====================================================================
$ModeloHtml = @'
__MODELO__
'@

# =====================================================================
#  JANELA
# =====================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

try {
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $estado = @{ Cancelar = $false; Varrendo = $false }
    $destino = [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), 'Mapa de Pastas')

    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'Mapa de Pastas'
    $f.ClientSize = New-Object System.Drawing.Size 560, 372
    $f.FormBorderStyle = 'FixedSingle'
    $f.MaximizeBox = $false
    $f.StartPosition = 'CenterScreen'
    $f.Font = New-Object System.Drawing.Font 'Segoe UI', 9.5
    $f.BackColor = [System.Drawing.Color]::White

    function Add-Controle {
        param([string]$Tipo, [int]$X, [int]$Y, [int]$L, [int]$A, [string]$Texto)
        $c = New-Object "System.Windows.Forms.$Tipo"
        $c.Location = New-Object System.Drawing.Point $X, $Y
        $c.Size = New-Object System.Drawing.Size $L, $A
        if ($Texto) { $c.Text = $Texto }
        $f.Controls.Add($c)
        return $c
    }

    [void](Add-Controle 'Label' 20 18 520 20 'Pasta para varrer (digite, cole ou procure)')
    $txtPasta = Add-Controle 'TextBox' 20 41 410 26 ''
    $btnProcurar = Add-Controle 'Button' 440 39 100 29 'Procurar...'

    [void](Add-Controle 'Label' 20 84 520 20 'O que varrer')
    $rbPastas = Add-Controle 'RadioButton' 22 106 240 24 'Somente pastas'
    $rbArquivos = Add-Controle 'RadioButton' 270 106 260 24 'Pastas + arquivos'
    $rbPastas.Checked = $true

    [void](Add-Controle 'Label' 20 146 200 20 'Quantos níveis descer')
    $cbNiveis = Add-Controle 'ComboBox' 20 168 200 26 ''
    $cbNiveis.DropDownStyle = 'DropDownList'
    [void]$cbNiveis.Items.AddRange([object[]]@('Todos', '1 nível', '2 níveis', '3 níveis', '4 níveis', '5 níveis', '6 níveis', '7 níveis', '8 níveis'))
    $cbNiveis.SelectedIndex = 0
    $ckOcultos = Add-Controle 'CheckBox' 270 168 270 24 'Incluir ocultos e de sistema'

    [void](Add-Controle 'Label' 20 208 520 20 'Não abrir pastas com estes nomes (separe com ;)')
    $txtIgnorar = Add-Controle 'TextBox' 20 230 520 26 '$RECYCLE.BIN; System Volume Information; node_modules; .git; .venv; __pycache__'

    $lblStatus = Add-Controle 'Label' 20 274 520 40 'A varredura só lê. Nada é alterado na pasta.'
    $lblStatus.ForeColor = [System.Drawing.Color]::DimGray
    $lblStatus.AutoEllipsis = $true
    $lblStatus.UseMnemonic = $false

    $btnAbrir = Add-Controle 'Button' 20 322 170 34 'Ver mapas salvos'
    $btnVarrer = Add-Controle 'Button' 400 322 140 34 'Varrer'
    $btnVarrer.BackColor = [System.Drawing.Color]::FromArgb(31, 92, 74)
    $btnVarrer.ForeColor = [System.Drawing.Color]::White
    $btnVarrer.FlatStyle = 'Flat'
    $btnVarrer.FlatAppearance.BorderSize = 0
    $f.AcceptButton = $btnVarrer

    if ($env:MAPA_ALVO -and [IO.Directory]::Exists($env:MAPA_ALVO)) { $txtPasta.Text = $env:MAPA_ALVO }

    $btnProcurar.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = 'Escolha a pasta para varrer'
        $d.ShowNewFolderButton = $false
        $p = Resolve-PastaDigitada $txtPasta.Text
        if ($p -and [IO.Directory]::Exists($p)) { $d.SelectedPath = $p }
        if ($d.ShowDialog($f) -eq 'OK') { $txtPasta.Text = $d.SelectedPath }
        $d.Dispose()
    })

    $btnAbrir.Add_Click({
        try {
            if (-not [IO.Directory]::Exists($destino)) { [void][IO.Directory]::CreateDirectory($destino) }
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $destino + '"')
        } catch { $lblStatus.Text = 'Não consegui abrir a pasta: ' + $_.Exception.Message }
    })

    $f.Add_FormClosing({
        param($origem, $ev)
        if ($estado.Varrendo) { $estado.Cancelar = $true; $ev.Cancel = $true }
    })

    $btnVarrer.Add_Click({
        if ($estado.Varrendo) { $estado.Cancelar = $true; return }

        $pasta = Resolve-PastaDigitada $txtPasta.Text
        if (-not $pasta) { $lblStatus.Text = 'Escolha uma pasta primeiro.'; return }
        if (-not [IO.Path]::IsPathRooted($pasta) -or -not [IO.Directory]::Exists($pasta)) {
            $lblStatus.Text = 'Pasta não encontrada. Confira o caminho, por exemplo C:\Clientes ou \\servidor\pasta.'
            return
        }

        $estado.Cancelar = $false
        $estado.Varrendo = $true
        $btnVarrer.Text = 'Cancelar'
        $travar = @($txtPasta, $btnProcurar, $rbPastas, $rbArquivos, $cbNiveis, $ckOcultos, $txtIgnorar)
        foreach ($c in $travar) { $c.Enabled = $false }
        try {
            $r = Invoke-Varredura -Raiz $pasta -ComArquivos $rbArquivos.Checked -ComOcultos $ckOcultos.Checked `
                -MaxNiveis $cbNiveis.SelectedIndex -Ignorar ($txtIgnorar.Text -split ';') -Controle $estado -Progresso {
                    param($qtd, $onde)
                    $lblStatus.Text = ('{0:N0} itens lidos' -f $qtd) + "`n" + $onde
                    [System.Windows.Forms.Application]::DoEvents()
                }
            if ($null -eq $r) {
                $lblStatus.Text = 'Varredura cancelada.'
            } elseif ($r.RaizSemAcesso) {
                $lblStatus.Text = 'O Windows negou acesso a essa pasta. Tente com um usuário que tenha permissão nela.'
            } else {
                $lblStatus.Text = 'Montando o mapa...'
                [System.Windows.Forms.Application]::DoEvents()
                $arq = Save-Mapa -Json $r.Json -Raiz $pasta -Destino $destino
                Start-Process -FilePath $arq
                $lblStatus.Text = ('Pronto: {0:N0} itens. O mapa abriu no navegador.' -f $r.Total) + "`nSalvo em " + $destino
            }
        } catch {
            $lblStatus.Text = 'Não deu certo: ' + $_.Exception.Message
        } finally {
            $estado.Varrendo = $false
            $btnVarrer.Text = 'Varrer'
            foreach ($c in $travar) { $c.Enabled = $true }
        }
    })

    $f.Add_Shown({ $f.Activate() })
    [void]$f.ShowDialog()
    $f.Dispose()
} catch {
    [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Mapa de Pastas')
}
