'  MAPA DE PASTAS
'  De dois cliques para abrir, ou arraste uma pasta para cima deste arquivo.
'  Usa apenas o Windows PowerShell que ja vem no Windows. Nao instala nada,
'  nao acessa a internet e so le a pasta escolhida.
'  As linhas comentadas depois do marcador sao o programa em PowerShell.
Option Explicit
Dim sh, amb, cmd
Set sh = CreateObject("WScript.Shell")
Set amb = sh.Environment("Process")
amb("MAPA_ESTE") = WScript.ScriptFullName
amb("MAPA_ALVO") = ""
If WScript.Arguments.Count > 0 Then amb("MAPA_ALVO") = WScript.Arguments(0)
cmd = """%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"" -NoProfile -STA -Command ""$t=[IO.File]::ReadAllText($env:MAPA_ESTE); $t=$t.Substring($t.IndexOf('#==INICIO'+'-POWERSHELL==#')) -replace '(?m)^\x27',''; & ([scriptblock]::Create($t))"""
On Error Resume Next
sh.Run cmd, 0, False
If Err.Number <> 0 Then MsgBox "Nao foi possivel abrir o PowerShell: " & Err.Description, 48, "Mapa de Pastas"
WScript.Quit

'#==INICIO-POWERSHELL==#
'$ErrorActionPreference = 'Stop'
'
'# =====================================================================
'#  VARREDURA
'#  Somente leitura: nada e criado, alterado ou apagado na pasta varrida.
'# =====================================================================
'
'# Observacoes gravadas por item (campo 5 de cada linha):
'#   0 normal | 1 atalho/juncao | 2 sem acesso | 3 ignorada | 4 limite de niveis
'function Invoke-Varredura {
'    param(
'        [string]$Raiz,
'        [bool]$ComArquivos,
'        [bool]$ComOcultos,
'        [int]$MaxNiveis,          # 0 = sem limite
'        [string[]]$Ignorar,
'        [scriptblock]$Progresso,  # recebe (quantidade, pasta atual)
'        [hashtable]$Controle      # Controle.Cancelar = $true interrompe
'    )
'
'    $ignorados = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
'    foreach ($n in $Ignorar) { if ($n -and $n.Trim()) { [void]$ignorados.Add($n.Trim()) } }
'
'    $especiais = New-Object System.Text.RegularExpressions.Regex '[\\"<\x00-\x1f\u2028\u2029\ud800-\udfff]', 'Compiled'
'    $sb = New-Object System.Text.StringBuilder
'    $fila = New-Object System.Collections.Queue
'    $dirRaiz = New-Object System.IO.DirectoryInfo $Raiz
'
'    $nomeRaiz = $dirRaiz.Name.TrimEnd('\')
'    if (-not $nomeRaiz) { $nomeRaiz = $Raiz }
'    [void]$sb.Append('[-1,1,"').Append((ConvertTo-TextoJson $nomeRaiz)).Append('",0,0]')
'    $fila.Enqueue(@($dirRaiz, 0, 0))
'
'    $total = 1
'    $ocultos = 0
'    $semAcesso = New-Object System.Collections.Generic.List[int]
'    $relogio = [Diagnostics.Stopwatch]::StartNew()
'    $proximoAviso = 0
'
'    while ($fila.Count -gt 0) {
'        if ($Controle.Cancelar) { return $null }
'        $atual = $fila.Dequeue()
'        $dir = $atual[0]; $pai = $atual[1]; $nivel = $atual[2]
'
'        $itens = $null
'        try {
'            if ($ComArquivos) { $itens = $dir.GetFileSystemInfos() } else { $itens = $dir.GetDirectories() }
'        } catch {
'            # Segunda tentativa para caminhos com mais de 260 caracteres
'            try {
'                $c = $dir.FullName
'                if ($c.StartsWith('\\?\')) { throw }
'                if ($c.StartsWith('\\')) { $c = '\\?\UNC\' + $c.Substring(2) } else { $c = '\\?\' + $c }
'                $longo = New-Object System.IO.DirectoryInfo $c
'                if ($ComArquivos) { $itens = $longo.GetFileSystemInfos() } else { $itens = $longo.GetDirectories() }
'            } catch {
'                $semAcesso.Add($pai)
'                continue
'            }
'        }
'
'        foreach ($item in $itens) {
'            if ($relogio.ElapsedMilliseconds -ge $proximoAviso) {
'                $proximoAviso = $relogio.ElapsedMilliseconds + 120
'                if ($Progresso) { & $Progresso $total $dir.FullName }
'                if ($Controle.Cancelar) { return $null }
'            }
'
'            $atr = [int]$item.Attributes
'            if (-not $ComOcultos -and ($atr -band 6)) { $ocultos++; continue }   # 2 oculto, 4 sistema
'
'            $nome = $item.Name
'            if ($especiais.IsMatch($nome)) { $nome = ConvertTo-TextoJson $nome }
'
'            if ($atr -band 16) {
'                $obs = 0
'                if ($atr -band 1024) {
'                    # OneDrive tambem usa este atributo; so juncoes e links de verdade sao pulados
'                    if (@('Junction', 'SymbolicLink') -contains [string]$item.LinkType) { $obs = 1 }
'                }
'                if ($obs -eq 0 -and $ignorados.Contains($item.Name)) { $obs = 3 }
'                if ($obs -eq 0 -and $MaxNiveis -gt 0 -and ($nivel + 1) -ge $MaxNiveis) { $obs = 4 }
'                if ($obs -eq 0) { $fila.Enqueue(@($item, $total, ($nivel + 1))) }
'                [void]$sb.Append(",`n[").Append($pai).Append(',1,"').Append($nome).Append('",0,').Append($obs).Append(']')
'            } else {
'                $tam = 0
'                try { $tam = $item.Length } catch { }
'                [void]$sb.Append(",`n[").Append($pai).Append(',0,"').Append($nome).Append('",').Append($tam).Append(',0]')
'            }
'            $total++
'        }
'    }
'
'    $modo = 'pastas'; if ($ComArquivos) { $modo = 'arquivos' }
'    $meta = '{"raiz":"' + (ConvertTo-TextoJson $Raiz) + '","modo":"' + $modo + '","data":"' +
'        (Get-Date).ToString('dd/MM/yyyy HH:mm', [Globalization.CultureInfo]::InvariantCulture) + '","niveis":' + $MaxNiveis +
'        ',"ocultosFora":' + $ocultos + ',"semAcesso":[' + ($semAcesso -join ',') + '],"itens":[' + "`n"
'    return @{ Json = $meta + $sb.ToString() + "`n]}"; Total = $total; RaizSemAcesso = $semAcesso.Contains(0) }
'}
'
'function ConvertTo-TextoJson {
'    param([string]$Texto)
'    $r = New-Object System.Text.StringBuilder
'    foreach ($ch in $Texto.ToCharArray()) {
'        $n = [int]$ch
'        if ($n -lt 32 -or $n -eq 34 -or $n -eq 60 -or $n -eq 92 -or $n -eq 0x2028 -or $n -eq 0x2029 -or ($n -ge 0xD800 -and $n -le 0xDFFF)) {
'            [void]$r.Append('\u').Append($n.ToString('x4'))
'        } else { [void]$r.Append($ch) }
'    }
'    return $r.ToString()
'}
'
'function Resolve-PastaDigitada {
'    param([string]$Texto)
'    $p = [Environment]::ExpandEnvironmentVariables($Texto.Trim().Trim('"').Trim())
'    if ($p -match '^[A-Za-z]:$') { $p += '\' }
'    return $p
'}
'
'function Save-Mapa {
'    param([string]$Json, [string]$Raiz, [string]$Destino)
'    if (-not [IO.Directory]::Exists($Destino)) { [void][IO.Directory]::CreateDirectory($Destino) }
'    $nome = (New-Object IO.DirectoryInfo $Raiz).Name -replace '[^\w\- ]', ''
'    $nome = $nome.Trim()
'    if (-not $nome) { $nome = 'raiz' }
'    if ($nome.Length -gt 60) { $nome = $nome.Substring(0, 60).Trim() }
'    $arquivo = [IO.Path]::Combine($Destino, ('Mapa - {0} - {1}.html' -f $nome, (Get-Date).ToString('yyyy-MM-dd HH-mm-ss')))
'    $partes = $ModeloHtml -split '__DADOS__', 2, 'SimpleMatch'
'    $w = New-Object IO.StreamWriter $arquivo, $false, (New-Object Text.UTF8Encoding $true)
'    try { $w.Write($partes[0]); $w.Write($Json); $w.Write($partes[1]) } finally { $w.Dispose() }
'    return $arquivo
'}
'
'# =====================================================================
'#  PAGINA DO MAPA
'# =====================================================================
'$ModeloHtml = @'
'<!DOCTYPE html>
'<html lang="pt-BR">
'<head>
'<meta charset="utf-8">
'<meta name="viewport" content="width=device-width, initial-scale=1">
'<title>Mapa de Pastas</title>
'<style>
':root{color-scheme:light dark;--fundo:#f4f6f3;--painel:#fff;--tinta:#1b2420;--fraco:#5c6862;--linha:#d5dcd6;--acao:#1f5c4a;--acao-tinta:#fff;--marca:#ffd84d;--sel:#dcebe4}
'@media (prefers-color-scheme:dark){:root{--fundo:#141a17;--painel:#1d2521;--tinta:#e6ece8;--fraco:#9aa8a0;--linha:#344039;--acao:#7cc7ab;--acao-tinta:#10201a;--marca:#8a6d00;--sel:#29443a}}
'*{box-sizing:border-box}
'[hidden]{display:none!important}
'html,body{height:100%;margin:0}
'body{display:flex;flex-direction:column;background:var(--fundo);color:var(--tinta);font:14px/1.4 "Segoe UI",system-ui,sans-serif;overflow:hidden}
'button,select,input{font:inherit;color:inherit}
'button,select{height:32px;padding:0 11px;border:1px solid var(--linha);border-radius:6px;background:var(--painel);cursor:pointer;white-space:nowrap}
'button:hover{border-color:var(--fraco)}
'button:disabled{opacity:.45;cursor:default}
'button[aria-pressed=true]{background:var(--sel);border-color:var(--acao)}
'.forte{background:var(--acao);color:var(--acao-tinta);border-color:var(--acao);font-weight:600}
':focus-visible{outline:2px solid var(--acao);outline-offset:2px}
'header{background:var(--painel);border-bottom:1px solid var(--linha);padding:10px 16px;display:flex;flex-direction:column;gap:9px}
'.topo{display:flex;align-items:center;gap:16px}
'.topo>div{flex:1;min-width:0}
'h1{font-size:17px;font-weight:600;margin:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
'#resumo{color:var(--fraco);font-size:13px}
'.barra{display:flex;flex-wrap:wrap;gap:8px 16px;align-items:center}
'.grupo{display:flex;gap:4px;align-items:center}
'.grupo>span{color:var(--fraco);font-size:13px;margin-right:3px}
'#busca{height:32px;width:230px;padding:0 10px;border:1px solid var(--linha);border-radius:6px;background:var(--fundo)}
'#achados{color:var(--fraco);font-size:13px;min-width:64px}
'main{flex:1;display:flex;min-height:0}
'#palco{flex:1;position:relative;min-width:0}
'#raizes{position:absolute;inset:0;width:100%;height:100%;cursor:grab;touch-action:none;display:block}
'#raizes.arrasta{cursor:grabbing}
'#lista{position:absolute;inset:0;overflow:auto}
'#miolo{position:relative;min-width:100%}
'.li{position:absolute;left:0;right:0;height:26px;display:flex;align-items:center;gap:7px;padding-right:16px;white-space:nowrap;cursor:pointer}
'.li:hover{background:color-mix(in srgb,var(--sel) 50%,transparent)}
'.li.sel{background:var(--sel)}
'.li .seta{width:14px;text-align:center;color:var(--fraco);font-size:11px}
'.li .cor{width:10px;height:10px;border-radius:3px;flex:none}
'.li .cor.arq{border-radius:50%;width:6px;height:6px;margin:0 2px}
'.li .p{font-weight:600}
'.li .x{color:var(--fraco);font-size:12.5px}
'mark{background:var(--marca);color:inherit;border-radius:2px}
'#zoom{position:absolute;right:14px;bottom:14px;display:flex;gap:4px}
'#zoom button{min-width:34px}
'aside{width:430px;max-width:100%;background:var(--painel);border-left:1px solid var(--linha);padding:14px 16px;display:flex;flex-direction:column;gap:11px;overflow:auto}
'aside h2{font-size:16px;margin:0;flex:1}
'aside label{display:flex;flex-direction:column;gap:3px;font-size:13px;color:var(--fraco)}
'aside label select{color:var(--tinta)}
'aside label.ck{flex-direction:row;gap:7px;align-items:center;color:var(--tinta);font-size:14px}
'#previa{flex:1;min-height:170px;resize:none;border:1px solid var(--linha);border-radius:6px;background:var(--fundo);color:var(--tinta);padding:9px;font:12px/1.45 Consolas,monospace;white-space:pre}
'#peso,.dica{font-size:13px;color:var(--fraco)}
'.dica{margin:0}
'.abas{display:flex;flex-wrap:wrap;gap:4px}
'footer{background:var(--painel);border-top:1px solid var(--linha);padding:7px 16px;display:flex;align-items:center;gap:10px;min-height:47px}
'#detalhe{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
'#detalhe span{color:var(--fraco)}
'@media (max-width:820px){aside{position:absolute;inset:0;width:auto;z-index:2}main{position:relative}}
'</style>
'</head>
'<body>
'<header>
'  <div class="topo">
'    <div><h1 id="titulo"></h1><div id="resumo"></div></div>
'    <button class="forte" id="bExportar">Exportar</button>
'  </div>
'  <div class="barra">
'    <div class="grupo" role="group" aria-label="Visualização">
'      <button id="vRaizes" aria-pressed="true">Raízes</button><button id="vLista" aria-pressed="false">Lista</button>
'    </div>
'    <div class="grupo"><span>Abrir até o nível</span><button data-n="1">1</button><button data-n="2">2</button><button data-n="3">3</button><button data-n="999">Tudo</button></div>
'    <button id="bArq" aria-pressed="true">Mostrar arquivos</button>
'    <div class="grupo"><input id="busca" type="search" placeholder="Buscar nome" aria-label="Buscar nome"><button id="bAnt" aria-label="Resultado anterior">‹</button><button id="bProx" aria-label="Próximo resultado">›</button><span id="achados" aria-live="polite"></span></div>
'  </div>
'</header>
'<main>
'  <div id="palco">
'    <canvas id="raizes" tabindex="0" aria-label="Mapa de pastas em raízes. Use as setas para navegar; a visualização Lista mostra o mesmo conteúdo em texto."></canvas>
'    <div id="lista" tabindex="0" role="tree" aria-label="Lista de pastas" hidden><div id="miolo"></div></div>
'    <div id="zoom"><button id="zMenos" aria-label="Diminuir">−</button><button id="zMais" aria-label="Aumentar">+</button><button id="zTudo">Ver inteiro</button></div>
'  </div>
'  <aside id="painel" hidden aria-label="Exportar">
'    <div style="display:flex;align-items:center"><h2>Exportar</h2><button id="xFechar">Fechar</button></div>
'    <div class="abas" role="group" aria-label="Formato"><button data-fmt="texto" aria-pressed="true">Texto</button><button data-fmt="png" aria-pressed="false">Imagem PNG</button><button data-fmt="svg" aria-pressed="false">Imagem SVG</button><button data-fmt="csv" aria-pressed="false">Planilha CSV</button></div>
'    <p class="dica" id="xDica"></p>
'    <label id="xEscopoL">O que exportar<select id="xEscopo"><option value="tudo">Tudo o que foi varrido</option><option value="tela">Só o que está aberto na tela</option><option value="sel">Da pasta selecionada para baixo</option></select></label>
'    <label id="xArqL">Arquivos por pasta<select id="xArq"><option value="-1">Todos</option><option value="20">Até 20, o resto resumido</option><option value="5">Até 5, o resto resumido</option><option value="0">Só a contagem por tipo</option></select></label>
'    <label class="ck" id="xTamL"><input type="checkbox" id="xTam">Incluir tamanho dos arquivos</label>
'    <label id="xDesL">O que desenhar<select id="xDes"><option value="tela">Como está aberto no mapa</option><option value="tudo">Tudo aberto, todos os níveis</option></select></label>
'    <label id="xFundoL">Fundo<select id="xFundo"><option value="claro">Claro</option><option value="escuro">Escuro</option><option value="transp">Transparente</option></select></label>
'    <label class="ck" id="xTitL"><input type="checkbox" id="xTit" checked>Incluir título com caminho e data</label>
'    <textarea id="previa" readonly aria-label="Prévia do texto"></textarea>
'    <div id="peso" aria-live="polite"></div>
'    <div class="grupo"><button class="forte" id="xCopiar">Copiar texto</button><button id="xBaixar">Baixar .txt</button></div>
'  </aside>
'</main>
'<footer>
'  <div id="detalhe"></div>
'  <button id="bCaminho">Copiar caminho</button>
'</footer>
'<script type="application/json" id="dados">__DADOS__</script>
'<script>
''use strict';
'const $ = id => document.getElementById(id);
'const M = JSON.parse($('dados').textContent);
'const I = M.itens, N = I.length;
'// Campos de cada item
'const PAI = 0, PASTA = 1, NOME = 2, TAM = 3, OBS = 4;
'for (const i of M.semAcesso) I[i][OBS] = 2;
'const OBS_TXT = ['', 'atalho, não aberto', 'sem acesso', 'ignorada, não aberta', 'limite de níveis, não aberta'];
'
'const filhos = Array.from({length: N}, () => null);
'const nPastas = new Uint32Array(N), nArqs = new Uint32Array(N), bytes = new Float64Array(N);
'const nivel = new Uint16Array(N), ramo = new Int32Array(N).fill(-1);
'for (let i = 1; i < N; i++) {
'  const p = I[i][PAI];
'  (filhos[p] || (filhos[p] = [])).push(i);
'  nivel[i] = nivel[p] + 1;
'}
'for (let i = N - 1; i > 0; i--) {
'  const p = I[i][PAI];
'  if (I[i][PASTA]) { nPastas[p] += nPastas[i] + 1; nArqs[p] += nArqs[i]; bytes[p] += bytes[i]; }
'  else { nArqs[p]++; bytes[p] += I[i][TAM]; bytes[i] = I[i][TAM]; }
'}
'const ordem = new Intl.Collator('pt-BR', {numeric: true, sensitivity: 'base'});
'for (const f of filhos) if (f) f.sort((a, b) => I[b][PASTA] - I[a][PASTA] || ordem.compare(I[a][NOME], I[b][NOME]));
'{ let k = 0; for (const i of filhos[0] || []) if (I[i][PASTA]) ramo[i] = k++; }
'for (let i = 1; i < N; i++) if (nivel[i] > 1) ramo[i] = ramo[I[i][PAI]];
'
'const temArq = M.modo === 'arquivos';
'let comArq = temArq, sel = 0, modo = 'raizes', termo = '', achados = [], posAchado = -1;
'const aberto = new Uint8Array(N), LOTE = 40, limite = new Map();
'const num = n => n.toLocaleString('pt-BR');
'const plural = (n, a, b) => num(n) + ' ' + (n === 1 ? a : b);
'function tamanho(b) {
'  const u = ['B', 'KB', 'MB', 'GB', 'TB']; let k = 0;
'  while (b >= 1024 && k < 4) { b /= 1024; k++; }
'  return b.toLocaleString('pt-BR', {maximumFractionDigits: b < 10 && k ? 1 : 0}) + ' ' + u[k];
'}
'function caminho(i) {
'  const p = []; while (i > 0) { p.push(I[i][NOME]); i = I[i][PAI]; }
'  const r = M.raiz.replace(/[\\/]+$/, '');
'  return p.length ? r + '\\' + p.reverse().join('\\') : M.raiz;
'}
'const filhosVis = i => { const f = filhos[i] || []; return comArq ? f : f.filter(c => I[c][PASTA]); };
'const temFilhos = i => !!filhos[i] && (comArq || nPastas[i] > 0);
'const escuro = matchMedia('(prefers-color-scheme:dark)');
'const MATIZES = [158, 24, 214, 46, 282, 188, 340, 92, 250, 8];
'const cor = i => ramo[i] < 0 ? (corEscura ? '#a9b5ae' : '#56635c')
'  : `hsl(${MATIZES[ramo[i] % MATIZES.length]}, ${corEscura ? '50%, 62%' : '55%, 36%'})`;
'
'/* ---------- itens visíveis ---------- */
'// Cada linha: {i, d (nível), mais (quantos faltam), y, pai (índice da linha)}
'let linhas = [], colX = [], colL = [], altura = 0, largura = 0;
'const ALT = 30, LADO = 11, VAO = 74;
'const cv = $('raizes'), cx = cv.getContext('2d');
'const FONTE = '13px "Segoe UI",system-ui,sans-serif', FORTE = '600 ' + FONTE;
'const larguras = new Map();
'const curto = s => s.length > 44 ? s.slice(0, 28) + '…' + s.slice(-14) : s;
'function rotulo(l) { return l.mais ? `+ ${num(l.mais)} não mostrados` : curto(I[l.i][NOME]); }
'function contador(l) {
'  if (l.mais || !I[l.i][PASTA]) return '';
'  if (I[l.i][OBS]) return OBS_TXT[I[l.i][OBS]].split(',')[0];
'  if (aberto[l.i] && temFilhos(l.i)) return '';
'  const n = filhosVis(l.i).length; return n ? '+' + num(n) : '';
'}
'function mede(t, forte) {
'  const k = (forte ? 'f' : 'n') + t; let w = larguras.get(k);
'  if (w === undefined) { cx.font = forte ? FORTE : FONTE; w = cx.measureText(t).width; larguras.set(k, w); }
'  return w;
'}
'function montar() {
'  linhas = []; colL = [];
'  // Percurso com pilha: pastas muito profundas não estouram
'  const pilha = [{i: 0, d: 0, mais: 0, pai: -1}];
'  while (pilha.length) {
'    const l = pilha.pop(), k = linhas.length;
'    linhas.push(l); l.f = []; if (l.pai >= 0) linhas[l.pai].f.push(k);
'    const pasta = !l.mais && I[l.i][PASTA], c = contador(l);
'    l.t = rotulo(l); l.c = c;
'    l.w = mede(l.t, pasta) + (c ? mede(c, false) + 8 : 0) + LADO * 2;
'    colL[l.d] = Math.max(colL[l.d] || 0, l.w);
'    if (l.mais || !aberto[l.i]) continue;
'    const f = filhosVis(l.i), lim = limite.get(l.i) || LOTE, novos = [];
'    for (let j = 0; j < Math.min(f.length, lim); j++) novos.push({i: f[j], d: l.d + 1, mais: 0, pai: k});
'    if (f.length > lim) novos.push({i: l.i, d: l.d + 1, mais: f.length - lim, pai: k});
'    while (novos.length) pilha.push(novos.pop());
'  }
'  let x = 0; colX = colL.map(w => { const a = x; x += w + VAO; return a; });
'  largura = x - VAO;
'  let y = 0;
'  for (const l of linhas) if (!l.f.length) { l.y = y; y += ALT; }
'  altura = y;
'  for (let k = linhas.length - 1; k >= 0; k--) { const l = linhas[k]; if (l.f.length) l.y = (linhas[l.f[0]].y + linhas[l.f[l.f.length - 1]].y) / 2; }
'  linhaDe = new Map(); linhas.forEach((l, k) => { if (!l.mais) linhaDe.set(l.i, k); });
'  if (!linhaDe.has(sel)) { let s = sel; while (!linhaDe.has(s)) s = I[s][PAI]; sel = s; }
'}
'let linhaDe = new Map();
'
'/* ---------- raízes (canvas) ---------- */
'let zx = 30, zy = 30, z = 1, cssW = 0, cssH = 0, pedido = 0, tema = {}, corEscura = false, exportando = false;
'function lerTema() {
'  const s = getComputedStyle(document.documentElement), v = n => s.getPropertyValue(n).trim();
'  corEscura = escuro.matches;
'  tema = {fundo: v('--fundo'), painel: v('--painel'), tinta: v('--tinta'), fraco: v('--fraco'), sel: v('--sel'), marca: v('--marca'), acao: v('--acao')};
'}
'const grossura = i => 1.3 + Math.min(13, Math.log2(1 + nPastas[i] + (comArq ? nArqs[i] : 0)) * 1.25);
'function pintar(c, x0, y0, x1, y1, esc) {
'  const achou = termo ? new Set(achados) : null;
'  // Raízes: engrossam conforme a quantidade de itens abaixo
'  for (const l of linhas) {
'    if (l.pai < 0) continue;
'    const p = linhas[l.pai], ax = colX[p.d] + p.w, bx = colX[l.d];
'    if (bx < x0 || ax > x1 || Math.max(p.y, l.y) + ALT < y0 || Math.min(p.y, l.y) > y1) continue;
'    const ay = p.y + ALT / 2, by = l.y + ALT / 2, m = (ax + bx) / 2 + (bx - ax) * .05;
'    const fim = l.mais ? .5 : grossura(l.i) / 2, ini = Math.min(fim * 1.5 + .6, 12);
'    c.globalAlpha = l.mais || !I[l.i][PASTA] ? .35 : .62;
'    c.fillStyle = cor(l.i);
'    c.beginPath();
'    c.moveTo(ax - 2, ay - ini); c.bezierCurveTo(m, ay - ini, m, by - fim, bx + 1, by - fim);
'    c.lineTo(bx + 1, by + fim); c.bezierCurveTo(m, by + fim, m, ay + ini, ax - 2, ay + ini);
'    c.fill();
'  }
'  c.globalAlpha = 1;
'  c.textBaseline = 'middle';
'  for (const l of linhas) {
'    const x = colX[l.d];
'    if (l.y + ALT < y0 || l.y > y1 || x > x1 || x + l.w < x0) continue;
'    const pasta = !l.mais && I[l.i][PASTA], k = cor(l.i), h = 23, yy = l.y + (ALT - h) / 2, my = l.y + ALT / 2 + .5;
'    const marcado = !exportando && achou && !l.mais && achou.has(l.i), ativo = !exportando && !l.mais && l.i === sel;
'    c.beginPath(); c.roundRect(x, yy, l.w, h, pasta ? 6 : 11);
'    c.fillStyle = marcado ? tema.marca : ativo ? tema.sel : tema.painel; c.fill();
'    if (pasta || ativo || l.mais) {
'      c.strokeStyle = ativo ? tema.acao : k; c.lineWidth = ativo ? 2.6 : 1.4;
'      c.setLineDash(l.mais || (pasta && I[l.i][OBS]) ? [4, 3] : []); c.stroke(); c.setLineDash([]);
'    }
'    if (esc < .3) continue;
'    c.font = pasta ? FORTE : FONTE; c.fillStyle = l.mais ? tema.fraco : tema.tinta;
'    c.fillText(l.t, x + LADO, my);
'    if (l.c) { const w = mede(l.t, pasta); c.font = FONTE; c.fillStyle = tema.fraco; c.fillText(l.c, x + LADO + w + 8, my); }
'  }
'}
'function desenhar() {
'  pedido = 0;
'  if (modo !== 'raizes') return desenharLista();
'  const r = devicePixelRatio || 1;
'  cssW = cv.clientWidth; cssH = cv.clientHeight;
'  if (cv.width !== Math.round(cssW * r) || cv.height !== Math.round(cssH * r)) { cv.width = Math.round(cssW * r); cv.height = Math.round(cssH * r); }
'  cx.setTransform(r, 0, 0, r, 0, 0); cx.clearRect(0, 0, cssW, cssH);
'  cx.setTransform(r * z, 0, 0, r * z, r * zx, r * zy);
'  pintar(cx, -zx / z, -zy / z, (cssW - zx) / z, (cssH - zy) / z, z);
'}
'const redesenhar = () => { if (!pedido) pedido = requestAnimationFrame(desenhar); };
'function conter() { // o mapa nunca some da tela
'  const m = 90;
'  zx = Math.min(cssW - m, Math.max(m - largura * z, zx));
'  zy = Math.min(cssH - m, Math.max(m - altura * z, zy));
'}
'function zoomEm(f, px = cssW / 2, py = cssH / 2) {
'  const n = Math.min(2.5, Math.max(.05, z * f)); zx = px - (px - zx) * n / z; zy = py - (py - zy) * n / z; z = n; conter(); redesenhar();
'}
'function verInteiro(min = .05) {
'  z = Math.max(min, Math.min(1.1, (cssW - 60) / largura, (cssH - 60) / altura));
'  zx = Math.max(30, (cssW - largura * z) / 2);
'  zy = altura * z <= cssH - 60 ? (cssH - altura * z) / 2 : cssH / 2 - (linhas[0].y + ALT / 2) * z;
'  redesenhar();
'}
'function mostrarSel(centro) {
'  const l = linhas[linhaDe.get(sel)]; if (!l) return;
'  if (modo === 'lista') {
'    const y = linhaDe.get(sel) * 26, a = $('lista');
'    if (centro || y < a.scrollTop || y > a.scrollTop + a.clientHeight - 26) a.scrollTop = y - a.clientHeight / 2;
'  } else {
'    if (centro && z < .6) z = .9;
'    const x = zx + colX[l.d] * z, y = zy + l.y * z;
'    if (centro || x < 20 || x + l.w * z > cssW - 20) zx += cssW * .4 - x;
'    if (centro || y < 20 || y > cssH - 60) zy += cssH / 2 - y;
'  }
'  redesenhar();
'}
'function linhaEm(px, py) {
'  const x = (px - zx) / z, y = (py - zy) / z;
'  return linhas.find(l => y >= l.y && y < l.y + ALT && x >= colX[l.d] && x <= colX[l.d] + l.w);
'}
'// Refaz o desenho mantendo o item clicado no mesmo lugar da tela
'function refazer(ancora = sel) {
'  const a = linhas[linhaDe.get(ancora)], x = a && colX[a.d], y = a && a.y;
'  montar();
'  const b = linhas[linhaDe.get(ancora)];
'  if (a && b) { zx += (x - colX[b.d]) * z; zy += (y - b.y) * z; }
'  detalhar(); redesenhar();
'  atualizarExport(true);
'}
'function acionar(l) {
'  if (l.mais) { limite.set(l.i, (limite.get(l.i) || LOTE) + LOTE * 5); return refazer(l.i); }
'  sel = l.i;
'  if (temFilhos(l.i)) aberto[l.i] ^= 1;
'  refazer();
'}
'let pega = null;
'cv.addEventListener('pointerdown', e => { if (e.button) return; pega = {x: e.offsetX, y: e.offsetY, zx, zy, mexeu: false}; cv.setPointerCapture(e.pointerId); });
'cv.addEventListener('pointermove', e => {
'  if (!pega) { cv.style.cursor = linhaEm(e.offsetX, e.offsetY) ? 'pointer' : ''; return; }
'  const dx = e.offsetX - pega.x, dy = e.offsetY - pega.y;
'  if (!pega.mexeu && Math.hypot(dx, dy) < 5) return;
'  pega.mexeu = true; cv.style.cursor = ''; cv.classList.add('arrasta');
'  zx = pega.zx + dx; zy = pega.zy + dy; conter(); redesenhar();
'});
'cv.addEventListener('pointerup', e => {
'  const p = pega; pega = null; cv.classList.remove('arrasta');
'  if (p && !p.mexeu) { const l = linhaEm(e.offsetX, e.offsetY); if (l) acionar(l); }
'});
'cv.addEventListener('pointercancel', () => { pega = null; cv.classList.remove('arrasta'); });
'cv.addEventListener('wheel', e => {
'  e.preventDefault();
'  zoomEm(Math.exp(-Math.max(-120, Math.min(120, e.deltaY * (e.deltaMode ? 30 : 1))) * .0016), e.offsetX, e.offsetY);
'}, {passive: false});
'
'/* ---------- lista ---------- */
'function marcar(el, nome) {
'  if (!termo) { el.textContent = nome; return; }
'  const p = simples(nome).indexOf(termo);
'  // A posição só vale se tirar acentos não mudou o comprimento
'  if (p < 0 || simples(nome).length !== nome.length) { el.textContent = nome; return; }
'  const m = document.createElement('mark'); m.textContent = nome.slice(p, p + termo.length);
'  el.append(nome.slice(0, p), m, nome.slice(p + termo.length));
'}
'function desenharLista() {
'  const a = $('lista'), b = $('miolo'); b.style.height = linhas.length * 26 + 'px'; b.textContent = '';
'  const de = Math.max(0, Math.floor(a.scrollTop / 26) - 5), ate = Math.min(linhas.length, de + Math.ceil(a.clientHeight / 26) + 10);
'  for (let k = de; k < ate; k++) {
'    const l = linhas[k], el = document.createElement('div'), pasta = !l.mais && I[l.i][PASTA];
'    el.className = 'li' + (!l.mais && l.i === sel ? ' sel' : ''); el.style.top = k * 26 + 'px'; el.style.paddingLeft = 14 + l.d * 20 + 'px';
'    el.setAttribute('role', 'treeitem'); el.setAttribute('aria-level', l.d + 1);
'    const abre = pasta && temFilhos(l.i); if (abre) el.setAttribute('aria-expanded', !!aberto[l.i]);
'    const add = (c, t) => { const s = document.createElement('span'); s.className = c; if (t) s.textContent = t; el.append(s); return s; };
'    add('seta', abre ? (aberto[l.i] ? '▼' : '▶') : '');
'    if (!l.mais) add('cor' + (pasta ? '' : ' arq')).style.background = cor(l.i);
'    const n = add(pasta ? 'p' : l.mais ? 'x' : ''); if (l.mais) n.textContent = l.t; else marcar(n, I[l.i][NOME]);
'    if (!l.mais) add('x', pasta ? resumoPasta(l.i) : tamanho(I[l.i][TAM]));
'    el.onclick = () => acionar(l); b.append(el);
'  }
'}
'$('lista').addEventListener('scroll', redesenhar);
'
'/* ---------- detalhe, teclado e barra ---------- */
'function resumoPasta(i) {
'  if (I[i][OBS]) return OBS_TXT[I[i][OBS]];
'  const t = nPastas[i] || !temArq ? [plural(nPastas[i], 'pasta', 'pastas')] : [];
'  if (temArq) t.push(plural(nArqs[i], 'arquivo', 'arquivos'), tamanho(bytes[i]));
'  return t.join(', ');
'}
'function detalhar() {
'  const d = $('detalhe'), s = document.createElement('span');
'  s.textContent = ' · ' + (I[sel][PASTA] ? resumoPasta(sel) : tamanho(I[sel][TAM]));
'  d.textContent = caminho(sel); d.title = caminho(sel); d.append(s);
'}
'function tecla(e) {
'  const k = linhaDe.get(sel), vai = j => { while (linhas[j] && linhas[j].mais) j += j > k ? 1 : -1; if (linhas[j]) { sel = linhas[j].i; detalhar(); mostrarSel(); } };
'  if (e.key === 'ArrowDown') vai(k + 1);
'  else if (e.key === 'ArrowUp') vai(k - 1);
'  else if (e.key === 'ArrowRight') { if (temFilhos(sel) && !aberto[sel]) { aberto[sel] = 1; refazer(); } else if (aberto[sel]) vai(k + 1); }
'  else if (e.key === 'ArrowLeft') { if (aberto[sel]) { aberto[sel] = 0; refazer(); } else if (sel) { sel = I[sel][PAI]; detalhar(); mostrarSel(); } }
'  else if (e.key === 'Enter' || e.key === ' ') acionar(linhas[k]);
'  else if (e.key === '+' || e.key === '=') zoomEm(1.2);
'  else if (e.key === '-') zoomEm(1 / 1.2);
'  else return;
'  e.preventDefault();
'}
'cv.addEventListener('keydown', tecla); $('lista').addEventListener('keydown', tecla);
'function abrirAte(n) {
'  for (let i = 0; i < N; i++) aberto[i] = nivel[i] < n && filhos[i] ? 1 : 0;
'  limite.clear();
'}
'document.querySelectorAll('[data-n]').forEach(b => b.onclick = () => {
'  abrirAte(+b.dataset.n); refazer(0); verInteiro(.9); $('lista').scrollTop = 0;
'});
'function trocar(m) {
'  modo = m; $('vRaizes').setAttribute('aria-pressed', m === 'raizes'); $('vLista').setAttribute('aria-pressed', m === 'lista');
'  cv.hidden = $('zoom').hidden = m !== 'raizes'; $('lista').hidden = m !== 'lista'; mostrarSel(); redesenhar();
'}
'$('vRaizes').onclick = () => trocar('raizes'); $('vLista').onclick = () => trocar('lista');
'$('bArq').hidden = !temArq;
'$('bArq').onclick = () => {
'  comArq = !comArq; $('bArq').setAttribute('aria-pressed', comArq);
'  buscar(false); refazer(0); atualizarExport();
'};
'$('zMais').onclick = () => zoomEm(1.25); $('zMenos').onclick = () => zoomEm(.8); $('zTudo').onclick = () => verInteiro();
'
'/* ---------- busca ---------- */
'const simples = s => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
'let nomesSimples = null, espera = 0;
'function buscar(ir = true) {
'  termo = simples($('busca').value.trim()); achados = []; posAchado = -1;
'  if (termo) {
'    nomesSimples = nomesSimples || I.map(x => simples(x[NOME]));
'    // Na ordem em que aparecem na tela
'    const pilha = [0];
'    while (pilha.length) {
'      const i = pilha.pop(); if (nomesSimples[i].includes(termo)) achados.push(i);
'      const f = filhosVis(i); for (let j = f.length - 1; j >= 0; j--) pilha.push(f[j]);
'    }
'  }
'  if (achados.length && ir) irPara(0);
'  else { placar(); redesenhar(); }
'}
'function placar() {
'  $('achados').textContent = !termo ? '' : !achados.length ? 'Nada encontrado' : posAchado < 0 ? num(achados.length) : `${num(posAchado + 1)} de ${num(achados.length)}`;
'  $('bAnt').disabled = $('bProx').disabled = !achados.length;
'}
'function irPara(k) {
'  if (!achados.length) return;
'  posAchado = (k + achados.length) % achados.length; sel = achados[posAchado];
'  for (let i = sel; i > 0; i = I[i][PAI]) {
'    const p = I[i][PAI], j = filhosVis(p).indexOf(i); aberto[p] = 1;
'    if (j >= (limite.get(p) || LOTE)) limite.set(p, j + LOTE);
'  }
'  refazer(0); mostrarSel(true); placar();
'}
'$('busca').addEventListener('input', () => { clearTimeout(espera); espera = setTimeout(buscar, 250); });
'$('busca').addEventListener('keydown', e => {
'  if (e.key !== 'Enter') return;
'  clearTimeout(espera);
'  if (simples($('busca').value.trim()) !== termo) buscar(); else irPara(posAchado + (e.shiftKey ? -1 : 1));
'});
'$('bProx').onclick = () => irPara(posAchado + 1); $('bAnt').onclick = () => irPara(posAchado - 1);
'
'/* ---------- exportação ---------- */
'let texto = '';
'const ext = n => { const p = n.lastIndexOf('.'); return p > 0 && n.length - p <= 12 ? n.slice(p).toLowerCase() : 'sem extensão'; };
'function tipos(lista) {
'  const m = new Map(); for (const i of lista) { const e = ext(I[i][NOME]); m.set(e, (m.get(e) || 0) + 1); }
'  const o = [...m].sort((a, b) => b[1] - a[1]), r = o.slice(0, 6).map(([e, n]) => `${n} ${e}`);
'  if (o.length > 6) r.push(`${o.slice(6).reduce((s, x) => s + x[1], 0)} de outros tipos`);
'  return r.join(', ');
'}
'function exportar() {
'  const escopo = $('xEscopo').value, max = +$('xArq').value, comTam = $('xTam').checked;
'  let ini = 0;
'  if (escopo === 'sel') ini = I[sel][PASTA] ? sel : I[sel][PAI];
'  const s = [], obsUsadas = new Set(); let fechadas = false, resumidos = false;
'  const pilha = [[ini, 0]];
'  while (pilha.length) {
'    const [i, d] = pilha.pop(), r = '  '.repeat(d);
'    if (typeof i === 'string') { s.push(r + i); continue; }
'    if (!I[i][PASTA]) { s.push(r + I[i][NOME] + (comTam ? ` (${tamanho(I[i][TAM])})` : '')); continue; }
'    let n = r + I[i][NOME] + '/';
'    if (I[i][OBS]) { n += ` [${OBS_TXT[I[i][OBS]]}]`; obsUsadas.add(I[i][OBS]); }
'    const f = filhosVis(i);
'    if (escopo === 'tela' && f.length && !aberto[i]) { s.push(n + ` [fechada: ${resumoPasta(i)}]`); fechadas = true; continue; }
'    s.push(n);
'    const ps = f.filter(c => I[c][PASTA]), as = f.filter(c => !I[c][PASTA]);
'    const mostra = max < 0 || as.length <= max ? as : as.slice(0, max), resto = as.slice(mostra.length);
'    const prox = ps.concat(mostra).map(c => [c, d + 1]);
'    if (resto.length) { resumidos = true; prox.push([`[${mostra.length ? '+' : ''}${plural(resto.length, 'arquivo', 'arquivos')}: ${tipos(resto)}]`, d + 1]); }
'    while (prox.length) pilha.push(prox.pop());
'  }
'  const c = ['ESTRUTURA DE PASTAS (Windows)', 'Raiz: ' + caminho(ini),
'    `Varredura: ${M.data}, ${temArq ? (comArq ? 'pastas e arquivos' : 'só pastas exibidas, arquivos ocultados na exportação') : 'somente pastas (arquivos não foram lidos)'}`,
'    'Total: ' + [plural(nPastas[ini], 'pasta', 'pastas')].concat(temArq ? [plural(nArqs[ini], 'arquivo', 'arquivos'), tamanho(bytes[ini])] : []).join(', '),
'    'Leitura: "/" no fim = pasta; 2 espaços de recuo = 1 nível; [ ] = observação da ferramenta, não é nome'];
'  const a = [];
'  if (M.niveis) a.push(`varredura limitada a ${plural(M.niveis, 'nível', 'níveis')}`);
'  if (M.ocultosFora) a.push(`${plural(M.ocultosFora, 'item oculto ou de sistema ficou', 'itens ocultos ou de sistema ficaram')} de fora da varredura`);
'  if (obsUsadas.size) a.push('há pastas cujo conteúdo não foi lido, marcadas com [ ]');
'  if (fechadas) a.push('pastas marcadas [fechada] têm conteúdo não listado aqui');
'  if (resumidos) a.push('parte dos arquivos está resumida por tipo');
'  if (a.length) c.push('Atenção: ' + a.join('; '));
'  texto = c.join('\n') + '\n\n```\n' + s.join('\n') + '\n```\n';
'  $('previa').value = texto.length > 150000 ? texto.slice(0, 150000) + '\n… (prévia cortada; Copiar e Baixar levam o texto completo)' : texto;
'  const tk = Math.max(1, Math.round(texto.length / 3500));
'  $('peso').textContent = `${plural(s.length, 'linha', 'linhas')}, cerca de ${num(tk)} mil tokens.` + (tk > 60 ? ' Está grande para um chat: resuma os arquivos ou exporte só uma pasta.' : '');
'}
'function aviso(b, t) {
'  if (!b._t) b.dataset.t = b.textContent;
'  clearTimeout(b._t); b.textContent = t; b._t = setTimeout(() => { b.textContent = b.dataset.t; b._t = 0; }, 2200);
'}
'async function copiar(t, b) {
'  let ok = false;
'  try { await navigator.clipboard.writeText(t); ok = true; } catch (e) {
'    const a = document.createElement('textarea'); a.value = t; a.style.cssText = 'position:fixed;opacity:0'; document.body.append(a); a.select();
'    try { ok = document.execCommand('copy'); } catch (e2) {} a.remove();
'  }
'  aviso(b, ok ? 'Copiado' : 'Não copiou');
'}
'function baixar(blob, tipo, prefixo = 'Estrutura') {
'  const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
'  a.download = `${prefixo} - ${I[0][NOME].replace(/[^\p{L}\p{N} _-]/gu, '') || 'raiz'}.${tipo}`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
'}
'const TEMAS = {
'  claro: {fundo: '#f4f6f3', painel: '#ffffff', tinta: '#1b2420', fraco: '#5c6862', sel: '#dcebe4', marca: '#ffd84d', acao: '#1f5c4a'},
'  escuro: {fundo: '#141a17', painel: '#1d2521', tinta: '#e6ece8', fraco: '#9aa8a0', sel: '#29443a', marca: '#8a6d00', acao: '#7cc7ab'}
'};
'const DICAS = {
'  texto: 'Árvore em texto, recuada por nível. Boa para colar em um chat com IA, em e-mail ou em documentação.',
'  png: 'Imagem comum, abre em qualquer lugar e pode ser colada direto em chat, e-mail ou documento. O desenho sai como está aberto no mapa, a não ser que você escolha "Tudo aberto".',
'  svg: 'Imagem vetorial: amplia sem perder nitidez. Abre no navegador, Word, PowerPoint e Inkscape. Melhor escolha para árvores grandes.',
'  csv: 'Uma linha por pasta ou arquivo, com caminho, nível, tamanho e contagens. Abre no Excel.'
'};
'let fmt = 'texto';
'const fonte = (px, forte) => `${forte ? '600 ' : ''}${px}px "Segoe UI",system-ui,sans-serif`;
'function usarTema(nome, fn) {
'  const t = tema, c = corEscura;
'  tema = TEMAS[nome === 'escuro' ? 'escuro' : 'claro']; corEscura = nome === 'escuro'; exportando = true;
'  try { return fn(); } finally { tema = t; corEscura = c; exportando = false; }
'}
'// Desenha com todas as pastas abertas, sem mexer no que o usuário abriu
'function comLayout(tudo, fn) {
'  if (!tudo) return fn();
'  const a = aberto.slice(), l = new Map(limite);
'  for (let i = 0; i < N; i++) if (filhos[i]) { aberto[i] = 1; limite.set(i, 1e9); }
'  montar();
'  try { return fn(); } finally { aberto.set(a); limite.clear(); for (const [k, v] of l) limite.set(k, v); montar(); }
'}
'function medidas() {
'  let w = largura, topo = 0, cab = null;
'  if ($('xTit').checked) {
'    cab = [M.raiz, $('resumo').textContent];
'    cx.font = fonte(16, true); w = Math.max(w, cx.measureText(cab[0]).width);
'    cx.font = fonte(13); w = Math.max(w, cx.measureText(cab[1]).width);
'    topo = 56;
'  }
'  return {L: w + 60, A: altura + topo + 60, topo, cab};
'}
'const escalaPng = m => { const e = Math.min(2, 16000 / m.L, 16000 / m.A, Math.sqrt(1.2e8 / (m.L * m.A))); return e < .5 ? 0 : e; };
'function gerarPng() {
'  const fundo = $('xFundo').value;
'  return comLayout($('xDes').value === 'tudo', () => usarTema(fundo, () => {
'    const m = medidas(), e = escalaPng(m); if (!e) return null;
'    const c = document.createElement('canvas'); c.width = Math.ceil(m.L * e); c.height = Math.ceil(m.A * e);
'    const g = c.getContext('2d');
'    if (fundo !== 'transp') { g.fillStyle = tema.fundo; g.fillRect(0, 0, c.width, c.height); }
'    g.setTransform(e, 0, 0, e, 0, 0); g.textBaseline = 'middle';
'    if (m.cab) {
'      g.font = fonte(16, true); g.fillStyle = tema.tinta; g.fillText(m.cab[0], 30, 40);
'      g.font = fonte(13); g.fillStyle = tema.fraco; g.fillText(m.cab[1], 30, 63);
'    }
'    g.setTransform(e, 0, 0, e, 30 * e, (30 + m.topo) * e);
'    pintar(g, -1e9, -1e9, 1e9, 1e9, 1);
'    return c;
'  }));
'}
'const xml = s => String(s).replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]|[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '\ufffd')
'  .replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'})[c]);
'const n1 = v => Math.round(v * 10) / 10;
'function gerarSvg() {
'  const fundo = $('xFundo').value;
'  return comLayout($('xDes').value === 'tudo', () => usarTema(fundo, () => {
'    const m = medidas(), L = n1(m.L), A = n1(m.A), o = [];
'    o.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${L}" height="${A}" viewBox="0 0 ${L} ${A}" font-family="Segoe UI, system-ui, sans-serif" font-size="13">`);
'    o.push(`<title>${xml(M.raiz)}</title>`);
'    if (fundo !== 'transp') o.push(`<rect width="${L}" height="${A}" fill="${tema.fundo}"/>`);
'    if (m.cab) o.push(`<text x="30" y="40" dominant-baseline="central" font-size="16" font-weight="600" fill="${tema.tinta}">${xml(m.cab[0])}</text>`,
'      `<text x="30" y="63" dominant-baseline="central" fill="${tema.fraco}">${xml(m.cab[1])}</text>`);
'    o.push(`<g transform="translate(30 ${30 + m.topo})">`, '<g>');
'    for (const l of linhas) {
'      if (l.pai < 0) continue;
'      const p = linhas[l.pai], ax = colX[p.d] + p.w - 2, bx = colX[l.d] + 1;
'      const ay = p.y + ALT / 2, by = l.y + ALT / 2, mx = n1((ax + bx) / 2 + (bx - ax) * .05);
'      const fim = l.mais ? .5 : grossura(l.i) / 2, ini = Math.min(fim * 1.5 + .6, 12);
'      o.push(`<path d="M${n1(ax)} ${n1(ay - ini)}C${mx} ${n1(ay - ini)} ${mx} ${n1(by - fim)} ${n1(bx)} ${n1(by - fim)}L${n1(bx)} ${n1(by + fim)}C${mx} ${n1(by + fim)} ${mx} ${n1(ay + ini)} ${n1(ax)} ${n1(ay + ini)}Z" fill="${cor(l.i)}" fill-opacity="${l.mais || !I[l.i][PASTA] ? .35 : .62}"/>`);
'    }
'    o.push('</g>', '<g>');
'    for (const l of linhas) {
'      const pasta = !l.mais && I[l.i][PASTA], x = n1(colX[l.d]), yy = n1(l.y + (ALT - 23) / 2), my = n1(l.y + ALT / 2 + .5);
'      let b = `<rect x="${x}" y="${yy}" width="${n1(l.w)}" height="23" rx="${pasta ? 6 : 11}" fill="${tema.painel}"`;
'      if (pasta || l.mais) b += ` stroke="${cor(l.i)}" stroke-width="1.4"` + (l.mais || (pasta && I[l.i][OBS]) ? ' stroke-dasharray="4 3"' : '');
'      o.push(b + '/>');
'      o.push(`<text x="${n1(colX[l.d] + LADO)}" y="${my}" dominant-baseline="central"${pasta ? ' font-weight="600"' : ''} fill="${l.mais ? tema.fraco : tema.tinta}">${xml(l.t)}</text>`);
'      if (l.c) o.push(`<text x="${n1(colX[l.d] + LADO + mede(l.t, pasta) + 8)}" y="${my}" dominant-baseline="central" fill="${tema.fraco}">${xml(l.c)}</text>`);
'    }
'    o.push('</g>', '</g>', '</svg>');
'    return o.join('\n') + '\n';
'  }));
'}
'function inicioCsv() { return $('xEscopo').value === 'sel' ? (I[sel][PASTA] ? sel : I[sel][PAI]) : 0; }
'function gerarCsv() {
'  const ini = inicioCsv(), base = nivel[ini];
'  const q = v => { v = String(v); if (/^[=+@\t\r]/.test(v)) v = "'" + v; return /[;"\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
'  const L = ['Caminho;Nome;Tipo;Nível;Tamanho (bytes);Tamanho;Pastas dentro;Arquivos dentro;Extensão;Observação'];
'  const add = i => {
'    const p = I[i][PASTA];
'    L.push([caminho(i), I[i][NOME], p ? 'Pasta' : 'Arquivo', nivel[i] - base,
'      p ? (temArq ? bytes[i] : '') : I[i][TAM], p ? (temArq ? tamanho(bytes[i]) : '') : tamanho(I[i][TAM]),
'      p ? nPastas[i] : '', p && temArq ? nArqs[i] : '', p ? '' : ext(I[i][NOME]), OBS_TXT[I[i][OBS]]].map(q).join(';'));
'  };
'  if ($('xEscopo').value === 'tela') { for (const l of linhas) if (!l.mais) add(l.i); }
'  else { const pilha = [ini]; while (pilha.length) { const i = pilha.pop(); add(i); const f = filhosVis(i); for (let j = f.length - 1; j >= 0; j--) pilha.push(f[j]); } }
'  return L.join('\r\n') + '\r\n';
'}
'function infoImagem() {
'  const r = comLayout($('xDes').value === 'tudo', () => ({m: medidas(), n: linhas.length}));
'  let t = plural(r.n, 'item', 'itens') + ' no desenho';
'  if (fmt === 'png') {
'    const e = escalaPng(r.m);
'    t += e ? `, ${num(Math.ceil(r.m.L * e))} × ${num(Math.ceil(r.m.A * e))} px.` + (e < 1 ? ' Está grande, a resolução foi reduzida: o SVG fica mais nítido.' : '')
'      : '. Grande demais para PNG: use SVG ou feche alguns ramos.';
'  } else {
'    t += `, ${num(Math.round(r.m.L))} × ${num(Math.round(r.m.A))}.` + (r.n > 20000 ? ' O arquivo ficará pesado para abrir.' : '');
'  }
'  $('peso').textContent = t;
'}
'function atualizarExport(doMapa) {
'  if ($('painel').hidden) return;
'  const ver = {texto: ['xEscopoL', 'xArqL', 'xTamL', 'previa', 'xCopiar'], png: ['xDesL', 'xFundoL', 'xTitL', 'xCopiar'],
'    svg: ['xDesL', 'xFundoL', 'xTitL'], csv: ['xEscopoL']}[fmt];
'  for (const id of ['xEscopoL', 'xArqL', 'xTamL', 'xDesL', 'xFundoL', 'xTitL', 'previa', 'xCopiar'])
'    $(id).hidden = !ver.includes(id) || (!temArq && (id === 'xArqL' || id === 'xTamL'));
'  $('xDica').textContent = DICAS[fmt];
'  for (const b of [$('xCopiar'), $('xBaixar')]) if (b._t) { clearTimeout(b._t); b._t = 0; }
'  $('xCopiar').textContent = fmt === 'png' ? 'Copiar imagem' : 'Copiar texto';
'  $('xBaixar').textContent = 'Baixar .' + (fmt === 'texto' ? 'txt' : fmt);
'  if (fmt === 'texto') { if (!doMapa || $('xEscopo').value !== 'tudo') exportar(); }
'  else if (fmt === 'csv') {
'    const e = $('xEscopo').value, ini = inicioCsv();
'    const n = e === 'tela' ? linhas.filter(l => !l.mais).length : 1 + nPastas[ini] + (comArq ? nArqs[ini] : 0);
'    $('peso').textContent = plural(n, 'linha', 'linhas') + ' na planilha, além do cabeçalho.';
'  } else if (!doMapa || $('xDes').value === 'tela') infoImagem();
'}
'async function copiarImagem(b) {
'  const c = gerarPng(); if (!c) return aviso(b, 'Grande demais: use SVG');
'  try { await navigator.clipboard.write([new ClipboardItem({'image/png': new Promise((ok, erro) => c.toBlob(x => x ? ok(x) : erro()))})]); aviso(b, 'Copiado'); }
'  catch (e) { aviso(b, 'Não copiou: use Baixar'); }
'}
'document.querySelectorAll('[data-fmt]').forEach(b => b.onclick = () => {
'  fmt = b.dataset.fmt; document.querySelectorAll('[data-fmt]').forEach(x => x.setAttribute('aria-pressed', x === b)); atualizarExport();
'});
'$('bExportar').onclick = () => { $('painel').hidden = false; atualizarExport(); redesenhar(); document.querySelector('[data-fmt][aria-pressed=true]').focus(); };
'$('xFechar').onclick = () => { $('painel').hidden = true; redesenhar(); $('bExportar').focus(); };
'for (const i of ['xEscopo', 'xArq', 'xTam', 'xDes', 'xFundo', 'xTit']) $(i).onchange = () => atualizarExport();
'$('xCopiar').onclick = () => fmt === 'png' ? copiarImagem($('xCopiar')) : copiar(texto, $('xCopiar'));
'$('xBaixar').onclick = () => {
'  const b = $('xBaixar');
'  if (fmt === 'texto') baixar(new Blob(['\ufeff' + texto.replace(/\n/g, '\r\n')], {type: 'text/plain'}), 'txt');
'  else if (fmt === 'csv') baixar(new Blob(['\ufeff' + gerarCsv()], {type: 'text/csv'}), 'csv');
'  else if (fmt === 'svg') baixar(new Blob([gerarSvg()], {type: 'image/svg+xml'}), 'svg', 'Mapa');
'  else { const c = gerarPng(); if (!c) return aviso(b, 'Grande demais: use SVG'); c.toBlob(x => x ? baixar(x, 'png', 'Mapa') : aviso(b, 'Grande demais: use SVG')); }
'};
'$('bCaminho').onclick = () => copiar(caminho(sel), $('bCaminho'));
'
'/* ---------- início ---------- */
'document.title = 'Mapa - ' + I[0][NOME];
'$('titulo').textContent = $('titulo').title = M.raiz;
'{
'  const semA = M.semAcesso.length, t = [resumoPasta(0), 'varrido em ' + M.data];
'  if (!temArq) t.push('somente pastas');
'  if (M.niveis) t.push('até ' + plural(M.niveis, 'nível', 'níveis'));
'  if (semA) t.push(plural(semA, 'pasta sem acesso', 'pastas sem acesso'));
'  if (M.ocultosFora) t.push(plural(M.ocultosFora, 'oculto fora', 'ocultos fora'));
'  $('resumo').textContent = t.join(' · ');
'}
'if (!temArq) $('xArqL').hidden = $('xTamL').hidden = true;
'if (N > 3000) $('xArq').value = '5';
'lerTema(); placar(); abrirAte((filhos[0] || []).length > 14 ? 1 : 2); montar(); detalhar();
'cssW = cv.clientWidth; cssH = cv.clientHeight; verInteiro(.9);
'new ResizeObserver(redesenhar).observe($('palco'));
'escuro.addEventListener('change', () => { lerTema(); redesenhar(); });
'</script>
'</body>
'</html>
''@
'
'# =====================================================================
'#  JANELA
'# =====================================================================
'Add-Type -AssemblyName System.Windows.Forms
'Add-Type -AssemblyName System.Drawing
'
'try {
'    [System.Windows.Forms.Application]::EnableVisualStyles()
'    $estado = @{ Cancelar = $false; Varrendo = $false }
'    $destino = [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), 'Mapa de Pastas')
'
'    $f = New-Object System.Windows.Forms.Form
'    $f.Text = 'Mapa de Pastas'
'    $f.ClientSize = New-Object System.Drawing.Size 560, 372
'    $f.FormBorderStyle = 'FixedSingle'
'    $f.MaximizeBox = $false
'    $f.StartPosition = 'CenterScreen'
'    $f.Font = New-Object System.Drawing.Font 'Segoe UI', 9.5
'    $f.BackColor = [System.Drawing.Color]::White
'
'    function Add-Controle {
'        param([string]$Tipo, [int]$X, [int]$Y, [int]$L, [int]$A, [string]$Texto)
'        $c = New-Object "System.Windows.Forms.$Tipo"
'        $c.Location = New-Object System.Drawing.Point $X, $Y
'        $c.Size = New-Object System.Drawing.Size $L, $A
'        if ($Texto) { $c.Text = $Texto }
'        $f.Controls.Add($c)
'        return $c
'    }
'
'    [void](Add-Controle 'Label' 20 18 520 20 'Pasta para varrer (digite, cole ou procure)')
'    $txtPasta = Add-Controle 'TextBox' 20 41 410 26 ''
'    $btnProcurar = Add-Controle 'Button' 440 39 100 29 'Procurar...'
'
'    [void](Add-Controle 'Label' 20 84 520 20 'O que varrer')
'    $rbPastas = Add-Controle 'RadioButton' 22 106 240 24 'Somente pastas'
'    $rbArquivos = Add-Controle 'RadioButton' 270 106 260 24 'Pastas + arquivos'
'    $rbPastas.Checked = $true
'
'    [void](Add-Controle 'Label' 20 146 200 20 'Quantos níveis descer')
'    $cbNiveis = Add-Controle 'ComboBox' 20 168 200 26 ''
'    $cbNiveis.DropDownStyle = 'DropDownList'
'    [void]$cbNiveis.Items.AddRange([object[]]@('Todos', '1 nível', '2 níveis', '3 níveis', '4 níveis', '5 níveis', '6 níveis', '7 níveis', '8 níveis'))
'    $cbNiveis.SelectedIndex = 0
'    $ckOcultos = Add-Controle 'CheckBox' 270 168 270 24 'Incluir ocultos e de sistema'
'
'    [void](Add-Controle 'Label' 20 208 520 20 'Não abrir pastas com estes nomes (separe com ;)')
'    $txtIgnorar = Add-Controle 'TextBox' 20 230 520 26 '$RECYCLE.BIN; System Volume Information; node_modules; .git; .venv; __pycache__'
'
'    $lblStatus = Add-Controle 'Label' 20 274 520 40 'A varredura só lê. Nada é alterado na pasta.'
'    $lblStatus.ForeColor = [System.Drawing.Color]::DimGray
'    $lblStatus.AutoEllipsis = $true
'    $lblStatus.UseMnemonic = $false
'
'    $btnAbrir = Add-Controle 'Button' 20 322 170 34 'Ver mapas salvos'
'    $btnVarrer = Add-Controle 'Button' 400 322 140 34 'Varrer'
'    $btnVarrer.BackColor = [System.Drawing.Color]::FromArgb(31, 92, 74)
'    $btnVarrer.ForeColor = [System.Drawing.Color]::White
'    $btnVarrer.FlatStyle = 'Flat'
'    $btnVarrer.FlatAppearance.BorderSize = 0
'    $f.AcceptButton = $btnVarrer
'
'    if ($env:MAPA_ALVO -and [IO.Directory]::Exists($env:MAPA_ALVO)) { $txtPasta.Text = $env:MAPA_ALVO }
'
'    $btnProcurar.Add_Click({
'        $d = New-Object System.Windows.Forms.FolderBrowserDialog
'        $d.Description = 'Escolha a pasta para varrer'
'        $d.ShowNewFolderButton = $false
'        $p = Resolve-PastaDigitada $txtPasta.Text
'        if ($p -and [IO.Directory]::Exists($p)) { $d.SelectedPath = $p }
'        if ($d.ShowDialog($f) -eq 'OK') { $txtPasta.Text = $d.SelectedPath }
'        $d.Dispose()
'    })
'
'    $btnAbrir.Add_Click({
'        try {
'            if (-not [IO.Directory]::Exists($destino)) { [void][IO.Directory]::CreateDirectory($destino) }
'            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $destino + '"')
'        } catch { $lblStatus.Text = 'Não consegui abrir a pasta: ' + $_.Exception.Message }
'    })
'
'    $f.Add_FormClosing({
'        param($origem, $ev)
'        if ($estado.Varrendo) { $estado.Cancelar = $true; $ev.Cancel = $true }
'    })
'
'    $btnVarrer.Add_Click({
'        if ($estado.Varrendo) { $estado.Cancelar = $true; return }
'
'        $pasta = Resolve-PastaDigitada $txtPasta.Text
'        if (-not $pasta) { $lblStatus.Text = 'Escolha uma pasta primeiro.'; return }
'        if (-not [IO.Path]::IsPathRooted($pasta) -or -not [IO.Directory]::Exists($pasta)) {
'            $lblStatus.Text = 'Pasta não encontrada. Confira o caminho, por exemplo C:\Clientes ou \\servidor\pasta.'
'            return
'        }
'
'        $estado.Cancelar = $false
'        $estado.Varrendo = $true
'        $btnVarrer.Text = 'Cancelar'
'        $travar = @($txtPasta, $btnProcurar, $rbPastas, $rbArquivos, $cbNiveis, $ckOcultos, $txtIgnorar)
'        foreach ($c in $travar) { $c.Enabled = $false }
'        try {
'            $r = Invoke-Varredura -Raiz $pasta -ComArquivos $rbArquivos.Checked -ComOcultos $ckOcultos.Checked `
'                -MaxNiveis $cbNiveis.SelectedIndex -Ignorar ($txtIgnorar.Text -split ';') -Controle $estado -Progresso {
'                    param($qtd, $onde)
'                    $lblStatus.Text = ('{0:N0} itens lidos' -f $qtd) + "`n" + $onde
'                    [System.Windows.Forms.Application]::DoEvents()
'                }
'            if ($null -eq $r) {
'                $lblStatus.Text = 'Varredura cancelada.'
'            } elseif ($r.RaizSemAcesso) {
'                $lblStatus.Text = 'O Windows negou acesso a essa pasta. Tente com um usuário que tenha permissão nela.'
'            } else {
'                $lblStatus.Text = 'Montando o mapa...'
'                [System.Windows.Forms.Application]::DoEvents()
'                $arq = Save-Mapa -Json $r.Json -Raiz $pasta -Destino $destino
'                Start-Process -FilePath $arq
'                $lblStatus.Text = ('Pronto: {0:N0} itens. O mapa abriu no navegador.' -f $r.Total) + "`nSalvo em " + $destino
'            }
'        } catch {
'            $lblStatus.Text = 'Não deu certo: ' + $_.Exception.Message
'        } finally {
'            $estado.Varrendo = $false
'            $btnVarrer.Text = 'Varrer'
'            foreach ($c in $travar) { $c.Enabled = $true }
'        }
'    })
'
'    $f.Add_Shown({ $f.WindowState = 'Minimized'; $f.WindowState = 'Normal'; $f.Activate() })
'    [void]$f.ShowDialog()
'    $f.Dispose()
'} catch {
'    [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Mapa de Pastas')
'}
'