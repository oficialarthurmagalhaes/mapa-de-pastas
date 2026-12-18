"""Monta os dois arquivos de distribuicao a partir de src/.

    python build.py

Gera "Mapa de Pastas.vbs" (abre sem janela do cmd) e "Mapa de Pastas.bat" (reserva).
"""
from pathlib import Path

RAIZ = Path(__file__).parent
SRC = RAIZ / 'src'
MARCA = '#==INICIO' + '-POWERSHELL==#'

html = (SRC / 'modelo.html').read_text('utf-8').rstrip('\n')
assert not any(l.startswith("'@") for l in html.split('\n')), "modelo.html nao pode ter linha comecando com '@"
assert html.count('__DADOS__') == 1
base = (SRC / 'script.ps1').read_text('utf-8')
assert MARCA not in base

CABECALHO = '''MAPA DE PASTAS
De dois cliques para abrir, ou arraste uma pasta para cima deste arquivo.
Usa apenas o Windows PowerShell que ja vem no Windows. Nao instala nada,
nao acessa a internet e so le a pasta escolhida.'''


def gravar(nome, texto):
    (RAIZ / nome).write_bytes(texto.replace('\r\n', '\n').replace('\n', '\r\n').encode('utf-8'))


# .bat: o cmd aparece por um instante
ps = base.replace('__MODELO__', html)
cab = '\n'.join('rem  ' + l for l in CABECALHO.split('\n'))
gravar('Mapa de Pastas.bat', f'''@echo off
{cab}
setlocal DisableDelayedExpansion
set "MAPA_ESTE=%~f0"
set "MAPA_ALVO=%~1"
start "" "%SystemRoot%\\System32\\WindowsPowerShell\\v1.0\\powershell.exe" -NoProfile -STA -WindowStyle Hidden -Command "$t=[IO.File]::ReadAllText($env:MAPA_ESTE); & ([scriptblock]::Create($t.Substring($t.IndexOf('#==INICIO'+'-POWERSHELL==#'))))"
exit /b

{MARCA}
''' + ps)

# .vbs: sem janela do cmd; o PowerShell vai comentado com ' e o prefixo e retirado ao carregar
a = "$f.Add_Shown({ $f.Activate() })"
assert base.count(a) == 1
ps = base.replace(a, "$f.Add_Shown({ $f.WindowState = 'Minimized'; $f.WindowState = 'Normal'; $f.Activate() })")
ps = ps.replace('__MODELO__', html)
cab = '\n'.join("'  " + l for l in CABECALHO.split('\n'))
vbs = f'''{cab}
'  As linhas comentadas depois do marcador sao o programa em PowerShell.
Option Explicit
Dim sh, amb, cmd
Set sh = CreateObject("WScript.Shell")
Set amb = sh.Environment("Process")
amb("MAPA_ESTE") = WScript.ScriptFullName
amb("MAPA_ALVO") = ""
If WScript.Arguments.Count > 0 Then amb("MAPA_ALVO") = WScript.Arguments(0)
cmd = """%SystemRoot%\\System32\\WindowsPowerShell\\v1.0\\powershell.exe"" -NoProfile -STA -Command ""$t=[IO.File]::ReadAllText($env:MAPA_ESTE); $t=$t.Substring($t.IndexOf('#==INICIO'+'-POWERSHELL==#')) -replace '(?m)^\\x27',''; & ([scriptblock]::Create($t))"""
On Error Resume Next
sh.Run cmd, 0, False
If Err.Number <> 0 Then MsgBox "Nao foi possivel abrir o PowerShell: " & Err.Description, 48, "Mapa de Pastas"
WScript.Quit

'''
gravar('Mapa de Pastas.vbs', vbs + '\n'.join("'" + l for l in (MARCA + '\n' + ps).split('\n')))
print('ok')
