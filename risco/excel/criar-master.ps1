# criar-master.ps1 — monta a planilha master do Controle de Retorno da Cardiologia em Excel (.xlsm com macros).
# Usa o Excel instalado (COM). Precisa da opção do Excel "Confiar no acesso ao modelo de objeto do projeto do VBA"
# (Arquivo > Opções > Central de Confiabilidade > Configurações de Macro) LIGADA enquanto roda (pode desligar depois).
#
#   powershell -ExecutionPolicy Bypass -File criar-master.ps1 [-Saida <arquivo.xlsm>] [-Carregar] [-Substituir]
#     -Carregar   depois de montar, importa robo\klingo-robo.xlsx (dados do robô do Klingo)
#     -Substituir apaga a planilha existente (sem isso, recusa sobrescrever)
#
# PAINEL (mesmo desenho da versão Google): faixa · botões (macros e atalhos para as abas) · filtros Polo/Programa ·
# cartões · barras de progresso · BUSCAR PACIENTE (fórmula) · tabelas por polo e "o que falta" · gráfico · ajuda.
# Nomes usados pelas macros/fórmulas: CfgNaoPedido, UltimoRobo, ArquivoRobo, UltimaReorg, FiltroPolo, FiltroProg.
param(
  [string]$Saida = (Join-Path $PSScriptRoot '..\..\..\planilhas\consultas\cardio\Controle_Cardiologia_MASTER.xlsm'),
  [switch]$Carregar,
  [switch]$Substituir
)
$ErrorActionPreference = 'Stop'
$Saida = [IO.Path]::GetFullPath($Saida)
$pasta = Split-Path -Parent $Saida
$arqRobo = Join-Path $pasta 'robo\klingo-robo.xlsx'
if ((Test-Path $Saida) -and -not $Substituir) { throw "A planilha já existe: $Saida (use -Substituir para refazer)" }
$bas = (Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'ControleCardio.bas')) -split "`r?`n" | Where-Object { $_ -notmatch '^Attribute ' }
$tw = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'ThisWorkbook.cls')
$tw = ($tw -split "`r?`n" | Where-Object { $_ -notmatch "^'" }) -join "`r`n"

$NAO = 'NÃO APTOS'; $APTO = 'APTOS'; $REAL = 'JÁ REALIZOU'; $PAINEL = 'PAINEL'; $CONF = 'CONFERIR'; $KLINGO = 'KLINGO'; $HIST = 'HISTÓRICO DE MUDANÇAS'  # "Histórico" sozinho é nome reservado no Excel em português
$COLS = @('PACIENTE', 'SITUAÇÃO', 'MOVER P/ APTOS', 'CPF', 'TELEFONE', 'POLO', 'PROGRAMA', '1ª CONSULTA', 'RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO', 'RETORNO', 'OBSERVAÇÃO', 'EVIDÊNCIAS NO KLINGO', 'VERIFICADO EM')
$LARG = @(42, 40, 22, 16, 30, 12, 18, 13, 13, 13, 13, 13, 13, 15, 34, 40, 80, 16)
$KCOLS = @('CPF', 'PACIENTE', 'TELEFONE', 'POLO', 'PROGRAMA', '1ª CONSULTA', 'RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO', 'JÁ REALIZOU', 'RETORNO', 'EVIDÊNCIAS NO KLINGO', 'VERIFICADO EM', 'OBS. PLANILHA ANTIGA')
$MAXL = 5000
function Cor($hex) { $r = [Convert]::ToInt32($hex.Substring(0, 2), 16); $g = [Convert]::ToInt32($hex.Substring(2, 2), 16); $b = [Convert]::ToInt32($hex.Substring(4, 2), 16); return $r + 256 * $g + 65536 * $b }
function Escrever($ws, $lin, $col, $valores) { for ($i = 0; $i -lt $valores.Count; $i++) { $ws.Cells.Item($lin, $col + $i).Value2 = [string]$valores[$i] } }
$M = [Type]::Missing
# cores de cada aba: forte, clara (as mesmas do Google)
$COR = @{ $NAO = @('C62828', 'FFEBEE'); $APTO = @('2E7D32', 'E8F5E9'); $REAL = @('1565C0', 'E3F2FD'); $CONF = @('EF6C00', 'FFF3E0'); $KLINGO = @('616161', 'F5F5F5'); $HIST = @('6A1B9A', 'F3E5F5'); $PAINEL = @('1F4E78', 'EAF1F8') }
$FUNDO = Cor 'F4F6F9'

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
# formato de milhar no idioma do Excel (o NumberFormat pelo PowerShell é lido no idioma local: '#,##0' virava '1263,0')
$FMT = '#' + $xl.International(4) + '##0'
try {
  $wb = $xl.Workbooks.Add()
  try { $vbp = $wb.VBProject; $null = $vbp.VBComponents.Count }
  catch { throw 'O Excel bloqueou o acesso ao projeto VBA. Ligue: Arquivo > Opções > Central de Confiabilidade > Configurações da Central > Configurações de Macro > "Confiar no acesso ao modelo de objeto do projeto do VBA" e rode de novo.' }
  # --- macros
  $mod = $vbp.VBComponents.Add(1); $mod.Name = 'ControleCardio'; $mod.CodeModule.AddFromString(($bas -join "`r`n"))
  $vbp.VBComponents.Item($wb.CodeName).CodeModule.AddFromString($tw)
  # --- abas
  $nomes = @($PAINEL, $NAO, $APTO, $REAL, $CONF, $KLINGO, $HIST)
  while ($wb.Worksheets.Count -lt $nomes.Count) { $null = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  for ($i = 0; $i -lt $nomes.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $nomes[$i]; $wb.Worksheets.Item($i + 1).Tab.Color = (Cor $COR[$nomes[$i]][0]) }
  $azul = Cor $COR[$PAINEL][0]
  function Cabecalho($ws, $cols, $larg, $cor) {
    $r = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $cols.Count))
    Escrever $ws 1 1 $cols; $r.Font.Bold = $true; $r.Font.Color = (Cor 'FFFFFF'); $r.Interior.Color = $cor
    $r.HorizontalAlignment = -4108; $r.VerticalAlignment = -4108; $r.WrapText = $true; $ws.Rows.Item(1).RowHeight = 32
    for ($i = 0; $i -lt $larg.Count; $i++) { $ws.Columns.Item($i + 1).ColumnWidth = $larg[$i] }
  }
  function Congelar($ws, $linha, $coluna) {
    $ws.Activate(); $w = $xl.ActiveWindow; if (-not $w) { return }
    $w.FreezePanes = $false; $w.SplitColumn = $coluna; $w.SplitRow = $linha; $w.FreezePanes = $true
  }
  # --- PAINEL: primeiro só as células com nome (as fórmulas das tabelas usam CfgNaoPedido)
  $p = $wb.Worksheets.Item($PAINEL)
  $p.Range('N45').Value2 = 'NÃO'; $v = $p.Range('N45').Validation; $v.Delete(); $v.Add(3, 1, 1, 'NÃO,SIM') | Out-Null
  $p.Range('C5').Value2 = 'TODOS'; $v = $p.Range('C5').Validation; $v.Delete(); $v.Add(3, 1, 1, 'TODOS,Samambaia,Sobradinho') | Out-Null
  $p.Range('E5').Value2 = 'TODOS'; $v = $p.Range('E5').Validation; $v.Delete(); $v.Add(3, 1, 1, 'TODOS,RISCO CIRÚRGICO,ADULTO') | Out-Null
  $p.Range('P2').NumberFormat = 'dd/mm/yyyy hh:mm'; $p.Range('P3').Value2 = $arqRobo
  foreach ($n in @(@('CfgNaoPedido', 'N45'), @('UltimoRobo', 'P2'), @('ArquivoRobo', 'P3'), @('UltimaReorg', 'D2'), @('FiltroPolo', 'C5'), @('FiltroProg', 'E5'))) {
    $null = $wb.Names.Add($n[0], "='$PAINEL'!`$$($n[1] -replace '(\d+)', '$$$1')")
  }
  # --- abas de status (Tabelas do Excel)
  $ultima = $MAXL
  $verde = Cor 'C8E6C9'; $vermelho = Cor 'FFCDD2'
  $tabs = @(@($NAO, 'tNaoAptos'), @($APTO, 'tAptos'), @($REAL, 'tJaRealizou'))
  foreach ($par in $tabs) {
    $ws = $wb.Worksheets.Item($par[0]); $cols = $COLS.Clone(); if ($par[0] -ne $NAO) { $cols[2] = '—' } else { $cols[2] = '➜ MOVER P/ APTOS' }
    $forte = Cor $COR[$par[0]][0]
    Cabecalho $ws $cols $LARG $forte
    $lo = $ws.ListObjects.Add(1, $ws.Range('A1:R2'), $M, 1); $lo.Name = $par[1]; $lo.TableStyle = 'TableStyleLight1'; $lo.ShowAutoFilter = $true
    $ws.Range('A1:R1').Interior.Color = $forte; $ws.Range('A1:R1').Font.Color = (Cor 'FFFFFF')
    if ($par[0] -eq $REAL) { $lo.ListColumns.Item(2).DataBodyRange.Formula2 = $xl.Run('ControleCardio.FormulaRealizou') }
    else { $lo.ListColumns.Item(2).DataBodyRange.Formula2 = $xl.Run('ControleCardio.FormulaSituacao') }
    if ($par[0] -eq $NAO) { $lo.ListColumns.Item(3).DataBodyRange.Formula2 = $xl.Run('ControleCardio.FormulaBotao') }
    $v = $ws.Range("G2:G$ultima").Validation; $v.Delete(); $v.Add(3, 1, 1, 'RISCO CIRÚRGICO,ADULTO,A DEFINIR') | Out-Null
    $v = $ws.Range("I2:N$ultima").Validation; $v.Delete(); $v.Add(3, 1, 1, 'SIM,NÃO,VENCIDO,NÃO PEDIDO,?') | Out-Null; $v.ShowError = $false
    $ws.Range("I2:N$ultima").HorizontalAlignment = -4108; $ws.Range("I2:N$ultima").Font.Size = 9; $ws.Range("C2:C$ultima").HorizontalAlignment = -4108
    $ws.Range("A2:R$ultima").VerticalAlignment = -4108; $ws.Range("A2:R$ultima").RowHeight = 20
    $ws.Range("A2:A$ultima").Font.Bold = $true; $ws.Range("B2:B$ultima").Font.Bold = $true
    # cores (sem fórmulas com nomes de função: o Excel em português exigiria nomes traduzidos)
    $ws.Activate(); $ws.Range('L2').Select()
    $fc = $ws.Range("L2:N$ultima").FormatConditions.Add(2, $M, '=$G2="RISCO CIRÚRGICO"'); $fc.Interior.Color = (Cor 'EEEEEE'); $fc.Font.Color = (Cor '999999'); $fc.StopIfTrue = $true
    $ex = $ws.Range("I2:N$ultima")
    $fc = $ex.FormatConditions.Add(9, $M, $M, $M, 'SIM', 2); $fc.Interior.Color = $verde; $fc.Font.Color = (Cor '1B5E20')
    $fc = $ex.FormatConditions.Add(1, 3, '="NÃO PEDIDO"'); $fc.Interior.Color = (Cor 'F3E5F5'); $fc.Font.Color = (Cor '6A1B9A')
    $fc = $ex.FormatConditions.Add(1, 3, '="NÃO"'); $fc.Interior.Color = $vermelho; $fc.Font.Color = (Cor 'B71C1C')
    $fc = $ex.FormatConditions.Add(1, 3, '="VENCIDO"'); $fc.Interior.Color = (Cor 'FFCCBC'); $fc.Font.Color = (Cor 'BF360C')
    $fc = $ex.FormatConditions.Add(1, 3, '="?"'); $fc.Interior.Color = (Cor 'FFF59D')
    $sit = $ws.Range("B2:B$ultima")
    $fc = $sit.FormatConditions.Add(9, $M, $M, $M, '✅', 2); $fc.Interior.Color = (Cor 'A5D6A7')
    $fc = $sit.FormatConditions.Add(9, $M, $M, $M, '❌', 2); $fc.Font.Color = (Cor 'B71C1C')
    $fc = $sit.FormatConditions.Add(9, $M, $M, $M, '⚠', 2); $fc.Interior.Color = (Cor 'FFE0B2'); $fc.Font.Color = (Cor 'E65100')
    $fc = $sit.FormatConditions.Add(9, $M, $M, $M, '✔', 2); $fc.Interior.Color = (Cor 'BBDEFB'); $fc.Font.Color = (Cor '0D47A1')
    if ($par[0] -eq $NAO) {
      $fc = $ws.Range("C2:C$ultima").FormatConditions.Add(9, $M, $M, $M, '➜', 2); $fc.Interior.Color = (Cor '2E7D32'); $fc.Font.Color = (Cor 'FFFFFF'); $fc.Font.Bold = $true
    }
    $ws.Range('A1').Select()
    Congelar $ws 1 3
  }

  # ======================= PAINEL (depois das tabelas, que as fórmulas citam) =======================
  $p.Activate(); $xl.ActiveWindow.DisplayGridlines = $false; $xl.ActiveWindow.Zoom = 90
  $larg = @(2, 16, 34, 26, 16, 14, 17, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 28, 2, 14, 14, 14, 14)
  for ($i = 0; $i -lt $larg.Count; $i++) { $p.Columns.Item($i + 1).ColumnWidth = [double]$larg[$i] }
  $p.Range('A1:O70').Interior.Color = $FUNDO; $p.Range('A1:O70').VerticalAlignment = -4108; $p.Range('A1:O70').Font.Color = (Cor '263238')
  $alt = @{ 1 = 40; 2 = 18; 3 = 30; 4 = 6; 5 = 22; 6 = 6; 7 = 22; 8 = 26; 9 = 26; 10 = 18; 11 = 8; 12 = 20; 13 = 20; 14 = 10; 15 = 22; 16 = 24; 17 = 20; 33 = 10; 34 = 22; 35 = 26; 43 = 10; 44 = 22; 45 = 30; 46 = 8 }
  foreach ($k in $alt.Keys) { $p.Rows.Item($k).RowHeight = $alt[$k] }
  for ($r = 18; $r -le 32; $r++) { $p.Rows.Item($r).RowHeight = 18 }
  for ($r = 36; $r -le 42; $r++) { $p.Rows.Item($r).RowHeight = 20 }
  function Faixa($a1, $txt, $cor, $tam) {
    $r = $p.Range($a1); [void]$r.Merge(); $r.Cells.Item(1, 1).Value2 = $txt; $r.Interior.Color = $cor; $r.Font.Color = (Cor 'FFFFFF'); $r.Font.Bold = $true
    $r.Font.Size = $tam; $r.IndentLevel = 1
  }
  function Vao($r) { foreach ($b in 7, 8, 9, 10) { $e = $r.Borders.Item($b); $e.LineStyle = 1; $e.Weight = 4; $e.Color = $FUNDO } }
  # 1–2: faixa e última atualização
  Faixa 'B1:N1' '❤  CONTROLE DE RETORNO — CARDIOLOGIA' $azul 20
  $r = $p.Range('B2:C2'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = 'Última atualização ▸'; $r.HorizontalAlignment = -4152; $r.Font.Bold = $true
  $r = $p.Range('D2:N2'); $r.Merge(); $r.IndentLevel = 1
  $p.Range('B2:N2').Interior.Color = (Cor $COR[$PAINEL][1]); $p.Range('B2:N2').Font.Color = $azul
  # 3: botões (formas): duas macros e os atalhos para as abas
  function Botao($a1, $txt, $cor, $macro, $aba) {
    $r = $p.Range($a1); $s = $p.Shapes.AddShape(5, $r.Left + 2, $r.Top + 2, $r.Width - 4, $r.Height - 4)
    $s.Fill.ForeColor.RGB = $cor; $s.Line.Visible = 0
    $s.Shadow.Visible = -1; $s.Shadow.OffsetX = 0; $s.Shadow.OffsetY = 1.5; $s.Shadow.Blur = 3; $s.Shadow.Transparency = 0.65
    $t = $s.TextFrame2; $t.TextRange.Text = $txt; $t.TextRange.Font.Bold = -1; $t.TextRange.Font.Size = 10.5
    $t.TextRange.Font.Fill.ForeColor.RGB = (Cor 'FFFFFF'); $t.TextRange.ParagraphFormat.Alignment = 2; $t.VerticalAnchor = 3
    $t.MarginLeft = 2; $t.MarginRight = 2; $t.WordWrap = 0
    if ($macro) { $s.OnAction = $macro }
    if ($aba) { $null = $p.Hyperlinks.Add($s, '', "'$aba'!A1", "Abrir a aba $aba") }
    $s.Placement = 2  # move com as células, não muda de tamanho
  }
  Botao 'B3:C3' '⟳  ATUALIZAR DO KLINGO' $azul 'ControleCardio.AtualizarDoKlingo' $null
  Botao 'D3' '↕  REORGANIZAR' (Cor '37474F') 'ControleCardio.ReorganizarAgora' $null
  Botao 'E3:F3' '❌  NÃO APTOS  ➜' (Cor $COR[$NAO][0]) $null $NAO
  Botao 'G3:H3' '✅  APTOS  ➜' (Cor $COR[$APTO][0]) $null $APTO
  Botao 'I3:J3' '✔  JÁ REALIZOU  ➜' (Cor $COR[$REAL][0]) $null $REAL
  Botao 'K3:L3' '🔎  CONFERIR  ➜' (Cor $COR[$CONF][0]) $null $CONF
  Botao 'M3:N3' '🕘  HISTÓRICO  ➜' (Cor $COR[$HIST][0]) $null $HIST
  # 5: filtros do painel
  $p.Range('B5').Value2 = 'Polo ▸'; $p.Range('D5').Value2 = 'Programa ▸'
  foreach ($a in 'B5', 'D5') { $p.Range($a).Font.Bold = $true; $p.Range($a).HorizontalAlignment = -4152 }
  $p.Range('E5:F5').Merge()
  foreach ($a in 'C5', 'E5:F5') { $r = $p.Range($a); $r.Interior.Color = (Cor 'FFFFFF'); $r.Font.Bold = $true; $r.HorizontalAlignment = -4108; $r.BorderAround(1, 2, $M, (Cor '90A4AE')) | Out-Null }
  $r = $p.Range('G5:N5'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = '◂ escolha para o painel mostrar só um polo ou um programa (cartões, barras e "o que falta")'
  $r.Font.Italic = $true; $r.Font.Color = (Cor '78909C'); $r.IndentLevel = 1
  # 7–10: cartões
  $filtro = { param($t) "*((($t[POLO]=FiltroPolo)+(FiltroPolo=""TODOS""))>0)*((($t[PROGRAMA]=FiltroProg)+(FiltroProg=""TODOS""))>0)" }
  $cartoes = @(
    @('B', 'C', $NAO, '❌  NÃO APTOS', '➜ abrir a lista (faltam exames)', "=SUMPRODUCT((tNaoAptos[PACIENTE]<>"""")$(& $filtro 'tNaoAptos'))"),
    @('D', 'E', $APTO, '✅  APTOS', '➜ abrir a lista (prontos para chamar)', "=SUMPRODUCT((tAptos[PACIENTE]<>"""")$(& $filtro 'tAptos'))"),
    @('F', 'J', $REAL, '✔  JÁ REALIZOU', '➜ abrir a lista (retorno feito)', "=SUMPRODUCT((tJaRealizou[PACIENTE]<>"""")$(& $filtro 'tJaRealizou'))"),
    @('K', 'N', $CONF, '🔎  CONFERIR', '➜ abrir a lista (itens para olhar)', "=SUMPRODUCT(('$CONF'!`$A`$2:`$A`$6000<>"""")*((('$CONF'!`$C`$2:`$C`$6000=FiltroPolo)+(FiltroPolo=""TODOS""))>0))")
  )
  foreach ($c in $cartoes) {
    $forte = Cor $COR[$c[2]][0]; $clara = Cor $COR[$c[2]][1]
    Faixa "$($c[0])7:$($c[1])7" $c[3] $forte 12; $r = $p.Range("$($c[0])7:$($c[1])7"); $r.HorizontalAlignment = -4108; $r.IndentLevel = 0
    $r = $p.Range("$($c[0])8:$($c[1])9"); $r.Merge(); $r.Interior.Color = $clara; $r.Font.Color = $forte; $r.Font.Bold = $true; $r.Font.Size = 28
    $r.HorizontalAlignment = -4108; $r.NumberFormatLocal = $FMT; $r.Cells.Item(1, 1).Formula2 = $c[5]
    $r = $p.Range("$($c[0])10:$($c[1])10"); $r.Merge(); $r.Interior.Color = $clara; $r.Font.Color = $forte; $r.HorizontalAlignment = -4108
    $r.Cells.Item(1, 1).Formula2 = "=HYPERLINK(""#'$($c[2])'!A1"",""$($c[4])"")"
    Vao $p.Range("$($c[0])7:$($c[1])10")
  }
  # 12–13: barras de progresso (barra de dados numa célula com a fração)
  function Barra($lin, $rot, $val, $cor, $txt) {
    $r = $p.Range("B${lin}:C$lin"); $r.Merge(); $r.Cells.Item(1, 1).Value2 = $rot; $r.Font.Bold = $true; $r.HorizontalAlignment = -4152
    $r = $p.Range("D${lin}:L$lin"); $r.Merge(); $r.Cells.Item(1, 1).Formula2 = "=IFERROR($val,0)"; $r.NumberFormat = ';;;'; $r.Interior.Color = (Cor 'E3E8EF')
    $fc = $r.FormatConditions.AddDatabar(); $fc.MinPoint.Modify(0, 0); $fc.MaxPoint.Modify(0, 1); $fc.BarColor.Color = $cor; $fc.BarFillType = 0; $fc.ShowValue = $false
    $r = $p.Range("M${lin}:N$lin"); $r.Merge(); $r.Cells.Item(1, 1).Formula2 = $txt; $r.Font.Bold = $true; $r.IndentLevel = 1
  }
  Barra 12 '✔ Já realizaram o retorno' 'F8/(B8+D8+F8)' (Cor $COR[$REAL][0]) '=TEXT(IFERROR(F8/(B8+D8+F8),0),"0%")&"  ("&F8&" de "&(B8+D8+F8)&")"'
  Barra 13 '✅ Prontos para chamar' 'D8/(B8+D8)' (Cor $COR[$APTO][0]) '=TEXT(IFERROR(D8/(B8+D8),0),"0%")&" dos que faltam  ("&D8&" de "&(B8+D8)&")"'
  # 15–32: BUSCAR PACIENTE
  Faixa 'B15:N15' '🔎  BUSCAR PACIENTE' $azul 11
  $p.Range('B16').Value2 = 'Nome ou CPF ▸'; $p.Range('B16').Font.Bold = $true; $p.Range('B16').HorizontalAlignment = -4152
  $r = $p.Range('C16'); $r.Interior.Color = (Cor 'FFFDE7'); $r.Font.Size = 12; $r.Font.Bold = $true; $r.BorderAround(1, 4, $M, (Cor 'F9A825')) | Out-Null
  $r = $p.Range('D16:N16'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = '◂ digite 3 letras ou mais do nome (sem acento) ou parte do CPF e tecle Enter: mostra a aba, a situação e os exames (até 15 pacientes)'
  $r.Font.Italic = $true; $r.Font.Color = (Cor '78909C'); $r.IndentLevel = 1
  Escrever $p 17 2 @('ABA', 'PACIENTE', 'SITUAÇÃO', 'CPF', 'POLO', 'PROGRAMA', 'RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGO', 'RETORNO')
  $r = $p.Range('B17:N17'); $r.Interior.Color = (Cor 'DFE7F1'); $r.Font.Color = $azul; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108
  $r = $p.Range('B18:N32'); $r.Interior.Color = (Cor 'FFFFFF'); $e = $r.Borders.Item(12); $e.LineStyle = 1; $e.Color = (Cor 'E0E6EE'); $e = $r.Borders.Item(9); $e.LineStyle = 1; $e.Color = (Cor 'E0E6EE')
  $p.Range('H18:M32').HorizontalAlignment = -4108; $p.Range('H18:M32').Font.Size = 9; $p.Range('C18:C32').Font.Bold = $true
  $tb = { param($t, $nome) "HSTACK(IF($t[PACIENTE]<>"""",""$nome"",""""),$t)" }
  $p.Range('B18').Formula2 = '=IF(LEN(TRIM(C16))<3,"",LET(q,TRIM(C16),d,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(q,".",""),"-","")," ",""),' +
    "t,VSTACK($(& $tb 'tNaoAptos' $NAO),$(& $tb 'tAptos' $APTO),$(& $tb 'tJaRealizou' $REAL))," +
    'nm,CHOOSECOLS(t,2),cp,SUBSTITUTE(SUBSTITUTE(CHOOSECOLS(t,5)&"",".",""),"-",""),' +
    'ok,(nm<>"")*(ISNUMBER(SEARCH(q,nm))+IF(AND(LEN(d)>=3,ISNUMBER(--d)),ISNUMBER(SEARCH(d,cp)),FALSE)),' +
    'IFERROR(TAKE(SORT(FILTER(CHOOSECOLS(t,1,2,3,5,7,8,10,11,12,13,14,15,16)&"",ok>0),2),15),"nenhum paciente encontrado com esse nome/CPF")))'
  # cores da busca
  $ex = $p.Range('H18:M32')
  $fc = $ex.FormatConditions.Add(9, $M, $M, $M, 'SIM', 2); $fc.Interior.Color = $verde; $fc.Font.Color = (Cor '1B5E20')
  $fc = $ex.FormatConditions.Add(1, 3, '="NÃO PEDIDO"'); $fc.Interior.Color = (Cor 'F3E5F5'); $fc.Font.Color = (Cor '6A1B9A')
  $fc = $ex.FormatConditions.Add(1, 3, '="NÃO"'); $fc.Interior.Color = $vermelho; $fc.Font.Color = (Cor 'B71C1C')
  $fc = $ex.FormatConditions.Add(1, 3, '="VENCIDO"'); $fc.Interior.Color = (Cor 'FFCCBC'); $fc.Font.Color = (Cor 'BF360C')
  $fc = $ex.FormatConditions.Add(1, 3, '="?"'); $fc.Interior.Color = (Cor 'FFF59D')
  foreach ($aba in $NAO, $APTO, $REAL) { $fc = $p.Range('B18:B32').FormatConditions.Add(1, 3, "=""$aba"""); $fc.Interior.Color = (Cor $COR[$aba][1]); $fc.Font.Color = (Cor $COR[$aba][0]); $fc.Font.Bold = $true }
  $st = $p.Range('D18:D32')
  $fc = $st.FormatConditions.Add(9, $M, $M, $M, '✅', 2); $fc.Interior.Color = (Cor 'A5D6A7')
  $fc = $st.FormatConditions.Add(9, $M, $M, $M, '❌', 2); $fc.Font.Color = (Cor 'B71C1C')
  $fc = $st.FormatConditions.Add(9, $M, $M, $M, '⚠', 2); $fc.Interior.Color = (Cor 'FFE0B2'); $fc.Font.Color = (Cor 'E65100')
  $fc = $st.FormatConditions.Add(9, $M, $M, $M, '✔', 2); $fc.Interior.Color = (Cor 'BBDEFB'); $fc.Font.Color = (Cor '0D47A1')
  # 34–42: tabelas
  Faixa 'B34:H34' '📊  PACIENTES POR POLO E PROGRAMA (todos)' $azul 11
  Faixa 'J34:N34' '🧪  O QUE FALTA NOS NÃO APTOS (com o filtro)' $azul 11
  Escrever $p 35 2 @('SITUAÇÃO', 'SAMAMBAIA · RISCO', 'SAMAMBAIA · ADULTO', 'SOBRADINHO · RISCO', 'SOBRADINHO · ADULTO', 'OUTROS', 'TOTAL')
  $r = $p.Range('B35:H35'); $r.Interior.Color = (Cor 'DFE7F1'); $r.Font.Color = $azul; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108; $r.WrapText = $true; $r.Font.Size = 9
  for ($i = 0; $i -lt 3; $i++) {
    $aba = $tabs[$i][0]; $t = $tabs[$i][1]; $lin = 36 + $i
    $cnt = { param($polo, $prog) "=COUNTIFS($t[POLO],""$polo"",$t[PROGRAMA],""$prog"")" }
    $p.Range("B$lin").Value2 = $aba; $p.Range("B$lin").Interior.Color = (Cor $COR[$aba][1]); $p.Range("B$lin").Font.Color = (Cor $COR[$aba][0]); $p.Range("B$lin").Font.Bold = $true
    $p.Range("C$lin").Formula2 = (& $cnt 'Samambaia' 'RISCO CIRÚRGICO'); $p.Range("D$lin").Formula2 = (& $cnt 'Samambaia' 'ADULTO')
    $p.Range("E$lin").Formula2 = (& $cnt 'Sobradinho' 'RISCO CIRÚRGICO'); $p.Range("F$lin").Formula2 = (& $cnt 'Sobradinho' 'ADULTO')
    $p.Range("H$lin").Formula2 = "=COUNTA($t[PACIENTE])"
    $p.Range("G$lin").Formula2 = "=H$lin-SUM(C${lin}:F$lin)"
  }
  Escrever $p 39 2 @('TOTAL'); foreach ($c in 'C', 'D', 'E', 'F', 'G', 'H') { $p.Range("${c}39").Formula2 = "=SUM(${c}36:${c}38)" }
  $p.Range('C36:H38').Interior.Color = (Cor 'FFFFFF'); $p.Range('B39:H39').Interior.Color = (Cor 'FFFFFF'); $p.Range('B39:H39').Font.Bold = $true
  $e = $p.Range('B39:H39').Borders.Item(8); $e.LineStyle = 1; $e.Weight = -4138; $e.Color = $azul
  $p.Range('C36:H39').HorizontalAlignment = -4108; $p.Range('C36:H39').NumberFormatLocal = $FMT
  # o que falta (NÃO APTOS, com o filtro do painel)
  $r = $p.Range('J35:K35'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = 'EXAME'; $p.Range('L35').Value2 = 'FALTA EM'; $p.Range('M35:N35').Merge()
  $r = $p.Range('J35:N35'); $r.Interior.Color = (Cor 'DFE7F1'); $r.Font.Color = $azul; $r.Font.Bold = $true; $r.HorizontalAlignment = -4108; $r.Font.Size = 9
  $fNao = & $filtro 'tNaoAptos'
  $exs = @(@('RX', 'RX', 0), @('ECG', 'ECG', 0), @('LAB (hemograma)', 'LAB', 0), @('ECTT (adulto)', 'ECTT', 1), @('HOLTER (adulto)', 'HOLTER', 1), @('ERGOMÉTRICO (adulto)', 'ERGOMÉTRICO', 1))
  for ($i = 0; $i -lt $exs.Count; $i++) {
    $lin = 36 + $i; $col = "tNaoAptos[$($exs[$i][1])]"
    $prog = if ($exs[$i][2]) { '*(tNaoAptos[PROGRAMA]="ADULTO")' } else { '*(((tNaoAptos[PROGRAMA]="RISCO CIRÚRGICO")+(tNaoAptos[PROGRAMA]="ADULTO"))>0)' }
    $r = $p.Range("J${lin}:K$lin"); $r.Merge(); $r.Cells.Item(1, 1).Value2 = $exs[$i][0]; $r.Font.Bold = $true; $r.Interior.Color = (Cor 'FFFFFF')
    $p.Range("L$lin").Formula2 = "=SUMPRODUCT((tNaoAptos[PACIENTE]<>"""")*(LEFT($col,3)<>""SIM"")*((($col<>""NÃO PEDIDO"")+(CfgNaoPedido<>""SIM""))>0)$prog$fNao)"
    $r = $p.Range("L$lin"); $r.HorizontalAlignment = -4108; $r.Font.Bold = $true; $r.Font.Color = (Cor $COR[$NAO][0]); $r.Interior.Color = (Cor 'FFFFFF'); $r.NumberFormatLocal = $FMT
    $r = $p.Range("M${lin}:N$lin"); $r.Merge(); $r.Cells.Item(1, 1).Formula2 = "=L$lin"; $r.NumberFormat = ';;;'; $r.Interior.Color = (Cor 'FFFFFF')
  }
  $fc = $p.Range('M36:N41').FormatConditions.AddDatabar(); $fc.MinPoint.Modify(0, 0); $fc.BarColor.Color = (Cor $COR[$NAO][0]); $fc.BarFillType = 0; $fc.ShowValue = $false
  $r = $p.Range('J42:K42'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = '⚠ programa a definir'; $r.Font.Bold = $true; $r.Interior.Color = (Cor 'FFFFFF')
  $p.Range('L42').Formula2 = "=SUMPRODUCT((tNaoAptos[PACIENTE]<>"""")*(tNaoAptos[PROGRAMA]=""A DEFINIR"")*(((tNaoAptos[POLO]=FiltroPolo)+(FiltroPolo=""TODOS""))>0))"
  $r = $p.Range('L42'); $r.HorizontalAlignment = -4108; $r.Font.Bold = $true; $r.Font.Color = (Cor 'E65100'); $r.Interior.Color = (Cor 'FFFFFF')
  $r = $p.Range('M42:N42'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = 'defina na coluna PROGRAMA'; $r.Font.Italic = $true; $r.Font.Color = (Cor '78909C'); $r.Interior.Color = (Cor 'FFFFFF')
  # 44+: gráfico, configuração e ajuda
  Faixa 'B44:H44' '📈  GRÁFICO — SITUAÇÃO POR POLO E PROGRAMA' $azul 11
  Faixa 'J44:N44' '⚙  CONFIGURAÇÃO E AJUDA' $azul 11
  $r = $p.Range('J45:M45'); $r.Merge(); $r.Cells.Item(1, 1).Value2 = 'Exame NÃO PEDIDO pelo médico conta como feito?'; $r.Font.Bold = $true; $r.WrapText = $true; $r.Interior.Color = (Cor 'FFFFFF')
  $r = $p.Range('N45'); $r.Interior.Color = (Cor 'FFFDE7'); $r.Font.Bold = $true; $r.HorizontalAlignment = -4108; $r.BorderAround(1, 4, $M, (Cor 'F9A825')) | Out-Null
  $leg = @(
    @('➜ MOVER P/ APTOS', 'Na aba NÃO APTOS, quando a SITUAÇÃO fica ✅ APTO aparece o botão verde na coluna C: clique, confirme, e o paciente vai para APTOS (ordem alfabética).'),
    @('📎 Exame trazido', 'Anexe o PDF no Klingo e marque SIM. O robô confirma na rodada seguinte; sem anexo, volta para NÃO e avisa em CONFERIR.'),
    @('SIM · NÃO · VENCIDO', 'SIM = o Klingo tem (ou o polo confirmou) · VENCIDO = hemograma com mais de 6 meses · NÃO PEDIDO = o médico não pediu · ? = anexo que o robô não lê.'),
    @('HOLTER · ERGO', 'Não ficam no Klingo: quem marca é o polo. O robô só escreve SIM quando acha o laudo.'),
    @('✔ JÁ REALIZOU', 'Retorno feito depois dos exames, ou conclusão do risco/parecer. ENCERRADO = sem exame pedido e o médico anotou que a cirurgia/o risco já foi feito.'),
    @('📅 RETORNO', 'AGENDADO dd/mm = já tem retorno marcado · CONSULTA dd/mm ANTES DOS EXAMES = ainda falta o retorno com os resultados.'),
    @('⟳ ATUALIZAR', 'Importa o arquivo do robô (robo\klingo-robo.xlsx). Ao abrir a planilha ela pergunta se há dados novos. CONFERIR = o que precisa de olho humano; HISTÓRICO = tudo que mudou.')
  )
  for ($i = 0; $i -lt $leg.Count; $i++) {
    $lin = 47 + $i; $p.Rows.Item($lin).RowHeight = 36
    $r = $p.Range("J${lin}:K$lin"); $r.Merge(); $r.Cells.Item(1, 1).Value2 = $leg[$i][0]; $r.Font.Bold = $true; $r.Font.Color = $azul; $r.WrapText = $true; $r.Interior.Color = (Cor 'FFFFFF')
    $r = $p.Range("L${lin}:N$lin"); $r.Merge(); $r.Cells.Item(1, 1).Value2 = $leg[$i][1]; $r.Font.Size = 8.5; $r.WrapText = $true; $r.Interior.Color = (Cor 'FFFFFF')
    $e = $p.Range("J${lin}:N$lin").Borders.Item(9); $e.LineStyle = 1; $e.Color = (Cor 'E0E6EE')
  }
  # dados do gráfico (P14:S18, colunas ocultas) e o gráfico
  Escrever $p 14 16 @('POLO · PROGRAMA', $NAO, $APTO, $REAL)
  $cats = @(@('C', 'Samambaia · Risco'), @('D', 'Samambaia · Adulto'), @('E', 'Sobradinho · Risco'), @('F', 'Sobradinho · Adulto'))
  for ($i = 0; $i -lt 4; $i++) { $lin = 15 + $i; $c = $cats[$i][0]; $p.Range("P$lin").Value2 = $cats[$i][1]; $p.Range("Q$lin").Formula2 = "=${c}36"; $p.Range("R$lin").Formula2 = "=${c}37"; $p.Range("S$lin").Formula2 = "=${c}38" }
  $area = $p.Range('B45:H58')
  $co = $p.ChartObjects().Add($area.Left + 2, $area.Top + 2, $area.Width - 4, 250)
  $ch = $co.Chart; $ch.ChartType = 52; $ch.SetSourceData($p.Range('P14:S18'), 2); $ch.PlotVisibleOnly = $false
  $ch.HasTitle = $false; $ch.HasLegend = $true; $ch.Legend.Position = -4160
  $coresSerie = @($COR[$NAO][0], $COR[$APTO][0], $COR[$REAL][0])
  for ($i = 1; $i -le 3; $i++) { $ch.FullSeriesCollection($i).Format.Fill.ForeColor.RGB = (Cor $coresSerie[$i - 1]) }
  $ch.ChartGroups(1).GapWidth = 60
  $p.Range('P:S').EntireColumn.Hidden = $true
  # --- CONFERIR / KLINGO / HISTÓRICO
  Cabecalho $wb.Worksheets.Item($CONF) @('PACIENTE', 'CPF', 'POLO', 'MOTIVO', 'DETALHE') @(42, 16, 12, 60, 110) (Cor $COR[$CONF][0])
  Cabecalho $wb.Worksheets.Item($KLINGO) $KCOLS @(16, 40, 30, 12, 18, 12, 11, 11, 11, 11, 11, 13, 12, 32, 80, 16, 60) (Cor $COR[$KLINGO][0])
  Cabecalho $wb.Worksheets.Item($HIST) @('DATA/HORA', 'PACIENTE', 'CPF', 'DE', 'PARA', 'QUEM', 'DETALHE') @(17, 40, 16, 24, 24, 34, 70) (Cor $COR[$HIST][0])
  foreach ($n in @($CONF, $KLINGO, $HIST)) { Congelar $wb.Worksheets.Item($n) 1 0; $wb.Worksheets.Item($n).Range('A1').AutoFilter() | Out-Null }
  $p.Activate(); $p.Range('C16').Select()
  if (Test-Path $Saida) { Remove-Item $Saida -Force }
  $wb.SaveAs($Saida, 52)
  "planilha criada: $Saida"
  if ($Carregar) {
    if (-not (Test-Path $arqRobo)) { "(sem $arqRobo — rode o robô e depois clique em ⟳ Atualizar do Klingo)" }
    else { $xl.Run('ControleCardio.AtualizarDoKlingoSilencioso'); $p.Activate(); $p.Range('C16').Select(); $wb.Save(); "dados do robô importados: " + $p.Range('D2').Text }
  }
  $wb.Close($false)
} finally {
  $xl.ScreenUpdating = $true; $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
