Attribute VB_Name = "ControleCardio"
' Controle de Retorno da Cardiologia - versao Excel (pedido de 10/11/2026). Mesmas regras do Apps Script
' (otools\risco\apps-script\ControleCardio.gs). Os dados vem do robo do Klingo: robo\klingo-robo.xlsx
' (node otools\risco\cardio-retorno.mjs atualizar). O Klingo e a verdade: o robo pode trocar a marcacao do polo
' (HOLTER/ERGOMETRICO: so troca para SIM; exame NAO PEDIDO que o polo marcou SIM: fica). Tudo que muda vai para a aba HISTORICO.
'   - "MOVER PARA APTOS" (aba NAO APTOS): clique na celula verde da coluna C -> confirma -> vai para APTOS em ordem alfabetica
'   - PAINEL: "Atualizar do Klingo" (importa o arquivo do robo) e "Reorganizar" (move pelo status e ordena de A a Z)
Option Explicit

Private Const ABA_PAINEL As String = "PAINEL"
Private Const ABA_NAO As String = "NÃO APTOS"
Private Const ABA_APTO As String = "APTOS"
Private Const ABA_REAL As String = "JÁ REALIZOU"
Private Const ABA_CONF As String = "CONFERIR"
Private Const ABA_KLINGO As String = "KLINGO"
Private Const ABA_HIST As String = "HISTÓRICO DE MUDANÇAS" ' "Histórico" sozinho é nome reservado no Excel
Private Const NCOL As Long = 18
Private Const cNOME As Long = 1, cSIT As Long = 2, cMOVER As Long = 3, cCPF As Long = 4, cTEL As Long = 5, cPOLO As Long = 6
Private Const cPROG As Long = 7, cCONS As Long = 8, cRX As Long = 9, cRET As Long = 15, cOBS As Long = 16, cEVID As Long = 17, cVERIF As Long = 18
Private Const KCOL As Long = 17
Private Const kCPF As Long = 1, kNOME As Long = 2, kTEL As Long = 3, kPOLO As Long = 4, kPROG As Long = 5, kCONS As Long = 6
Private Const kEX0 As Long = 7, kJA As Long = 13, kRET As Long = 14, kEVID As Long = 15, kVERIF As Long = 16, kOBSANT As Long = 17

' ------------------------------------------------------------------ utilidades
Private Function Norm(ByVal s As Variant) As String
    Dim t As String, i As Long, a As String, b As String
    If IsError(s) Then Exit Function
    t = UCase$(Trim$(CStr(s)))
    a = "ÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇÑ"
    b = "AAAAAEEEEIIIIOOOOOUUUUCN"
    For i = 1 To Len(a)
        t = Replace(t, Mid$(a, i, 1), Mid$(b, i, 1))
    Next
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    Norm = t
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then Txt = Format$(v, "dd/mm/yyyy") Else Txt = Trim$(CStr(v))
End Function

Private Function SoDig(ByVal s As Variant) As String
    Dim i As Long, ch As String, r As String, t As String
    t = Txt(s)
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next
    If Len(r) > 0 And Len(r) < 11 Then r = String$(11 - Len(r), "0") & r
    SoDig = r
End Function

' texto que começa com = + - @ viraria fórmula no Excel: grava com apóstrofo
Private Function Seguro(ByVal v As Variant) As Variant
    Seguro = v
    If VarType(v) = vbString Then
        If Len(v) > 0 Then
            If InStr("=+-@", Left$(v, 1)) > 0 Then Seguro = "'" & v
        End If
    End If
End Function

Private Function NomeExame(ByVal j As Long) As String
    NomeExame = Choose(j + 1, "RX", "ECG", "LAB", "ECTT", "HOLTER", "ERGOMÉTRICO")
End Function

Private Function CfgNaoPedido() As Boolean
    On Error Resume Next
    CfgNaoPedido = (Norm(ThisWorkbook.Names("CfgNaoPedido").RefersToRange.Value) = "SIM")
End Function

Private Function Ok(ByVal x As Variant, ByVal cfg As Boolean) As Boolean
    Dim t As String
    t = Norm(x)
    Ok = (Left$(t, 3) = "SIM") Or (cfg And t = "NAO PEDIDO")
End Function

' "APTO", "NAO" ou "DEFINIR"; faltas = exames que faltam (mesma regra da coluna SITUACAO)
Private Function StatusLinha(l As Variant, ByVal cfg As Boolean, ByRef faltas As String) As String
    Dim p As String, j As Long, n As Long
    faltas = ""
    p = Norm(l(cPROG))
    If p = "" Or p = "A DEFINIR" Then
        StatusLinha = "DEFINIR": faltas = "PROGRAMA"
        Exit Function
    End If
    n = 2
    If p = "ADULTO" Then n = 5
    For j = 0 To n
        If Not Ok(l(cRX + j), cfg) Then faltas = faltas & IIf(faltas = "", "", ", ") & NomeExame(j)
    Next
    If faltas = "" Then StatusLinha = "APTO" Else StatusLinha = "NAO"
End Function

Private Function Tabela(ByVal aba As String) As ListObject
    Set Tabela = ThisWorkbook.Worksheets(aba).ListObjects(1)
End Function

' formulas das colunas calculadas (o PowerShell que cria a planilha usa as mesmas)
Public Function FormulaSituacao() As String
    Dim f As String
    f = "TEXTJOIN("", "",TRUE," & Item("RX", "RX", False) & "," & Item("ECG", "ECG", False) & "," & Item("LAB", "LAB", False) & "," & _
        Item("ECTT", "ECTT", True) & "," & Item("HOLTER", "HOLTER", True) & "," & Item("[ERGOMÉTRICO]", "ERGOMÉTRICO", True) & ")"
    FormulaSituacao = "=IF([@PACIENTE]="""","""",IF(OR([@PROGRAMA]="""",[@PROGRAMA]=""A DEFINIR""),""" & ChrW(&H26A0) & " DEFINIR PROGRAMA""," & _
        "IF(" & f & "="""",""" & ChrW(&H2705) & " APTO"",""" & ChrW(&H274C) & " FALTA: ""&" & f & ")))"
End Function

Private Function Item(ByVal col As String, ByVal nome As String, ByVal soAdulto As Boolean) As String
    Dim ok As String
    ok = "OR(LEFT([@" & col & "],3)=""SIM"",AND([@" & col & "]=""NÃO PEDIDO"",CfgNaoPedido=""SIM""))"
    Item = "IF(" & ok & ","""",""" & nome & """)"
    If soAdulto Then Item = "IF([@PROGRAMA]=""ADULTO""," & Item & ","""")"
End Function

Public Function FormulaBotao() As String
    FormulaBotao = "=IF(LEFT([@[SITUAÇÃO]],1)=""" & ChrW(&H2705) & """,""" & ChrW(&H279C) & " MOVER PARA APTOS"","""")"
End Function

Public Function FormulaRealizou() As String
    FormulaRealizou = "=IF([@PACIENTE]="""","""",""" & ChrW(&H2714) & " ""&IF([@RETORNO]="""",""JÁ REALIZOU"",[@RETORNO]))"
End Function

' ------------------------------------------------------------------ eventos (chamados pela EstaPasta_de_trabalho)
Public Sub AoSelecionar(ByVal Sh As Object, ByVal Target As Range)
    Dim nome As String
    On Error GoTo fim
    If Sh.Name <> ABA_NAO Then Exit Sub
    If Target.CountLarge <> 1 Then Exit Sub
    If Target.Column <> cMOVER Or Target.Row < 2 Then Exit Sub
    If Left$(Txt(Target.Value), 1) <> ChrW(&H279C) Then Exit Sub
    nome = Txt(Sh.Cells(Target.Row, cNOME).Value)
    Sh.Cells(Target.Row, cNOME).Select
    If MsgBox("Mover " & nome & " para APTOS?", vbYesNo + vbQuestion, "Controle Cardio") = vbYes Then MoverParaAptos Target.Row
fim:
End Sub

Public Sub AoAbrir()
    Dim arq As String, dt As Date, ult As Variant
    On Error Resume Next
    arq = ArquivoRobo()
    If arq = "" Then Exit Sub
    If Dir(arq) = "" Then Exit Sub
    dt = FileDateTime(arq)
    ult = ThisWorkbook.Names("UltimoRobo").RefersToRange.Value
    If IsDate(ult) Then
        If dt <= CDate(ult) Then Exit Sub
    End If
    If MsgBox("Há dados novos do robô do Klingo (" & Format$(dt, "dd/mm/yyyy hh:nn") & ")." & vbCrLf & "Atualizar a planilha agora?", _
        vbYesNo + vbQuestion, "Controle Cardio") = vbYes Then AtualizarDoKlingo
End Sub

' ------------------------------------------------------------------ botão MOVER PARA APTOS
Public Function MoverParaAptos(ByVal linha As Long, Optional ByVal silencioso As Boolean = False) As String
    Dim loN As ListObject, loA As ListObject, idx As Long, v As Variant, l() As Variant, j As Long, i As Long
    Dim faltas As String, pos As Long, nova As ListRow, alvo As String
    Set loN = Tabela(ABA_NAO): Set loA = Tabela(ABA_APTO)
    idx = linha - loN.HeaderRowRange.Row
    If idx < 1 Or idx > loN.ListRows.Count Then MoverParaAptos = "linha fora da tabela": Exit Function
    v = loN.ListRows(idx).Range.Value
    ReDim l(1 To NCOL)
    For j = 1 To NCOL: l(j) = v(1, j): Next
    If StatusLinha(l, CfgNaoPedido(), faltas) <> "APTO" Then
        MoverParaAptos = Txt(l(cNOME)) & ": ainda falta " & faltas & "."
        If Not silencioso Then MsgBox MoverParaAptos, vbExclamation, "Controle Cardio"
        Exit Function
    End If
    Application.EnableEvents = False
    On Error GoTo erro
    alvo = Norm(l(cNOME))
    pos = 0
    If loA.ListRows.Count > 0 Then
        For i = 1 To loA.ListRows.Count
            If Norm(loA.DataBodyRange.Cells(i, cNOME).Value) > alvo Then pos = i: Exit For
        Next
    End If
    If PrimeiraLinhaVazia(loA) Then
        Set nova = loA.ListRows(1)
    ElseIf pos > 0 Then
        Set nova = loA.ListRows.Add(pos)
    Else
        Set nova = loA.ListRows.Add
    End If
    nova.Range.Cells(1, cNOME).Value = Seguro(l(cNOME))
    For j = cCPF To NCOL: nova.Range.Cells(1, j).Value = Seguro(l(j)): Next
    loN.ListRows(idx).Delete
    Historico Array(Array(Now, l(cNOME), l(cCPF), ABA_NAO, ABA_APTO, "Polo (botão) - " & Application.UserName, "exames completos"))
    If pos = 0 Then OrdenarTabela loA
    Application.EnableEvents = True
    MoverParaAptos = Txt(l(cNOME)) & " foi para APTOS."
    If Not silencioso Then MsgBox MoverParaAptos, vbInformation, "Controle Cardio"
    Exit Function
erro:
    Application.EnableEvents = True
    MoverParaAptos = "Não consegui mover: " & Err.Description
    If Not silencioso Then MsgBox MoverParaAptos, vbCritical, "Controle Cardio"
End Function

Private Function PrimeiraLinhaVazia(lo As ListObject) As Boolean
    If lo.ListRows.Count <> 1 Then Exit Function
    PrimeiraLinhaVazia = (Txt(lo.DataBodyRange.Cells(1, cNOME).Value) = "" And Txt(lo.DataBodyRange.Cells(1, cCPF).Value) = "")
End Function

' ------------------------------------------------------------------ PAINEL
Public Sub AtualizarDoKlingo()
    Importar False
End Sub

Public Sub AtualizarDoKlingoSilencioso()
    Importar True
End Sub

Public Sub ReorganizarAgora()
    Dim vazio As Object
    Set vazio = CreateObject("Scripting.Dictionary")
    Preparar True
    On Error GoTo fim
    Reorganizar vazio, "Polo (Reorganizar) - " & Application.UserName
fim:
    Preparar False
    If Err.Number <> 0 Then MsgBox "Erro: " & Err.Description, vbCritical, "Controle Cardio" Else MsgBox "Pronto: cada paciente está na aba do seu status, em ordem alfabética.", vbInformation, "Controle Cardio"
End Sub

Private Function ArquivoRobo() As String
    On Error Resume Next
    ArquivoRobo = Txt(ThisWorkbook.Names("ArquivoRobo").RefersToRange.Value)
    If ArquivoRobo = "" Then ArquivoRobo = ThisWorkbook.Path & "\robo\klingo-robo.xlsx"
End Function

Private Sub Preparar(ByVal ligar As Boolean)
    Application.ScreenUpdating = Not ligar
    Application.EnableEvents = Not ligar
    If ligar Then Application.Calculation = xlCalculationManual Else Application.Calculation = xlCalculationAutomatic
End Sub

Private Sub Importar(ByVal silencioso As Boolean)
    Dim arq As String, wbR As Workbook, k As Variant, cf As Variant, kl As Object, i As Long, j As Long, l() As Variant, cpf As String
    Dim dt As Date, msg As String
    arq = ArquivoRobo()
    If Dir(arq) = "" Then
        If Not silencioso Then MsgBox "Não achei o arquivo do robô:" & vbCrLf & arq & vbCrLf & vbCrLf & "Rode: node cardio-retorno.mjs atualizar", vbExclamation, "Controle Cardio"
        Exit Sub
    End If
    dt = FileDateTime(arq)
    Preparar True
    On Error GoTo erro
    Set wbR = Workbooks.Open(arq, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    k = wbR.Worksheets(ABA_KLINGO).UsedRange.Value
    cf = wbR.Worksheets(ABA_CONF).UsedRange.Value
    wbR.Close SaveChanges:=False
    Set wbR = Nothing
    ' abas KLINGO e CONFERIR (cópia do robô)
    CopiarAba ThisWorkbook.Worksheets(ABA_KLINGO), k
    CopiarAba ThisWorkbook.Worksheets(ABA_CONF), cf
    Set kl = CreateObject("Scripting.Dictionary")
    If IsArray(k) Then
        For i = 2 To UBound(k, 1)
            cpf = SoDig(k(i, kCPF))
            If cpf <> "" Then
                ReDim l(1 To KCOL)
                For j = 1 To KCOL: l(j) = Txt(k(i, j)): Next
                kl(cpf) = l
            End If
        Next
    End If
    msg = Reorganizar(kl, "Robô do Klingo")
    ThisWorkbook.Names("UltimoRobo").RefersToRange.Value = dt
    Preparar False
    If Not silencioso Then MsgBox "Atualizado com o robô do Klingo de " & Format$(dt, "dd/mm/yyyy hh:nn") & "." & vbCrLf & msg, vbInformation, "Controle Cardio"
    Exit Sub
erro:
    If Not wbR Is Nothing Then wbR.Close SaveChanges:=False
    Preparar False
    If Not silencioso Then MsgBox "Erro ao importar: " & Err.Description, vbCritical, "Controle Cardio" Else Err.Raise Err.Number, , Err.Description
End Sub

Private Sub CopiarAba(ws As Worksheet, ByVal dados As Variant) ' ByVal: não altera o array original
    Dim n As Long, m As Long, i As Long, j As Long
    If ws.UsedRange.Rows.Count > 1 Then ws.Range(ws.Rows(2), ws.Rows(ws.UsedRange.Row + ws.UsedRange.Rows.Count)).ClearContents
    If Not IsArray(dados) Then Exit Sub
    n = UBound(dados, 1): m = UBound(dados, 2)
    If n < 2 Then Exit Sub
    For i = 1 To n
        For j = 1 To m: dados(i, j) = Seguro(dados(i, j)): Next
    Next
    ws.Range("A1").Resize(n, m).Value = dados
End Sub

' ------------------------------------------------------------------ reorganizar (robô / painel)
Private Function Reorganizar(kl As Object, ByVal quem As String) As String
    Dim abas As Variant, t As Long, lo(0 To 2) As ListObject, dLinha As Object, dAba As Object, dAntes As Object, dRobo As Object, dJa As Object
    Dim sem(0 To 2) As Collection, hist As Collection, l As Variant, k As Variant, cpf As Variant, novo As Boolean, j As Long
    Dim rv As String, cur As String, destino As Long, st As String, faltas As String, cfg As Boolean, novos As Long, nomesNovos As String
    Dim fim(0 To 2) As Collection, x As Variant
    abas = Array(ABA_NAO, ABA_APTO, ABA_REAL)
    cfg = CfgNaoPedido()
    Set dLinha = CreateObject("Scripting.Dictionary"): Set dAba = CreateObject("Scripting.Dictionary"): Set dAntes = CreateObject("Scripting.Dictionary")
    Set dRobo = CreateObject("Scripting.Dictionary"): Set dJa = CreateObject("Scripting.Dictionary")
    Set hist = New Collection
    For t = 0 To 2
        Set lo(t) = Tabela(CStr(abas(t)))
        Set sem(t) = New Collection
        For Each l In LerTabela(lo(t))
            cpf = SoDig(l(cCPF))
            If cpf = "" Then
                sem(t).Add l
            ElseIf dLinha.Exists(cpf) Then
                hist.Add Array(Now, l(cNOME), l(cCPF), abas(t), "(removida)", quem, "linha repetida do mesmo CPF")
            Else
                dLinha(cpf) = l: dAba(cpf) = t: dAntes(cpf) = t
            End If
        Next
    Next
    ' 1) dados do robô
    For Each cpf In kl.Keys
        k = kl(cpf)
        If dLinha.Exists(cpf) Then
            l = dLinha(cpf): novo = False
        Else
            ReDim l(1 To NCOL)
            l(cNOME) = k(kNOME): l(cCPF) = k(kCPF)
            If k(kOBSANT) <> "" Then l(cOBS) = "Planilha anterior: " & k(kOBSANT)
            dAntes(cpf) = -1: novo = True: novos = novos + 1
            If novos <= 30 Then nomesNovos = nomesNovos & IIf(nomesNovos = "", "", ", ") & k(kNOME)
        End If
        If Txt(l(cTEL)) = "" Then l(cTEL) = k(kTEL)
        If k(kPOLO) <> "" Then l(cPOLO) = k(kPOLO)
        If k(kPROG) <> "" And k(kPROG) <> "A DEFINIR" Then
            If Not novo And Txt(l(cPROG)) <> "" And Txt(l(cPROG)) <> k(kPROG) Then hist.Add Array(Now, l(cNOME), l(cCPF), "PROGRAMA: " & Txt(l(cPROG)), "PROGRAMA: " & k(kPROG), quem, "pelos exames pedidos no Klingo")
            l(cPROG) = k(kPROG)
        ElseIf Txt(l(cPROG)) = "" Then
            l(cPROG) = "A DEFINIR"
        End If
        If k(kCONS) <> "" Then l(cCONS) = k(kCONS)
        For j = 0 To 5
            rv = k(kEX0 + j): cur = Txt(l(cRX + j))
            If rv = "?" Then
                If cur = "" Then l(cRX + j) = "?"
            ElseIf rv = "" Then
                ' robô sem informação: fica a do polo
            ElseIf rv = "NÃO PEDIDO" And UCase$(Left$(cur, 3)) = "SIM" Then
                ' o médico não pediu e o polo marcou SIM: fica a do polo
            ElseIf j >= 4 And rv <> "SIM" And cur <> "" And cur <> "?" Then
                ' HOLTER/ERGOMÉTRICO: a marcação do polo fica
            ElseIf cur <> rv Then
                If Not novo And cur <> "" Then hist.Add Array(Now, l(cNOME), l(cCPF), NomeExame(j) & ": " & cur, NomeExame(j) & ": " & rv, quem, "conforme o Klingo")
                l(cRX + j) = rv
            End If
        Next
        l(cRET) = k(kRET): l(cEVID) = k(kEVID): l(cVERIF) = k(kVERIF)
        dLinha(cpf) = l: dRobo(cpf) = True: dJa(cpf) = (k(kJA) = "SIM")
    Next
    ' 2) aba de cada paciente
    For Each cpf In dLinha.Keys
        l = dLinha(cpf)
        If dRobo.Exists(cpf) Then
            If dJa(cpf) Then destino = 2 Else destino = -1
        ElseIf dAba(cpf) = 2 Then
            destino = 2
        Else
            destino = -1
        End If
        If destino = -1 Then
            st = StatusLinha(l, cfg, faltas)
            If st = "APTO" Then destino = 1 Else destino = 0
        End If
        If dAntes(cpf) >= 0 And destino <> dAntes(cpf) Then
            st = StatusLinha(l, cfg, faltas)
            hist.Add Array(Now, l(cNOME), l(cCPF), abas(dAntes(cpf)), abas(destino), quem, IIf(destino = 2, Txt(l(cRET)), IIf(st = "APTO", "exames completos", "falta " & faltas)))
        End If
        dAba(cpf) = destino
    Next
    If novos > 0 Then hist.Add Array(Now, IIf(novos = 1, nomesNovos, novos & " pacientes"), "", "", "entraram na planilha", quem, IIf(novos <= 30, nomesNovos, "carga do robô do Klingo"))
    ' 3) regrava as tabelas (ordenadas)
    For t = 0 To 2
        Set fim(t) = New Collection
        For Each x In sem(t): fim(t).Add x: Next
    Next
    For Each cpf In dLinha.Keys
        fim(dAba(cpf)).Add dLinha(cpf)
    Next
    For t = 0 To 2
        GravarTabela lo(t), fim(t)
    Next
    Historico hist
    On Error Resume Next ' o PAINEL guarda a última reorganização na célula de nome UltimaReorg
    ThisWorkbook.Names("UltimaReorg").RefersToRange.Value = Format$(Now, "dd/mm/yyyy hh:nn") & " - " & quem & " (" & kl.Count & " pacientes do robô; " & hist.Count & " registros no histórico)"
    On Error GoTo 0
    Reorganizar = "NÃO APTOS " & fim(0).Count & " | APTOS " & fim(1).Count & " | JÁ REALIZOU " & fim(2).Count & " | histórico +" & hist.Count
End Function

Private Function LerTabela(lo As ListObject) As Collection
    Dim col As New Collection, dados As Variant, i As Long, j As Long, l() As Variant
    Set LerTabela = col
    If lo.ListRows.Count = 0 Then Exit Function
    dados = lo.DataBodyRange.Value
    For i = 1 To UBound(dados, 1)
        ReDim l(1 To NCOL)
        For j = 1 To NCOL
            If j = cSIT Or j = cMOVER Then l(j) = "" Else l(j) = Txt(dados(i, j))
        Next
        If l(cNOME) <> "" Or SoDig(l(cCPF)) <> "" Then col.Add l
    Next
End Function

' Regrava a tabela inteira. Não apaga linhas da planilha (isso encolheria as listas suspensas e as cores):
' limpa o conteúdo e redimensiona a tabela.
Private Sub GravarTabela(lo As ListObject, linhas As Collection)
    Dim n As Long, alvo As Long, atual As Long, i As Long, j As Long, a() As Variant, b() As Variant, l As Variant
    n = linhas.Count
    alvo = n: If alvo < 1 Then alvo = 1
    atual = lo.ListRows.Count
    If atual > alvo Then lo.DataBodyRange.Rows(alvo + 1).Resize(atual - alvo).ClearContents
    lo.Resize lo.HeaderRowRange.Resize(alvo + 1)
    lo.DataBodyRange.Columns(cNOME).ClearContents
    lo.DataBodyRange.Columns(cCPF).Resize(, NCOL - cCPF + 1).ClearContents
    If n > 0 Then
        ReDim a(1 To n, 1 To 1): ReDim b(1 To n, 1 To NCOL - cCPF + 1)
        i = 0
        For Each l In linhas
            i = i + 1
            a(i, 1) = Seguro(l(cNOME))
            For j = cCPF To NCOL: b(i, j - cCPF + 1) = Seguro(l(j)): Next
        Next
        lo.DataBodyRange.Columns(cNOME).Value = a
        lo.DataBodyRange.Columns(cCPF).Resize(, NCOL - cCPF + 1).Value = b
    End If
    ' colunas calculadas (refaz para garantir em todas as linhas)
    If lo.Parent.Name = ABA_REAL Then
        lo.ListColumns(cSIT).DataBodyRange.Formula2 = FormulaRealizou()
    Else
        lo.ListColumns(cSIT).DataBodyRange.Formula2 = FormulaSituacao()
    End If
    If lo.Parent.Name = ABA_NAO Then lo.ListColumns(cMOVER).DataBodyRange.Formula2 = FormulaBotao()
    OrdenarTabela lo
End Sub

Private Sub OrdenarTabela(lo As ListObject)
    If lo.ListRows.Count < 2 Then Exit Sub
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add Key:=lo.ListColumns(cNOME).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .Header = xlYes
        .MatchCase = False
        .Apply
    End With
End Sub

Private Sub Historico(itens As Variant)
    Dim ws As Worksheet, r As Long, it As Variant, j As Long
    Set ws = ThisWorkbook.Worksheets(ABA_HIST)
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    For Each it In itens
        For j = 0 To 6
            ws.Cells(r, j + 1).Value = it(j)
        Next
        ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
        r = r + 1
    Next
End Sub
