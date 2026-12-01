' Código da EstaPasta_de_trabalho (ThisWorkbook) — só repassa os eventos para o módulo ControleCardio.
Private Sub Workbook_Open()
    ControleCardio.AoAbrir
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    ControleCardio.AoSelecionar Sh, Target
End Sub
