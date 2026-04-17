Sub SetAllRowsHeight()

    Dim ws As Worksheet
    Dim lastRow As Long

    Set ws = ActiveWorkbook.Sheets("DT")

    ' Detectar última fila real por columna confiable
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' 1. Insertar fila temporal debajo de la última
    ws.Rows(lastRow + 1).Insert

    ' 2. Aplicar altura a TODAS las filas (incluida la problemática)
    ws.Rows("1:" & lastRow + 1).RowHeight = 15

    ' 3. Eliminar la fila temporal
    ws.Rows(lastRow + 1).Delete

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

End Sub



