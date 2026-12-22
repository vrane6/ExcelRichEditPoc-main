Attribute VB_Name = "CapitalRatios"
Option Explicit

Public Sub CreateCapitalRatiosSheet()
    Dim ws As Worksheet
    Dim data As Variant
    Dim rowIndex As Long
    Dim columnIndex As Long

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = NextSheetName("Capital Ratios")

    ws.Range("A1:A2").Merge
    ws.Range("A1").Value = "Capital Ratios (%)"
    ws.Range("B1").Value = "Actual"
    ws.Range("B2").Value = "Q4'25"
    ws.Range("C1:D1").Merge
    ws.Range("C1").Value = "Internal Base"
    ws.Range("E1:F1").Merge
    ws.Range("E1").Value = "Internal Stress"

    ws.Range("C2").Value = "Q1'28"
    ws.Range("D2").Value = "Min through" & vbLf & "Q1'28"
    ws.Range("E2").Value = "Q1'28"
    ws.Range("F2").Value = "Min through" & vbLf & "Q1'28"

    data = Array( _
        Array("CET1", 0.1766, 0.1434, 0.142, 0.1313, 0.1312), _
        Array("T1C", 0.1766, 0.1466, 0.1422, 0.1313, 0.1312), _
        Array("TC", 0.1766, 0.1466, 0.1422, 0.1313, 0.1312), _
        Array("T1L", 0.0795, 0.0735, 0.0731, 0.0666, 0.0608))

    For rowIndex = LBound(data) To UBound(data)
        For columnIndex = LBound(data(rowIndex)) To UBound(data(rowIndex))
            ws.Cells(rowIndex + 3, columnIndex + 1).Value = data(rowIndex)(columnIndex)
        Next columnIndex
    Next rowIndex

    With ws.Range("A1:F2")
        .Font.Name = "Arial"
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    ws.Range("A1:B2").Interior.Color = RGB(89, 89, 89)
    ws.Range("C1:D2").Interior.Color = RGB(0, 128, 64)
    ws.Range("E1:F2").Interior.Color = RGB(176, 0, 0)

    With ws.Range("A1:F2").Borders
        .LineStyle = xlContinuous
        .Color = RGB(255, 255, 255)
        .Weight = xlThin
    End With

    With ws.Range("A3:F6")
        .Font.Name = "Arial"
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(242, 242, 242)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
        .Borders.Weight = xlThin
    End With

    ws.Range("A3:A6").Font.Bold = True
    ws.Range("B3:F6").NumberFormat = "0.00%"
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 17
    ws.Columns("D").ColumnWidth = 19
    ws.Columns("E").ColumnWidth = 17
    ws.Columns("F").ColumnWidth = 19
    ws.Rows(1).RowHeight = 34
    ws.Rows(2).RowHeight = 70
    ws.Rows("3:6").RowHeight = 48
    ws.Range("A1").Select
End Sub

Private Function NextSheetName(ByVal baseName As String) As String
    Dim candidate As String
    Dim suffix As Long
    Dim sheet As Worksheet
    Dim nameIsUsed As Boolean

    candidate = baseName
    Do
        nameIsUsed = False
        For Each sheet In ThisWorkbook.Worksheets
            If StrComp(sheet.Name, candidate, vbTextCompare) = 0 Then
                nameIsUsed = True
                Exit For
            End If
        Next sheet

        If nameIsUsed Then
            suffix = suffix + 1
            candidate = Left$(baseName, 31 - Len(CStr(suffix)) - 3) & " (" & suffix & ")"
        End If
    Loop While nameIsUsed

    NextSheetName = candidate
End Function
