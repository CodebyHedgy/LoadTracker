Attribute VB_Name = "Module1"
Option Explicit

' ---------------------------------------------------------------
' Formats the TMS export on the active sheet:
'   1. Keeps only loads with ScheduledPickup from PICKUP_START
'      through PICKUP_END (12/15/26 00:00 to 12/16/26 08:00)
'   2. Keeps only Mode = LTL or Truckload
'   3. Deletes unneeded columns
'   4. Reorders columns and inserts "Current location"
'   5. Sorts LTL first, then Truckload, by LoadNumber
'   6. Fills LTL rows light green with Cambria font
'   7. Adds all borders and autofits columns
' ---------------------------------------------------------------

Public Sub FormatTMSExport()

    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim r As Long, i As Long, c As Long
    Dim colPickup As Long, colMode As Long
    Dim pickupStart As Date, pickupEnd As Date
    Dim modeVal As String
    Dim delCols As Variant, newOrder As Variant
    Dim tbl As Range

    ' Pickup window. To run it for "today" each day instead, use:
    '   pickupStart = Date
    '   pickupEnd = Date + 1 + TimeSerial(8, 0, 0)
    pickupStart = DateSerial(2026, 12, 15)
    pickupEnd = DateSerial(2026, 12, 16) + TimeSerial(8, 0, 0)

    Set ws = ActiveSheet

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    colPickup = FindCol(ws, "ScheduledPickup")
    colMode = FindCol(ws, "Mode")
    If colPickup = 0 Or colMode = 0 Then
        MsgBox "Could not find the ScheduledPickup or Mode column in row 1.", vbExclamation
        GoTo CleanUp
    End If

    ' --- 1 & 2: Remove rows outside the pickup window or wrong mode ---
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = lastRow To 2 Step -1
        modeVal = UCase$(Trim$(CStr(ws.Cells(r, colMode).Value)))
        If modeVal <> "LTL" And modeVal <> "TRUCKLOAD" Then
            ws.Rows(r).Delete
        ElseIf Not IsDate(ws.Cells(r, colPickup).Value) Then
            ws.Rows(r).Delete
        ElseIf CDate(ws.Cells(r, colPickup).Value) < pickupStart _
            Or CDate(ws.Cells(r, colPickup).Value) > pickupEnd Then
            ws.Rows(r).Delete
        End If
    Next r

    ' --- 3: Delete columns (names not found are skipped) ---
    delCols = Array("CustomerName", "CarrierID", "OriginCity2", "OriginState3", _
                    "DestCity4", "DestState5", "ActualDelivery", "WeightLbs", "Rate")
    For i = LBound(delCols) To UBound(delCols)
        c = FindCol(ws, CStr(delCols(i)))
        If c > 0 Then ws.Columns(c).Delete
    Next i

    ' --- 4: Reorder columns and insert Current location ---
    newOrder = Array("LoadNumber", "Current location", "OriginCity", "OriginState", _
                     "DestCity", "DestState", "CarrierName", "Mode", _
                     "ScheduledPickup", "ScheduledDelivery", "Status")
    For i = LBound(newOrder) To UBound(newOrder)
        c = FindCol(ws, CStr(newOrder(i)))
        If c = 0 Then
            ' Column does not exist yet (Current location): insert it
            ws.Columns(i + 1).Insert Shift:=xlToRight
            ws.Cells(1, i + 1).Value = newOrder(i)
            ws.Cells(1, i + 1).Font.Name = ws.Cells(1, 1).Font.Name
            ws.Cells(1, i + 1).Font.Size = ws.Cells(1, 1).Font.Size
        ElseIf c <> i + 1 Then
            ws.Columns(c).Cut
            ws.Columns(i + 1).Insert Shift:=xlToRight
        End If
    Next i
    Application.CutCopyMode = False

    ' --- Define the table range ---
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Set tbl = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))

    If lastRow < 2 Then
        MsgBox "No loads matched the criteria.", vbInformation
        GoTo CleanUp
    End If

    ' --- 5: Sort LTL first, then Truckload, then by LoadNumber ---
    colMode = FindCol(ws, "Mode")
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range(ws.Cells(2, colMode), ws.Cells(lastRow, colMode)), _
                        Order:=xlAscending
        .SortFields.Add Key:=ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 1)), _
                        Order:=xlAscending
        .SetRange tbl
        .Header = xlYes
        .Apply
    End With

    ' --- 6: LTL rows -> light green fill, Cambria font ---
    For r = 2 To lastRow
        If UCase$(Trim$(CStr(ws.Cells(r, colMode).Value))) = "LTL" Then
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
                .Interior.Color = RGB(216, 228, 188)
                .Font.Name = "Cambria"
            End With
        End If
    Next r

    ' --- 7: All borders, autofit ---
    With tbl.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(0, 0, 0)
    End With
    tbl.Columns.AutoFit
    c = FindCol(ws, "Current location")
    If c > 0 Then ws.Columns(c).ColumnWidth = 20

CleanUp:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

' Returns the column number of a header in row 1 (0 if not found).
Private Function FindCol(ws As Worksheet, headerName As String) As Long
    Dim f As Range
    Set f = ws.Rows(1).Find(What:=headerName, LookIn:=xlValues, _
                            LookAt:=xlWhole, MatchCase:=False)
    If f Is Nothing Then FindCol = 0 Else FindCol = f.Column
End Function

