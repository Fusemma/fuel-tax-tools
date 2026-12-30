' Version 2
' For the Mississippi return. The site doesn't take every city we deliver to,
' so this changes each city on the list below to the closest city it does take.
'
' It looks only in the Ship To City column, and only at a cell that is the
' whole city name, so a city name inside a customer or street name is left alone.
' Works on whatever sheet is active, and clears a filter left on it. Tells you what it changed at the end.

Option Explicit

' The column it looks in, by its name in the header row.
Private Const CITY_HEADER As String = "Ship To City"

Private swaps As Object
Private counts As Object

' ======== PUT YOUR CITIES HERE ========
' Type each city on its own line between "Private Sub TheList()" and "End Sub", like this:
'     Swap "CITY ON THE REPORT", "CITY THE SITE TAKES"
' No ' in front of your lines, or Excel skips them.
' To take a city out, delete its line. Capitals and extra spaces don't matter.
Private Sub TheList()

End Sub

Public Sub ReplaceMSCities()
    Dim ws As Worksheet, c As Range, k As Variant
    Dim hdrRow As Long, col As Long, lastRow As Long
    Dim key As String, total As Long, msg As String

    Set swaps = CreateObject("Scripting.Dictionary")
    swaps.CompareMode = vbTextCompare
    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare
    TheList

    If swaps.Count = 0 Then
        MsgBox "The list is empty, so nothing changed." & vbLf & _
               "Add your cities in TheList, near the top of the macro.", vbExclamation, "Replace MS cities"
        Exit Sub
    End If

    Set ws = ActiveSheet
    If Not FindHeader(ws, hdrRow, col) Then
        MsgBox "Couldn't find a " & CITY_HEADER & " column on this sheet, so nothing changed.", _
               vbExclamation, "Replace MS cities"
        Exit Sub
    End If

    If ws.FilterMode Then ws.ShowAllData
    lastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If lastRow > hdrRow Then
        Application.ScreenUpdating = False
        For Each c In ws.Range(ws.Cells(hdrRow + 1, col), ws.Cells(lastRow, col)).Cells
            If Not IsError(c.Value) Then
                key = Application.Trim(CStr(c.Value))        ' two spaces inside a name count as one
                If swaps.Exists(key) Then
                    c.Value = swaps(key)
                    counts(key) = counts(key) + 1
                    total = total + 1
                End If
            End If
        Next c
        Application.ScreenUpdating = True
    End If

    If total = 0 Then
        MsgBox "None of the cities on the list are on this sheet. Nothing changed.", vbInformation, "Replace MS cities"
        Exit Sub
    End If

    msg = "Changed " & total & IIf(total = 1, " row:", " rows:") & vbLf
    For Each k In swaps.Keys
        If counts.Exists(k) Then msg = msg & vbLf & k & " to " & swaps(k) & ": " & counts(k)
    Next k
    MsgBox msg, vbInformation, "Replace MS cities"
End Sub

' Adds one city to the list.
Private Sub Swap(ByVal fromCity As String, ByVal toCity As String)
    swaps(Application.Trim(fromCity)) = Trim$(toCity)
End Sub

' Finds the city column in the top 20 rows.
Private Function FindHeader(ByVal ws As Worksheet, ByRef hdrRow As Long, ByRef col As Long) As Boolean
    Dim r As Long, cc As Long, lastCol As Long, v As Variant
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    For r = 1 To 20
        For cc = 1 To lastCol
            v = ws.Cells(r, cc).Value
            If Not IsError(v) Then
                If StrComp(Trim$(CStr(v)), CITY_HEADER, vbTextCompare) = 0 Then
                    hdrRow = r
                    col = cc
                    FindHeader = True
                    Exit Function
                End If
            End If
        Next cc
    Next r
End Function
