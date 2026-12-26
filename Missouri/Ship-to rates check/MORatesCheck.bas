' Version 2
Option Compare Binary
Option Explicit

' MO Rates Check
'
' Each quarter the Missouri DOR posts a boundary file (every address range in
' the state and the code of the place it's in) and a total rate file (each
' code's rates). This database keeps the last two quarters, shows where the
' use tax rate changed between them, and checks every ship-to's rate against
' the state's.
'
' SetUp, run once, builds the tables, the forms and the report. After that,
' everything runs from the MO Rates Check form.
'
' The state's files are big, so each quarter goes in a file of its own in a
' folder on this PC (Settings, DataFolder), not in this database. A new
' quarter is a new file and the oldest one is deleted, so this database
' stays small.

Public gQuiet As Boolean       ' True: no message boxes
Public gLastMessage As String  ' the last message, shown or not

Private Const APP_NAME As String = "MO Rates Check"
Private Const FORM_MAIN As String = "MO Rates Check"
Private Const FORM_SHIPTOS As String = "Ship-tos to fix"
Private Const FORM_MAP As String = "Look up on the map"
Private Const RPT_CHANGES As String = "Use tax changes"
Private Const DATA_DEFAULT As String = "%LOCALAPPDATA%\MO Rates Check"
Private Const STOPPED As Long = vbObjectError + 1  ' an error whose text is already the message to show

Private Const BLUE As Long = 10503680    ' RGB(0, 70, 160)
Private Const RED As Long = 192          ' RGB(192, 0, 0)
Private Const GREEN As Long = 30720      ' RGB(0, 120, 0)
Private Const BAND As Long = 15787222    ' RGB(214, 228, 240)

Private mWords As Object       ' word -> standard spelling (AVENUE -> AVE)
Private mSuffix As Object      ' street suffixes (ST, AVE, RD ...)
Private mUnit As Object        ' words that start a unit (STE, APT, LOT ...)
Private mDir As Object         ' N S E W NE NW SE SW
Private mCityWords As Object   ' the same for cities (SAINT -> ST) and counties
Private mCountyWords As Object
Private mCountyName As Object  ' 189 -> St. Louis County
Private mCountyCode As Object  ' STLOUIS -> 189

' A quarter's Boundary table on one of its indexes, with its fields at hand
' (looking a field up by name on every row is slow).
Private Type Cursor
    rs As DAO.Recordset
    k1 As DAO.Field
    k2 As DAO.Field
    f(0 To 13) As DAO.Field
End Type

' One row of it: a run of house numbers on one side of a street.
Private Type Row
    lettered As Boolean  ' numbers like 1616B, kept as written in loTxt and hiTxt
    lo As Long
    hi As Long
    loTxt As String
    hiTxt As String
    side As String       ' O odd, E even, B both
    pre As String        ' the street, standardized: direction before, name,
    nm As String         ' suffix, direction after, and all of it
    suf As String
    post As String
    full As String
    street As String     ' the street and city as the state writes them
    city As String
    zip As String
    code As String
End Type

' House numbers that moved from one code to another.
Private Type Span
    side As String
    lo As String
    hi As String
    oldCodes As String
    newCodes As String
End Type

' An address line taken apart.
Private Type Address
    num As String        ' the house number as written, "" if there's none
    n As Double
    street As String
End Type

' Where an address came out.
Private Type Place
    how As String        ' EXACT, CLOSE, STREET, MIXED or NONE
    code As String
    near As String       ' the county's code for that house, when the state doesn't list it under that city
    note As String
    where As String      ' found under the mail city or in the county
    used As String       ' the address line used
End Type

' One quarter's file, open for checking ship-tos.
Private Type Quarter
    db As DAO.Database
    byCity As Cursor
    byCounty As Cursor
    useRate As Object
    salesRate As Object
End Type

'=============================================================== setup

Public Sub SetUp()
    Dim db As DAO.Database
    On Error GoTo Fail
    Set db = CurrentDb
    Application.SetOption "Track Name AutoCorrect Info", False
    Application.SetOption "Perform Name AutoCorrect", False
    Application.SetOption "Auto Compact", False
    MakeTable db, "Settings", "SettingName TEXT(50) CONSTRAINT PrimaryKey PRIMARY KEY, SettingValue TEXT(255)"
    If GetOpt("DataFolder") = "" Then PutValue db, "Setting", "DataFolder", DATA_DEFAULT
    MakeTable db, "ShipTos", "AcctNo TEXT(40), ShipToNo TEXT(40), CustomerName TEXT(120), ShipToName TEXT(120), " & _
        "Address1 TEXT(150), Address2 TEXT(150), City TEXT(60), State TEXT(20), County TEXT(60), Tax DOUBLE, " & _
        "TaxExemption TEXT(60), ProductTypes TEXT(60), CustomerStatus TEXT(20), ShipToStatus TEXT(20), " & _
        "FirstSeen DATETIME, LastSeen DATETIME, PinnedCode TEXT(13), PinnedOn DATETIME, Result TEXT(10), " & _
        "Why TEXT(255), CodeNow TEXT(13), HowNow TEXT(10), WhereNow TEXT(10), LineNow TEXT(10), UseNow DOUBLE, " & _
        "CodeLast TEXT(13), UseLast DOUBLE, Exempt TEXT(3), CheckedOn DATETIME, " & _
        "CONSTRAINT PrimaryKey PRIMARY KEY (AcctNo, ShipToNo)"
    MakeTable db, "Checks", "Quarter TEXT(8), CheckedOn DATETIME, AcctNo TEXT(40), ShipToNo TEXT(40), " & _
        "Code TEXT(13), How TEXT(10), UseRate DOUBLE, Tax DOUBLE, Result TEXT(10), Why TEXT(255)"
    MakeQuery "qShipTos", "SELECT IIf(Result='Fix',1,2) AS Part, IIf(Exempt='Yes',1,0) AS IsExempt, County, City, " & _
        "ShipToName, AcctNo, ShipToNo, IIf(LineNow='Address 1',Address1,IIf(LineNow='Address 2' Or LineNow='both'," & _
        "Address2,Trim(Nz(Address2,'') & '  ' & Nz(Address1,'')))) AS Addr, Tax, UseNow, CodeNow, Why, HowNow " & _
        "FROM ShipTos WHERE Result='Fix' OR Result='Map'"
    PointChanges
    MakeChangesReport
    MakeShipTosForm
    MakeMapForm
    MakeMainForm
    On Error Resume Next
    db.Properties.Append db.CreateProperty("StartUpForm", dbText, FORM_MAIN)
    db.Properties("StartUpForm") = FORM_MAIN
    On Error GoTo Fail
    CheckShipTos                  ' run again later, on a list from before: this version's answers
    TidyUp
    Say "Set up is done. Next: click Load new quarter on the MO Rates Check form.", vbInformation
    If Not gQuiet Then DoCmd.OpenForm FORM_MAIN
    Exit Sub
Fail:
    SayStopped "Set up stopped", Err.Number, Err.Description
End Sub

' Makes a table, unless it's already there.
Private Sub MakeTable(db As DAO.Database, ByVal nm As String, ByVal fields As String)
    Dim fld As DAO.Field, n As Long
    On Error Resume Next
    n = db.TableDefs(nm).Fields.Count
    On Error GoTo 0
    If n > 0 Then Exit Sub
    db.Execute "CREATE TABLE [" & nm & "] (" & fields & ")", dbFailOnError
    db.TableDefs.Refresh
    For Each fld In db.TableDefs(nm).Fields
        If fld.Type = dbText Or fld.Type = dbMemo Then fld.AllowZeroLength = True
    Next
End Sub

Private Sub MakeQuery(ByVal nm As String, ByVal sql As String)
    On Error Resume Next
    CurrentDb.QueryDefs.Delete nm
    On Error GoTo 0
    CurrentDb.CreateQueryDef nm, sql
End Sub

' Points the Use tax changes report at this quarter's file.
Private Sub PointChanges()
    Dim src As String
    src = "[;DATABASE=" & QuarterFile(NowQuarter()) & "]."
    DoCmd.Close acReport, RPT_CHANGES, acSaveNo
    MakeQuery "qChanges", "SELECT CountyName, 1 AS Part, '' AS City, '' AS Zip, 'All of ' & JCode AS Place, " & _
        "IIf(Nz(Cities,'')='','(in the file by zip+4 only)',Cities) AS Area, '' AS Houses, 0 AS LoNum, " & _
        "OldUse, NewUse, OldRate, NewRate, '' AS Codes FROM " & src & "RateChanges " & _
        "WHERE Nz(AddrRows,0)+Nz(ZipRows,0)>0 " & _
        "UNION ALL SELECT CountyName, 2, City, Zip, Street, City & ' ' & Zip, Houses, LoNum, OldUse, NewUse, " & _
        "OldRate, NewRate, OldCodes & ' to ' & NewCodes FROM " & src & "MoveGroups"
End Sub

' Saves a form or report under its own name, over the one from an earlier SetUp.
Private Sub SaveAs(ByVal kind As AcObjectType, ByVal nm As String, ByVal finalName As String)
    DoCmd.Close kind, nm, acSaveYes
    On Error Resume Next
    DoCmd.Close kind, finalName, acSaveNo
    DoCmd.DeleteObject kind, finalName
    On Error GoTo 0
    DoCmd.Rename finalName, kind, nm
End Sub

' Adds a control to the form or report nm. text is its caption, or for a text
' box the field or expression it shows.
Private Function Draw(ByVal nm As String, ByVal kind As Long, ByVal sect As Long, ByVal text As String, _
        ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal size As Long, _
        Optional ByVal bold As Boolean, Optional ByVal color As Long, Optional ByVal align As Long) As Control
    Dim c As Control
    If nm Like "Report#*" Then
        Set c = CreateReportControl(nm, kind, sect, , , x, y, w, h)
    Else
        Set c = CreateControl(nm, kind, sect, , , x, y, w, h)
    End If
    If kind = acTextBox Then c.ControlSource = text Else c.Caption = text
    c.FontSize = size
    c.FontBold = bold
    If kind <> acCommandButton Then
        c.FontName = "Arial"
        c.ForeColor = color
        c.BorderStyle = 0
        c.BackStyle = 0
        If align > 0 Then c.TextAlign = align
    End If
    Set Draw = c
End Function

' A text box that only shows something: no cursor, no tab stop.
Private Sub ShowOnly(c As Control)
    c.Locked = True
    c.TabStop = False
    c.Enabled = False
End Sub

'---------------------------------------------------------------- the forms

' The main form: what's loaded, the ship-to counts in big numbers, what to
' click next, the buttons, and the how-to at the right.
Private Sub MakeMainForm()
    Dim frm As Form, nm As String, c As Control, i As Long
    Set frm = CreateForm()
    nm = frm.Name
    frm.Caption = APP_NAME
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.DividingLines = False
    frm.ScrollBars = 3            ' only show when the window is too small
    frm.AutoCenter = True
    frm.Width = 20100
    frm.Section(acDetail).Height = 10700
    frm.Section(acDetail).BackColor = vbWhite

    Draw nm, acLabel, acDetail, APP_NAME, 360, 200, 12960, 800, 30, True
    ShowOnly Draw(nm, acTextBox, acDetail, "=LoadedLine()", 360, 1060, 13080, 400, 15)
    ShowOnly Draw(nm, acTextBox, acDetail, "=ChangesLine()", 360, 1480, 13080, 400, 15)
    ShowOnly Draw(nm, acTextBox, acDetail, "=ListLine()", 360, 1900, 13080, 400, 15)
    For i = 0 To 3
        ShowOnly Draw(nm, acTextBox, acDetail, "=BigNumber(""" & Array("Fix", "Map", "OK", "Skipped")(i) & """)", _
            360 + i * 3300, 2420, 3000, 760, 32, True, Array(RED, BLUE, GREEN, RGB(110, 110, 110))(i))
        ShowOnly Draw(nm, acTextBox, acDetail, "=BigLabel(""" & Array("Fix", "Map", "OK", "Skipped")(i) & """)", _
            360 + i * 3300, 3180, 3000, 380, 13, False, RGB(90, 90, 90))
    Next
    Set c = Draw(nm, acTextBox, acDetail, "=NextLine()", 360, 3760, 13080, 560, 16, True)
    c.Name = "Next step"
    c.BackStyle = 1
    c.BackColor = RGB(255, 242, 204)
    ShowOnly c

    Draw nm, acLabel, acDetail, "Each quarter", 360, 4600, 6000, 380, 14, True, RGB(90, 90, 90)
    AddButton nm, "Load new quarter", "=LoadQuarter()", 360, 5000, _
        "Pick the boundary .csv. Its rate .xlsx in the same folder loads with it."
    AddButton nm, "Use tax changes", "=ShowChanges()", 4720, 5000, _
        "Shows the places and streets where the use tax rate changed."
    Draw nm, acLabel, acDetail, "Ship-tos", 360, 7000, 6000, 380, 14, True, RGB(90, 90, 90)
    AddButton nm, "Load ship-to list", "=LoadShipToList()", 360, 7400, _
        "Pick the ship-to list (.xlsx or .csv). Every ship-to on it gets checked."
    AddButton nm, "Ship-tos to fix", "=ShowShipTos()", 4720, 7400, _
        "The ship-tos whose rate in the system isn't the state's, all in one list."
    AddButton nm, "Look up on the map", "=ShowMapList()", 9080, 7400, _
        "The ship-tos it couldn't place. Type the code from the state's map."

    Set c = CreateControl(nm, acRectangle, acDetail, , , 13560, 200, 6440, 10400)
    c.SpecialEffect = 0
    c.BackStyle = 1
    c.BackColor = RGB(242, 242, 242)
    c.BorderStyle = 0
    Draw nm, acLabel, acDetail, "How to use it", 13700, 320, 6160, 440, 16, True
    Set c = Draw(nm, acTextBox, acDetail, "=HowToText()", 13700, 820, 6160, 9660, 11, False, RGB(40, 40, 40))
    c.TextFormat = 1              ' rich text, for the bold
    ShowOnly c
    SaveAs acForm, nm, FORM_MAIN
End Sub

Private Sub AddButton(ByVal nm As String, ByVal caption As String, ByVal onClick As String, _
        ByVal x As Long, ByVal y As Long, ByVal tip As String)
    Draw(nm, acCommandButton, acDetail, caption, x, y, 4100, 900, 15, True).OnClick = onClick
    Draw nm, acLabel, acDetail, tip, x, y + 960, 4100, 760, 11, False, RGB(70, 70, 70)
End Sub

' What the two lists share: one row per ship-to, a blue band on top.
Private Function NewList(ByVal title As String, ByVal source As String) As Form
    Dim frm As Form
    Set frm = CreateForm()
    frm.Caption = title
    frm.RecordSource = source
    frm.DefaultView = 1
    frm.AllowAdditions = False
    frm.AllowDeletions = False
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.DividingLines = True
    frm.Width = 16300
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 2200
    frm.Section(acHeader).BackColor = BAND
    frm.Section(acDetail).Height = 760
    frm.Section(acDetail).BackColor = vbWhite
    frm.Section(acFooter).Height = 0
    Set NewList = frm
End Function

' The label that says what the last click copied, then the column heads.
Private Sub ListHeads(ByVal nm As String, ParamArray heads() As Variant)
    Dim i As Long
    Draw(nm, acLabel, acHeader, " ", 12700, 1300, 3400, 360, 13, True, GREEN, 3).Name = "Copied"
    For i = 0 To UBound(heads) Step 4
        Draw nm, acLabel, acHeader, heads(i), heads(i + 1), 1860, heads(i + 2), 300, 11, True, RGB(60, 60, 60), heads(i + 3)
    Next
End Sub

' The 123456/1 box (account 123456, ship-to 1): one click copies it.
Private Sub CopyBox(ByVal nm As String)
    With Draw(nm, acTextBox, acDetail, "=[AcctNo] & ""/"" & [ShipToNo]", 240, 420, 2200, 300, 12, True, BLUE)
        .Name = "Acct and ship-to"
        .FontUnderline = True
        .Locked = True
        .TabStop = False
        .OnClick = "=CopyShipTo([AcctNo],[ShipToNo])"
    End With
End Sub

' Ship-tos to fix: the ones to fix first, the ones to look up on the map last.
Private Sub MakeShipTosForm()
    Dim frm As Form, nm As String
    Set frm = NewList(FORM_SHIPTOS, "SELECT * FROM qShipTos ORDER BY Part, IsExempt, County, City, ShipToName")
    nm = frm.Name
    frm.AllowEdits = False
    ShowOnly Draw(nm, acTextBox, acHeader, "=ShipTosTitle()", 240, 120, 12200, 600, 22, True)
    ShowOnly Draw(nm, acTextBox, acHeader, "=ShipTosHelp()", 240, 760, 12200, 700, 13)
    ListHeads nm, "Ship-to (click to copy)", 240, 3300, 1, "Address, city, county", 3660, 3700, 1, _
        "Rate now", 7440, 1300, 3, "State's rate", 8800, 1360, 3, "What to do", 10360, 3700, 1, "Code", 14200, 1800, 1
    ShowOnly Draw(nm, acTextBox, acDetail, "ShipToName", 240, 40, 3300, 360, 14, True)
    CopyBox nm
    ShowOnly Draw(nm, acTextBox, acDetail, _
        "=[Addr] & Chr(13) & Chr(10) & [City] & IIf(Nz([County],'')<>'',', ' & [County],'')", _
        3660, 40, 3700, 640, 13)
    ShowOnly Draw(nm, acTextBox, acDetail, "=RateText([Tax])", 7440, 40, 1300, 380, 15, False, 0, 3)
    ShowOnly Draw(nm, acTextBox, acDetail, "=IIf([Part]=1,RateText([UseNow]),"""")", 8800, 40, 1360, 380, 15, True, 0, 3)
    ShowOnly Draw(nm, acTextBox, acDetail, "=WhatToDo([Part],[Why],[IsExempt])", 10360, 40, 3700, 640, 12)
    ShowOnly Draw(nm, acTextBox, acDetail, "CodeNow", 14200, 60, 1800, 300, 10, False, RGB(80, 80, 80))
    SaveAs acForm, nm, FORM_SHIPTOS
End Sub

' The ship-tos that couldn't be placed for sure, with a box for the code from
' the state's map.
Private Sub MakeMapForm()
    Dim nm As String
    nm = NewList(FORM_MAP, "SELECT * FROM ShipTos WHERE Result='Map' ORDER BY County, City, ShipToName").Name
    Draw nm, acLabel, acHeader, "Look these up on the state's map", 240, 120, 9000, 600, 22, True
    Draw nm, acLabel, acHeader, "For each one, find the address on the state's map and type the code it shows into the " & _
        "white box at the right, like 37000-051-000. Then click Check again. Click a 123456/1 to copy it.", _
        240, 760, 10200, 700, 13
    With Draw(nm, acLabel, acHeader, "Open the state's map", 240, 1460, 4000, 320, 13, True, BLUE)
        .HyperlinkAddress = "https://missouri.atr.avalara.com/"
        .ForeColor = BLUE
        .FontUnderline = True
    End With
    Draw(nm, acCommandButton, acHeader, "Check again", 12700, 200, 3300, 900, 16, True).OnClick = "=CheckAgain()"
    ListHeads nm, "Ship-to (click to copy)", 240, 3000, 1, "Address 2 / Address 1", 3300, 3700, 1, _
        "City, county", 7060, 2240, 1, "Why it needs a look", 9360, 4300, 1, "Code from the map", 13760, 2300, 1
    MapBox nm, "ShipToName", 240, 3000, 360, 14, True
    CopyBox nm
    MapBox nm, "=Trim(Nz([Address2],'') & Chr(13) & Chr(10) & Nz([Address1],''))", 3300, 3700, 640, 13
    MapBox nm, "=[City] & Chr(13) & Chr(10) & [County]", 7060, 2240, 640, 13
    MapBox nm, "Why", 9360, 4300, 640, 11
    With CreateControl(nm, acTextBox, acDetail, , , 13760, 120, 2200, 480)
        .ControlSource = "PinnedCode"
        .Name = "Code from the map"
        .FontName = "Arial"
        .FontSize = 16
        .FontBold = True
        .BackColor = vbWhite
        .BorderColor = BLUE
        .ValidationRule = "Is Null Or Like ""#####-###-###"""
        .ValidationText = "Type the code the way the map shows it, like 37000-051-000."
    End With
    SaveAs acForm, nm, FORM_MAP
End Sub

' A box that can be selected and copied from, but not changed.
Private Sub MapBox(ByVal nm As String, ByVal source As String, ByVal x As Long, ByVal w As Long, ByVal h As Long, _
        ByVal size As Long, Optional ByVal bold As Boolean)
    With Draw(nm, acTextBox, acDetail, source, x, 40, w, h, size, bold)
        .Locked = True
        .TabStop = False
    End With
End Sub

'--------------------------------------------------------------- the report

Private Sub MakeChangesReport()
    Dim rpt As Report, nm As String, v As Variant, i As Long
    Set rpt = CreateReport()
    nm = rpt.Name
    rpt.RecordSource = "qChanges"
    rpt.Caption = RPT_CHANGES
    On Error Resume Next          ' a PC with no printer
    rpt.Printer.Orientation = 2
    rpt.Printer.LeftMargin = 720
    rpt.Printer.RightMargin = 720
    rpt.Printer.TopMargin = 720
    rpt.Printer.BottomMargin = 720
    On Error GoTo 0
    rpt.Width = 14400

    ' the title block, a band per county, and a heading for places and for streets
    For Each v In Array("=1", "CountyName", "Part")
        CreateGroupLevel nm, v, True, False
    Next
    For Each v In Array("City", "Zip", "Place", "LoNum")
        CreateGroupLevel nm, v, False, False
    Next
    rpt.GroupLevel(1).KeepTogether = 2
    rpt.GroupLevel(2).KeepTogether = 2

    rpt.Section(5).Height = 2000
    Draw nm, acTextBox, 5, "=ChangesTitle()", 0, 0, 14400, 720, 28, True
    Draw(nm, acTextBox, 5, "=ChangesSummary()", 0, 800, 14400, 1100, 16).CanGrow = True
    rpt.Section(5).CanGrow = True

    rpt.Section(7).Height = 760
    rpt.Section(7).BackColor = BAND
    Draw nm, acTextBox, 7, "=UCase([CountyName])", 120, 100, 7200, 560, 22, True
    Draw nm, acTextBox, 7, "=CountyLine(Sum(IIf([Part]=1,1,0)),Sum(IIf([Part]=2,1,0)))", 7400, 180, 6880, 460, 14, _
        False, 0, 3

    rpt.Section(9).Height = 1000
    Draw(nm, acTextBox, 9, "=IIf([Part]=1,""Places with a new use rate (every address in them)""," & _
        """Streets where some houses have a new use rate"")", 0, 120, 14400, 440, 16, True).FontItalic = True
    v = Array("Where", 0, 4180, 1, "Mailing city", 4220, 2300, 1, "House numbers", 6560, 2900, 1, _
        "Old rate", 9480, 1160, 3, "New rate", 10660, 1240, 3, "Change", 11920, 1080, 3, "Codes", 13080, 1320, 1)
    For i = 0 To UBound(v) Step 4
        Draw nm, acLabel, 9, v(i), v(i + 1), 600, v(i + 2), 340, 12, True, RGB(60, 60, 60), v(i + 3)
    Next

    ' one line per place or street
    rpt.Section(0).Height = 400
    rpt.Section(0).CanGrow = True
    rpt.Section(0).AlternateBackColor = RGB(242, 242, 242)
    Draw(nm, acTextBox, 0, "Place", 0, 20, 4180, 370, 16).CanGrow = True
    Draw(nm, acTextBox, 0, "Area", 4220, 40, 2300, 340, 11).CanGrow = True
    Draw(nm, acTextBox, 0, "Houses", 6560, 20, 2900, 370, 16).CanGrow = True
    Draw nm, acTextBox, 0, "OldRate", 9480, 20, 1160, 370, 16, False, 0, 3
    Draw nm, acTextBox, 0, "NewRate", 10660, 20, 1240, 370, 16, True, 0, 3
    With Draw(nm, acTextBox, 0, "=ChangeText([OldUse],[NewUse])", 11920, 40, 1080, 340, 13, True, 0, 3).FormatConditions
        .Add(acExpression, , "[NewUse]>[OldUse]").ForeColor = RED
        .Add(acExpression, , "[NewUse]<[OldUse]").ForeColor = GREEN
    End With
    Draw(nm, acTextBox, 0, "Codes", 13080, 20, 1320, 370, 8, False, RGB(80, 80, 80)).CanGrow = True

    rpt.Section(3).Height = 0
    rpt.Section(4).Height = 400
    Draw nm, acTextBox, 4, "=ChangesTitle() & ""     Page "" & [Page] & "" of "" & [Pages]", 0, 60, 14400, 300, 10, _
        False, RGB(90, 90, 90)
    SaveAs acReport, nm, RPT_CHANGES
End Sub

'============================================================= the buttons

Public Function LoadQuarter()
    Dim bPath As String
    On Error GoTo Fail
    bPath = PickFile("Pick the DOR Boundary Database file (dor-boundary-database-...csv)", _
        "Boundary file", "*.csv", GetOpt("Folder"))
    If bPath = "" Then Exit Function
    PutValue CurrentDb, "Setting", "Folder", FolderOf(bPath)
    If LoadQuarterFiles(bPath, "") Then
        RefreshLists
        If LastQuarter() <> "" Then ShowChanges
    End If
    Exit Function
Fail:
    SayStopped "Loading stopped", Err.Number, Err.Description
End Function

Public Function ShowChanges()
    On Error GoTo Fail
    If LastQuarter() = "" Then
        Say "Two quarters have to be loaded before there's anything to compare.", vbInformation
        Exit Function
    End If
    PointChanges
    DoCmd.OpenReport RPT_CHANGES, acViewPreview
    Exit Function
Fail:
    SayStopped "Couldn't open the report", Err.Number, Err.Description
End Function

Public Function LoadShipToList()
    Dim p As String, msg As String
    On Error GoTo Fail
    p = PickFile("Pick the ship-to list (.xlsx or .csv)", "Ship-to list", "*.xlsx; *.xls; *.csv", GetOpt("ListFolder"))
    If p = "" Then Exit Function
    PutValue CurrentDb, "Setting", "ListFolder", FolderOf(p)
    DoCmd.Hourglass True
    If LoadShipToFile(p) Then
        msg = gLastMessage & vbCrLf & vbCrLf
        If CheckShipTos() Then
            msg = msg & ShipToLine()
        Else
            msg = msg & "Load a quarter's files too; the ship-tos get checked then."
        End If
        TidyUp
        RefreshLists
        Say msg, vbInformation
        If Val(GetOpt("ShipToFix")) + Val(GetOpt("ShipToMap")) > 0 Then ShowShipTos
    End If
    Exit Function
Fail:
    SayStopped "Loading the list stopped", Err.Number, Err.Description
End Function

' The map list's button, after typing codes.
Public Function CheckAgain()
    On Error GoTo Fail
    If CurrentProject.AllForms(FORM_MAP).IsLoaded Then
        If Forms(FORM_MAP).Dirty Then Forms(FORM_MAP).Dirty = False
    End If
    If NowQuarter() = "" Then Say "Load a quarter's files first.", vbInformation: Exit Function
    If DCount("*", "ShipTos") = 0 Then Say "Load the ship-to list first.", vbInformation: Exit Function
    DoCmd.Hourglass True
    CheckShipTos
    TidyUp
    RefreshLists
    Say ShipToLine(), vbInformation
    Exit Function
Fail:
    SayStopped "Checking stopped", Err.Number, Err.Description
End Function

Public Function ShowShipTos()
    On Error GoTo Fail
    If DCount("*", "ShipTos") = 0 Then
        Say "Load the ship-to list first.", vbInformation
    ElseIf DCount("*", "qShipTos") = 0 Then
        Say "Nothing to fix right now.", vbInformation
    Else
        RefreshLists
        DoCmd.OpenForm FORM_SHIPTOS
    End If
    Exit Function
Fail:
    SayStopped "Couldn't open the list", Err.Number, Err.Description
End Function

Public Function ShowMapList()
    On Error GoTo Fail
    If DCount("*", "ShipTos", "Result='Map'") = 0 Then
        Say "Nothing to look up on the map right now.", vbInformation
    Else
        DoCmd.OpenForm FORM_MAP
    End If
    Exit Function
Fail:
    SayStopped "Couldn't open the list", Err.Number, Err.Description
End Function

' One click on a 123456/1 box puts that text on the clipboard.
Public Function CopyShipTo(ByVal acct As Variant, ByVal shipTo As Variant)
    Dim s As String
    s = acct & "/" & shipTo
    On Error Resume Next
    With Screen.ActiveControl
        .SelStart = 0
        .SelLength = Len(s)
    End With
    DoCmd.RunCommand acCmdCopy
    Screen.ActiveForm.Controls("Copied").Caption = IIf(Err.Number = 0, "Copied " & s, "Didn't copy. Click it again.")
End Function

' After a load or a check: the main form's lines and both lists.
Private Sub RefreshLists()
    If CurrentProject.AllForms(FORM_MAIN).IsLoaded Then Forms(FORM_MAIN).Recalc
    If CurrentProject.AllForms(FORM_SHIPTOS).IsLoaded Then Forms(FORM_SHIPTOS).Requery
    If CurrentProject.AllForms(FORM_MAP).IsLoaded Then Forms(FORM_MAP).Requery
End Sub

'====================================== what the forms and the report say

Public Function LoadedLine() As String
    If NowQuarter() = "" Then
        LoadedLine = "Nothing loaded on this PC yet."
    ElseIf LastQuarter() = "" Then
        LoadedLine = "Loaded: " & QLabel(NowQuarter()) & " only. Rates from " & DateText(NowQuarter()) & "."
    Else
        LoadedLine = "Loaded: " & QLabel(LastQuarter()) & " and " & QLabel(NowQuarter()) & _
            ". New rates from " & DateText(NowQuarter()) & "."
    End If
End Function

Public Function ChangesLine() As String
    On Error Resume Next          ' blank until two quarters have been compared
    If LastQuarter() = "" Or InfoGet("ComparedWith") <> LastQuarter() Then Exit Function
    If Err.Number = 0 Then ChangesLine = "Use tax changes: " & Plural(InfoGet("RateChangeCount"), "place", "places") & _
        " with a new rate, " & Plural(InfoGet("MoveStreetCount"), "street", "streets") & " where some houses have a new rate."
End Function

Public Function ListLine() As String
    Dim n As Long
    n = DCount("*", "ShipTos")
    If n = 0 Then
        ListLine = "Ship-to list: none loaded yet."
    ElseIf GetOpt("ShipToCheckedFor") = "" Then
        ListLine = "Ship-to list: " & Plural(n, "ship-to", "ship-tos") & ", not checked yet."
    Else
        ListLine = "Ship-to list: " & Plural(n, "ship-to", "ship-tos") & ", checked against " & _
            QLabel(GetOpt("ShipToCheckedFor")) & "."
    End If
End Function

Public Function BigNumber(ByVal kind As String) As String
    If GetOpt("ShipToCheckedFor") <> "" Then BigNumber = Num(GetOpt("ShipTo" & kind))
End Function

Public Function BigLabel(ByVal kind As String) As String
    If BigNumber(kind) = "" Then Exit Function
    BigLabel = Switch(kind = "Fix", "to fix", kind = "Map", "to look up on the map", kind = "OK", "fine", _
        kind = "Skipped", "inactive, skipped")
End Function

' The one thing to click now.
Public Function NextLine() As String
    Dim nFix As Long, nMap As Long, s As String
    nFix = Val(GetOpt("ShipToFix"))
    nMap = Val(GetOpt("ShipToMap"))
    If NowQuarter() = "" Then
        s = "load this quarter and the one before. Steps 1 to 3 at the right."
    ElseIf LastQuarter() = "" Then
        s = "click Load new quarter again for the other quarter. It takes two."
    ElseIf DCount("*", "ShipTos") = 0 Then
        s = "click Load ship-to list and pick the list."
    ElseIf GetOpt("ShipToCheckedFor") <> NowQuarter() Then
        s = "click Load ship-to list again, so it's checked against " & QLabel(NowQuarter()) & "."
    ElseIf nFix > 0 And nMap > 0 Then
        s = "click Ship-tos to fix and fix those rates. Then Look up on the map."
    ElseIf nFix > 0 Then
        s = "click Ship-tos to fix and fix those rates in the system."
    ElseIf nMap > 0 Then
        s = "click Look up on the map, type each code, then click Check again."
    Else
        s = "nothing to fix. When next quarter is out, do steps 1 to 3 at the right."
    End If
    NextLine = "Next: " & s
End Function

' The How to use it panel on the main form, as rich text: bold for the
' headings and the two files to download.
Public Function HowToText() As String
    Dim s As String, pad As String, arrow As String
    pad = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
    arrow = "&nbsp;&gt;&nbsp;"        ' Access drops a plain space next to the first &gt;
    s = "<b>Each quarter</b><br>"
    s = s & "1. On dor.mo.gov go to Taxation" & arrow & "Business" & arrow & "Sales/Use Tax. Find the box " & _
        "Remote Seller and Marketplace Facilitator. Each quarter there, like Q4 2026, has 3 links.<br>"
    s = s & "2. Under the new quarter, download 2 of the 3 into one folder. Keep their names.<br>"
    s = s & pad & "<b>DOR Boundary Database</b> (a .csv)<br>"
    s = s & pad & "<b>DOR Jurisdiction and Total Rate Database</b> (an .xlsx)<br>"
    s = s & pad & "Skip DOR Rate Database. It isn't used.<br>"
    s = s & "3. Click Load new quarter and pick the .csv. The .xlsx in the same folder loads " & _
        "with it. About a minute.<br>"
    s = s & "4. Use tax changes opens by itself.<br>"
    s = s & "First time only: do 1 to 3 for the quarter before too. It takes two to compare.<br><br>"
    s = s & "<b>Ship-tos</b><br>"
    s = s & "5. When a ship-to list comes, click Load ship-to list and pick it. Every ship-to " & _
        "gets checked, and again each new quarter. A later list only needs the new ship-tos.<br>"
    s = s & "6. Click Ship-tos to fix. Click a number like 123456/1 to copy it, paste it into " & _
        "the system and fix the rate.<br>"
    s = s & "7. Click Look up on the map. Look each address up on the state's map, type the " & _
        "code, click Check again. The code is kept.<br><br>"
    s = s & "<b>Good to know</b><br>"
    s = s & "The yellow Next line always says what to click.<br>"
    s = s & "No Save button. Everything is kept right away.<br>"
    s = s & "The state's data sits on this PC, not in this file: the folder is DataFolder in " & _
        "the Settings table. Keep it off the server. On another PC, load the two quarters again.<br>"
    s = s & "Only the use rate counts. Nothing downloads by itself.<br>"
    s = s & "Inactive ship-tos are skipped. Exempt ones are checked and listed last.<br>"
    s = s & "A changed address in a later list clears that ship-to's typed code."
    HowToText = s
End Function

Public Function ShipTosTitle() As String
    ShipTosTitle = "Ship-tos to fix, " & QLabel(GetOpt("ShipToCheckedFor")) & " (rates from " & _
        DateText(GetOpt("ShipToCheckedFor")) & ")"
End Function

Public Function ShipTosHelp() As String
    ShipTosHelp = Num(GetOpt("ShipToFix")) & " to fix in the system"
    If Val(GetOpt("ShipToMap")) > 0 Then ShipTosHelp = ShipTosHelp & ", then " & Num(GetOpt("ShipToMap")) & _
        " to look up on the map at the bottom"
    ShipTosHelp = ShipTosHelp & ". Click a 123456/1 to copy it, then paste it into the system."
End Function

' What the list says to do for one ship-to.
Public Function WhatToDo(ByVal part As Variant, ByVal why As Variant, ByVal exempt As Variant) As String
    WhatToDo = IIf(part = 2, "Look it up on the map: ", "") & why & IIf(exempt = 1, " (exempt, checked anyway)", "")
End Function

Public Function ShipToLine() As String
    If GetOpt("ShipToCheckedFor") = "" Then
        ShipToLine = Plural(DCount("*", "ShipTos"), "ship-to", "ship-tos") & " in the list, not checked yet. " & _
            "They get checked once a quarter's files are loaded."
        Exit Function
    End If
    ShipToLine = "Ship-tos, checked for " & QLabel(GetOpt("ShipToCheckedFor")) & ": " & _
        Plural(DCount("*", "ShipTos"), "ship-to", "ship-tos") & " in the list; " & Num(GetOpt("ShipToFix")) & " to fix, " & _
        Num(GetOpt("ShipToMap")) & " to look up on the map, " & Num(GetOpt("ShipToOK")) & " fine, " & _
        Num(GetOpt("ShipToSkipped")) & " skipped as inactive."
    If Val(GetOpt("ShipToByCounty")) > 0 Then ShipToLine = ShipToLine & " " & _
        Plural(GetOpt("ShipToByCounty"), "was", "were") & _
        " placed through the county, because the state's file has the house under a different mail city."
End Function

Public Function ChangesTitle() As String
    ChangesTitle = "Use tax changes, " & QLabel(LastQuarter()) & " to " & QLabel(NowQuarter())
End Function

Public Function ChangesSummary() As String
    Dim s As String
    s = "New rates start " & DateText(NowQuarter()) & ". Only the use rate counts here; " & _
        "changes to the sales rate alone are left out." & vbCrLf & _
        Plural(InfoGet("RateChangeCount"), "place has", "places have") & " a new use rate"
    If Val(InfoGet("RateChangeUnused")) > 0 Then s = s & " (" & InfoGet("RateChangeUnused") & " more did, but no " & _
        "address in the state's file is in them, so they're left out)"
    ChangesSummary = s & ". On " & Plural(InfoGet("MoveStreetCount"), "street", "streets") & " (in " & _
        Plural(InfoGet("MoveZipCount"), "zip", "zips") & _
        "), some house numbers are now in a place with a different use rate." & vbCrLf & _
        "By county. Each street line shows the house numbers that changed and their mailing city."
End Function

Public Function CountyLine(ByVal places As Variant, ByVal streets As Variant) As String
    If places > 0 Then CountyLine = Plural(places, "place with a new rate", "places with a new rate")
    If places > 0 And streets > 0 Then CountyLine = CountyLine & ", "
    If streets > 0 Then CountyLine = CountyLine & Plural(streets, "street", "streets")
End Function

Public Function ChangeText(ByVal oldUse As Variant, ByVal newUse As Variant) As String
    If Not IsNull(newUse - oldUse) Then ChangeText = Format$((newUse - oldUse) * 100, "+0.000;-0.000;0.000") & "%"
End Function

Public Function RateText(ByVal v As Variant) As String
    If IsNull(v) Then RateText = "none" Else RateText = Format$(v * 100, "0.000") & "%"
End Function

Private Function Num(ByVal n As Variant) As String
    Num = Format$(Val(n & ""), "#,##0")
End Function

Private Function Plural(ByVal n As Variant, ByVal one As String, ByVal many As String) As String
    Plural = Num(n) & " " & IIf(Val(n) = 1, one, many)
End Function

' "20261001" -> "Q4 2026"
Public Function QLabel(ByVal q As String) As String
    If q <> "" Then QLabel = "Q" & (Val(Mid$(q, 5, 2)) + 2) \ 3 & " " & Left$(q, 4)
End Function

' "20261001" -> "Oct 1, 2026"
Private Function DateText(ByVal q As String) As String
    If q <> "" Then DateText = Format$(DateSerial(Left$(q, 4), Mid$(q, 5, 2), Right$(q, 2)), "mmm d, yyyy")
End Function

'======================================================= loading a quarter

' Loads one quarter: the boundary file, and the total rate file for the same
' quarter (found in the same folder by its DOR name, or asked for). Both go
' into a new file first, so a bad file changes nothing. The two newest
' quarters are kept and compared.
Public Function LoadQuarterFiles(ByVal bPath As String, ByVal rPath As String) As Boolean
    Dim db As DAO.Database, q As String, tag As String, rateFile As String, picked As String
    Dim newPath As String, n As Long
    On Error GoTo Fail
    DoCmd.Hourglass True
    q = FileDate(bPath)
    If LastQuarter() <> "" And q < LastQuarter() Then
        Halt "That boundary file is for " & QLabel(q) & ", older than both quarters already loaded (" & _
            QLabel(LastQuarter()) & " and " & QLabel(NowQuarter()) & "). Nothing changed."
    End If

    tag = LCase$(Replace(QLabel(q), " ", "-"))      ' q4-2026
    rateFile = "dor-jurisdiction-total-rate-" & tag & ".xlsx"
    If rPath = "" Then rPath = FolderOf(bPath) & rateFile
    If Dir$(rPath) = "" Then
        TidyUp
        Say "The rate file isn't next to the .csv, so pick it now: the DOR Jurisdiction and Total Rate Database file for " & _
            QLabel(q) & " (" & rateFile & ").", vbInformation
        rPath = PickFile("Pick the total rate file for " & QLabel(q), "Excel file", "*.xlsx", FolderOf(bPath))
        If rPath = "" Then Exit Function
        DoCmd.Hourglass True
    End If
    picked = LCase$(Mid$(rPath, InStrRev(rPath, "\") + 1))
    If picked Like "*-q#-####*" And InStr(picked, tag) = 0 Then
        Halt "The rate file looks like " & UCase$(Replace(Mid$(picked, InStr(picked, "-q") + 1, 7), "-", " ")) & _
            ", but the boundary file is " & QLabel(q) & ". Pick the rate file for the same quarter. Nothing changed."
    End If

    If Dir$(DataFolder(), vbDirectory) = "" Then MkDir DataFolder()
    newPath = DataFolder() & "\Loading.accdb"
    KillFile newPath
    DBEngine.CreateDatabase(newPath, dbLangGeneral, dbVersion120).Close
    Set db = DBEngine.OpenDatabase(newPath, True)  ' only this load uses it: quicker
    n = ImportBoundary(bPath, db, q)
    ImportRates rPath, db
    db.Close

    DoCmd.Close acReport, RPT_CHANGES, acSaveNo   ' it holds this quarter's file open
    KillFile QuarterFile(q)
    Name newPath As QuarterFile(q)
    If LastQuarter() <> "" Then CompareQuarters
    Do While UBound(Quarters()) > 1
        KillFile QuarterFile(Quarters()(0))
    Loop
    PointChanges
    If LastQuarter() = "" Then
        TidyUp
        Say "Loaded " & QLabel(q) & ": " & Num(n) & " rows. Next, load the other quarter's file too. It takes two " & _
            "quarters to compare.", vbInformation
    Else
        CheckShipTos
        TidyUp
        Say "Done. Use tax, " & QLabel(LastQuarter()) & " to " & QLabel(NowQuarter()) & ": " & _
            Plural(InfoGet("RateChangeCount"), "place has", "places have") & " a new use rate; on " & _
            Plural(InfoGet("MoveStreetCount"), "street", "streets") & " some houses have a new use rate.", vbInformation
    End If
    LoadQuarterFiles = True
    Exit Function
Fail:
    SayStopped "Loading stopped", Err.Number, Err.Description
    Resume Undo
Undo:
    On Error Resume Next
    db.Close
    Kill newPath
End Function

' First pass over the boundary file: check it is one, and find its date (the
' newest Beginning Effective Date; the file's rates apply from that day on).
Private Function FileDate(ByVal path As String) As String
    Dim f As Integer, s As String, a() As String, n As Long
    f = FreeFile
    Open path For Input Access Read Shared As #f
    If Not EOF(f) Then Line Input #f, s
    If Not LCase$(NoMark(s)) Like "type,beginning effective date*" Then
        Halt "That doesn't look like the DOR Boundary Database file. Its first line should start with " & _
            """type,Beginning Effective Date"". Pick the dor-boundary-database file (.csv)."
    End If
    Do Until EOF(f)
        Line Input #f, s
        a = Split(s, ",", 3)
        If UBound(a) = 2 Then If a(1) > FileDate Then FileDate = a(1)
        n = n + 1
        If n Mod 20000 = 0 Then Progress "Checking the boundary file", Seek(f) / LOF(f)
    Loop
    Close #f
    If Not FileDate Like "2#######" Then Halt "Couldn't find the dates in that file."
End Function

' Second pass: the rows in force on the file's date go into the Boundary
' table, with each street worked out once (the standard spelling used for
' matching). Returns the number of rows.
Private Function ImportBoundary(ByVal path As String, db As DAO.Database, ByVal q As String) As Long
    Dim rs As DAO.Recordset, fld(0 To 16) As DAO.Field, i As Long, f As Integer, s As String
    Dim a() As String, code As String, k As String, piece As Variant, n As Long, bad As Long
    Dim streets As Object, cities As Object
    Set streets = NewMap("")
    Set cities = NewMap("")
    MakeTable db, "Boundary", "Kind TEXT(1), JCode TEXT(13), County TEXT(3), Lo LONG, Hi LONG, LoTxt TEXT(12), " & _
        "HiTxt TEXT(12), Side TEXT(1), Street TEXT(80), NameKey TEXT(80), PreKey TEXT(4), SufKey TEXT(8), " & _
        "PostKey TEXT(4), FullKey TEXT(100), City TEXT(40), CityKey TEXT(40), Zip TEXT(5)"
    Set rs = db.OpenRecordset("Boundary", dbOpenTable)
    For i = 0 To 16
        Set fld(i) = rs.Fields(i)   ' numbered in the order just above
    Next

    f = FreeFile
    Open path For Input Access Read Shared As #f
    Line Input #f, s
    Do Until EOF(f)
        Line Input #f, s
        n = n + 1
        ' the first 21 fields, then the rest in one piece. The header is shifted
        ' there, so the code is found by its shape: 37000-051-000
        a = Split(s, ",", 22)
        code = ""
        If UBound(a) = 21 Then
            i = InStr(a(21), "-")
            If i > 5 Then code = Mid$(a(21), i - 5, 13)
        End If
        If Not code Like "#####-###-###" Then
            bad = bad + 1
        ElseIf a(1) <= q And q <= a(2) Then
            rs.AddNew
            fld(0).Value = a(0)
            fld(1).Value = code
            fld(2).Value = Mid$(code, 7, 3)
            If a(0) = "A" Then
                a(3) = Trim$(a(3))
                a(4) = Trim$(a(4))
                If IsDigits(a(3)) And IsDigits(a(4)) Then
                    i = IIf(CLng(a(3)) <= CLng(a(4)), 3, 4)  ' a few rows run backwards
                    fld(3).Value = CLng(a(i))
                    fld(4).Value = CLng(a(7 - i))
                Else
                    fld(5).Value = a(3)
                    fld(6).Value = a(4)
                End If
                a(5) = Trim$(a(5))
                fld(7).Value = IIf(a(5) = "O" Or a(5) = "E", a(5), "B")
                k = a(6) & "|" & a(7) & "|" & a(8) & "|" & a(9)
                If Not streets.Exists(k) Then streets(k) = Split(JoinWords(Trim$(a(6)), Trim$(a(7)), Trim$(a(8)), _
                    Trim$(a(9))) & "|" & StreetPieces(a(6), a(7), a(8), a(9)), "|")
                piece = streets(k)
                For i = 0 To 5
                    fld(8 + i).Value = piece(i)
                Next
                If Not cities.Exists(a(14)) Then cities(a(14)) = CityKeyOf(a(14))
                fld(14).Value = Trim$(a(14))
                fld(15).Value = cities(a(14))
                fld(16).Value = Trim$(a(15))
            End If
            rs.Update
            ImportBoundary = ImportBoundary + 1
        End If
        If n Mod 5000 = 0 Then Progress "Reading the boundary file for " & QLabel(q), Seek(f) / LOF(f)
    Loop
    Close #f
    rs.Close
    If bad > n \ 100 Then Halt Num(bad) & " of " & Num(n) & " rows in that file couldn't be read, so nothing was " & _
        "loaded. Has the DOR changed the file's layout?"
    SysCmd acSysCmdSetStatus, "Indexing the boundary rows"
    db.Execute "CREATE INDEX idxStreet ON Boundary (Zip, FullKey)", dbFailOnError
    db.Execute "CREATE INDEX idxCity ON Boundary (CityKey, NameKey)", dbFailOnError
    db.Execute "CREATE INDEX idxCode ON Boundary (JCode)", dbFailOnError
    db.Execute "CREATE INDEX idxCounty ON Boundary (County, NameKey)", dbFailOnError
End Function

' The total rate file: one row per code with its Sales and Use rates.
Private Sub ImportRates(ByVal path As String, db As DAO.Database)
    Dim v As Variant, col As Object, rows As Object, rs As DAO.Recordset, r As Variant, code As String
    v = ReadSheet(path)
    Set col = Headers(v, 1)
    If Not (col.Exists("jurisdictioncode") And col.Exists("sales") And col.Exists("use")) Then
        Halt "That doesn't look like the DOR Jurisdiction and Total Rate Database file (not DOR Rate Database): it " & _
            "needs columns named Jurisdiction Code, Sales and Use. Nothing changed."
    End If
    Set rows = NewMap("")
    For r = 2 To UBound(v, 1)
        code = Trim$(CellText(v(r, col("jurisdictioncode"))))
        If code Like "#####-###-###" Then rows(code) = r   ' a code listed twice: the later row wins
    Next
    If rows.Count = 0 Then Halt "No jurisdiction codes found in the rate file. Nothing changed."
    MakeTable db, "Rates", "JCode TEXT(13) CONSTRAINT PrimaryKey PRIMARY KEY, SalesRate DOUBLE, UseRate DOUBLE"
    Set rs = db.OpenRecordset("Rates", dbOpenTable)
    For Each r In rows.Keys
        rs.AddNew
        SetFields rs, "JCode", r, "SalesRate", RateValue(v(rows(r), col("sales"))), _
            "UseRate", RateValue(v(rows(r), col("use")))
        rs.Update
    Next
    rs.Close
End Sub

'============================================================ what changed

' This quarter against last quarter: the places whose use rate changed, and
' the streets where some houses are in a new place. The answers go in this
' quarter's file, in RateChanges and MoveGroups, and the counts in Info.
Private Sub CompareQuarters()
    Dim db As DAO.Database, dbOld As DAO.Database, useNew As Object, useOld As Object, t As Variant
    Set db = DBEngine.OpenDatabase(QuarterFile(NowQuarter()))
    Set dbOld = DBEngine.OpenDatabase(QuarterFile(LastQuarter()), False, True)
    Set useNew = RateMap(db, "UseRate")
    Set useOld = RateMap(dbOld, "UseRate")
    On Error Resume Next
    For Each t In Array("RateChanges", "Moves", "MoveGroups")
        db.TableDefs.Delete t
    Next
    On Error GoTo 0
    MakeTable db, "Info", "InfoName TEXT(50), InfoValue TEXT(255)"
    CompareRates db, useNew, useOld
    CompareStreets db, dbOld, useNew, useOld
    GroupMoves db
    PutValue db, "Info", "MoveStreetCount", CountSql(db, "SELECT Count(*) FROM (SELECT DISTINCT Zip, Street FROM Moves)")
    PutValue db, "Info", "MoveZipCount", CountSql(db, "SELECT Count(*) FROM (SELECT DISTINCT Zip FROM Moves)")
    PutValue db, "Info", "ComparedWith", LastQuarter()
    dbOld.Close
    db.Close
End Sub

' Every code's rate in one quarter's file (Null where the file has none).
Private Function RateMap(db As DAO.Database, ByVal rate As String) As Object
    Dim rs As DAO.Recordset, map As Object
    Set map = NewMap("")
    Set rs = db.OpenRecordset("SELECT JCode, " & rate & " FROM Rates", dbOpenSnapshot)
    Do Until rs.EOF
        map(rs(0).Value) = rs(1).Value
        rs.MoveNext
    Loop
    Set RateMap = map
End Function

Private Function RateOf(rates As Object, ByVal code As String) As Variant
    If rates.Exists(code) Then RateOf = rates(code) Else RateOf = Null
End Function

' Codes in both quarters whose use rate changed, with the mail cities their
' addresses use, the most used first. The state spells one city several ways
' (SAINT LOUIS, ST. LOUIS), so they're counted by standard spelling.
Private Sub CompareRates(db As DAO.Database, useNew As Object, useOld As Object)
    Dim out As DAO.Recordset, rs As DAO.Recordset, code As Variant, cities As String, all As String
    Dim n As Long, rows As Long, zipRows As Long, used As Long, unused As Long
    SysCmd acSysCmdSetStatus, "Finding the places whose use rate changed"
    MakeTable db, "RateChanges", "JCode TEXT(13), County TEXT(3), CountyName TEXT(40), OldUse DOUBLE, NewUse DOUBLE, " & _
        "OldRate TEXT(20), NewRate TEXT(20), Cities TEXT(255), CitiesAll MEMO, AddrRows LONG, ZipRows LONG"
    Set out = db.OpenRecordset("RateChanges", dbOpenTable)
    For Each code In useNew.Keys
        If useOld.Exists(code) Then
            If Nz(useNew(code), -1) <> Nz(useOld(code), -1) Then
                n = 0: rows = 0: cities = "": all = ""
                Set rs = db.OpenRecordset("SELECT Min(City), Count(*) FROM Boundary WHERE JCode='" & code & _
                    "' AND Kind='A' GROUP BY CityKey ORDER BY Count(*) DESC, CityKey", dbOpenSnapshot)
                Do Until rs.EOF
                    n = n + 1
                    rows = rows + rs(1)
                    all = all & "|" & rs(0)
                    If n <= 3 Then cities = cities & ", " & rs(0)
                    rs.MoveNext
                Loop
                If n > 3 Then cities = cities & " and " & n - 3 & " more"
                zipRows = CountSql(db, "SELECT Count(*) FROM Boundary WHERE JCode='" & code & "' AND Kind<>'A'")
                If rows + zipRows > 0 Then used = used + 1 Else unused = unused + 1
                out.AddNew
                SetFields out, "JCode", code, "County", Mid$(code, 7, 3), "CountyName", CountyName(code), _
                    "OldUse", useOld(code), "NewUse", useNew(code), "OldRate", RateText(useOld(code)), _
                    "NewRate", RateText(useNew(code)), "Cities", Mid$(cities, 3), "CitiesAll", Mid$(all, 2), _
                    "AddrRows", rows, "ZipRows", zipRows
                out.Update
            End If
        End If
    Next
    PutValue db, "Info", "RateChangeCount", used
    PutValue db, "Info", "RateChangeUnused", unused
End Sub

' Every street in both quarters, compared house number by house number. The
' state re-splits ranges between quarters, so rows can't be matched one to one.
Private Sub CompareStreets(db As DAO.Database, dbOld As DAO.Database, useNew As Object, useOld As Object)
    Dim curNew As Cursor, curOld As Cursor, out As DAO.Recordset, zip As String, street As String
    Dim rNew() As Row, rOld() As Row, nNew As Long, nOld As Long, runs() As Span, nRuns As Long, i As Long
    Dim total As Long, done As Long, shown As Long
    MakeTable db, "Moves", "County TEXT(3), CountyName TEXT(40), City TEXT(40), Zip TEXT(5), Street TEXT(80), " & _
        "Side TEXT(1), LoTxt TEXT(12), HiTxt TEXT(12), LoNum LONG, Houses TEXT(80), OldCodes TEXT(120), " & _
        "NewCodes TEXT(120), OldUse DOUBLE, NewUse DOUBLE, OldRate TEXT(20), NewRate TEXT(20)"
    Set out = db.OpenRecordset("Moves", dbOpenTable)
    total = CountSql(db, "SELECT Count(*) FROM Boundary WHERE Kind='A'")
    OpenCursor curNew, db, "idxStreet", "Zip", "FullKey"
    OpenCursor curOld, dbOld, "idxStreet", "Zip", "FullKey"
    ReDim rNew(0 To 500): ReDim rOld(0 To 500)
    curNew.rs.Seek ">=", "0"          ' past the zip+4 rows, which have no street
    Do Until curNew.rs.EOF
        zip = curNew.k1.Value
        street = curNew.k2.Value
        nNew = 0: nOld = 0: nRuns = 0
        ReadRows curNew, zip, street, rNew, nNew
        ReadRows curOld, zip, street, rOld, nOld
        If nOld > 0 Then
            If Not SameRows(rOld, nOld, rNew, nNew) Then
                CompareNumbers rOld, nOld, rNew, nNew, useOld, useNew, runs, nRuns
                CompareLettered rOld, nOld, rNew, nNew, useOld, useNew, runs, nRuns
            End If
        End If
        For i = 0 To nRuns - 1
            If runs(i).side <> "" Then AddMove out, zip, MostCommon(rNew, nNew, False), _
                MostCommon(rNew, nNew, True), runs(i), useOld, useNew
        Next
        done = done + nNew
        If done > shown + 5000 Then shown = done: Progress "Comparing streets", done / total
    Loop
End Sub

' True when both quarters list a street the same way, as they do for most.
Private Function SameRows(rOld() As Row, ByVal nOld As Long, rNew() As Row, ByVal nNew As Long) As Boolean
    Dim i As Long
    If nOld <> nNew Then Exit Function
    For i = 0 To nOld - 1
        If rOld(i).lo <> rNew(i).lo Or rOld(i).hi <> rNew(i).hi Or rOld(i).loTxt <> rNew(i).loTxt Or _
            rOld(i).hiTxt <> rNew(i).hiTxt Or rOld(i).side <> rNew(i).side Or rOld(i).code <> rNew(i).code Then Exit Function
    Next
    SameRows = True
End Function

' The runs of house numbers now in a code with a different use rate.
Private Sub CompareNumbers(rOld() As Row, ByVal nOld As Long, rNew() As Row, ByVal nNew As Long, _
        useOld As Object, useNew As Object, runs() As Span, nRuns As Long)
    Dim pts() As Long, np As Long, i As Long, k As Long, nOdd As Long, side As Variant, going As Boolean
    Dim a As Long, b As Long, codesOld As String, codesNew As String

    ' every place a row starts or stops, from both quarters, in order
    ReDim pts(0 To 2 * (nOld + nNew))
    For i = 0 To nOld - 1
        If Not rOld(i).lettered Then AddPoint pts, np, rOld(i).lo: AddPoint pts, np, rOld(i).hi + 1
    Next
    For i = 0 To nNew - 1
        If Not rNew(i).lettered Then AddPoint pts, np, rNew(i).lo: AddPoint pts, np, rNew(i).hi + 1
    Next
    ReDim runs(0 To 2 * np + nNew)
    For Each side In Array("O", "E")
        If side = "E" Then nOdd = nRuns
        going = False
        For k = 0 To np - 2
            a = pts(k)
            b = pts(k + 1) - 1
            If (a Mod 2 = 1) <> (side = "O") Then a = a + 1
            If (b Mod 2 = 1) <> (side = "O") Then b = b - 1
            If a <= b Then
                codesOld = CodesAt(rOld, nOld, a, side)
                codesNew = CodesAt(rNew, nNew, a, side)
                If codesOld <> "" And codesNew <> "" And codesOld <> codesNew And _
                        RatesOf(codesOld, useOld) <> RatesOf(codesNew, useNew) Then
                    If going Then going = (runs(nRuns - 1).oldCodes = codesOld And runs(nRuns - 1).newCodes = codesNew)
                    If Not going Then
                        runs(nRuns).side = side
                        runs(nRuns).lo = a
                        runs(nRuns).oldCodes = codesOld
                        runs(nRuns).newCodes = codesNew
                        nRuns = nRuns + 1
                        going = True
                    End If
                    runs(nRuns - 1).hi = b
                ElseIf codesOld <> "" Or codesNew <> "" Then
                    going = False
                End If
            End If
        Next
    Next

    ' an odd run and an even run over the same houses with the same codes: both sides
    For i = 0 To nOdd - 1
        For k = nOdd To nRuns - 1
            If runs(k).side = "E" And runs(k).oldCodes = runs(i).oldCodes And runs(k).newCodes = runs(i).newCodes And _
                Abs(runs(k).lo - runs(i).lo) <= 1 And Abs(runs(k).hi - runs(i).hi) <= 1 Then
                runs(i).side = "B"
                If CLng(runs(k).lo) < CLng(runs(i).lo) Then runs(i).lo = runs(k).lo
                If CLng(runs(k).hi) > CLng(runs(i).hi) Then runs(i).hi = runs(k).hi
                runs(k).side = ""
                Exit For
            End If
        Next
    Next
End Sub

' Puts a number in its place in a sorted list, once.
Private Sub AddPoint(pts() As Long, np As Long, ByVal p As Long)
    Dim i As Long, j As Long
    i = np
    Do While i > 0
        If pts(i - 1) <= p Then Exit Do
        i = i - 1
    Loop
    If i > 0 Then If pts(i - 1) = p Then Exit Sub
    For j = np To i + 1 Step -1
        pts(j) = pts(j - 1)
    Next
    pts(i) = p
    np = np + 1
End Sub

' The codes in force at one house number: the narrowest rows covering it win
' (the state lists a wide range, then the houses inside it that have a
' different code). "" if no row covers it.
Private Function CodesAt(rows() As Row, ByVal n As Long, ByVal house As Long, ByVal side As String) As String
    Dim i As Long, best As Long
    best = -1
    For i = 0 To n - 1
        With rows(i)
            If Not .lettered And .lo <= house And house <= .hi And (.side = "B" Or .side = side) Then
                If best = -1 Or .hi - .lo < best Then best = .hi - .lo: CodesAt = ""
                If .hi - .lo = best Then AddTo CodesAt, .code
            End If
        End With
    Next
End Function

' Lettered house numbers (1616B) can't be put on a number line, so the same
' range, written the same way in both quarters, is compared as it stands.
Private Sub CompareLettered(rOld() As Row, ByVal nOld As Long, rNew() As Row, ByVal nNew As Long, _
        useOld As Object, useNew As Object, runs() As Span, nRuns As Long)
    Dim inOld As Object, inNew As Object, k As Variant, p() As String
    Set inOld = LetteredCodes(rOld, nOld)
    Set inNew = LetteredCodes(rNew, nNew)
    For Each k In inNew.Keys
        If inOld.Exists(k) Then
            If inOld(k) <> inNew(k) And RatesOf(inOld(k), useOld) <> RatesOf(inNew(k), useNew) Then
                p = Split(k, "|")
                runs(nRuns).lo = p(0)
                runs(nRuns).hi = p(1)
                runs(nRuns).side = p(2)
                runs(nRuns).oldCodes = inOld(k)
                runs(nRuns).newCodes = inNew(k)
                nRuns = nRuns + 1
            End If
        End If
    Next
End Sub

Private Function LetteredCodes(rows() As Row, ByVal n As Long) As Object
    Dim i As Long, k As String, codes As String, map As Object
    Set map = NewMap("")
    For i = 0 To n - 1
        If rows(i).lettered Then
            k = rows(i).loTxt & "|" & rows(i).hiTxt & "|" & rows(i).side
            codes = map(k)
            AddTo codes, rows(i).code
            map(k) = codes
        End If
    Next
    Set LetteredCodes = map
End Function

' The use rates of a list of codes, as a list to compare.
Private Function RatesOf(ByVal codes As String, rates As Object) As String
    Dim c As Variant
    For Each c In Split(codes, ", ")
        If IsNull(RateOf(rates, c)) Then AddTo RatesOf, "no rate" Else AddTo RatesOf, Format$(rates(c), "0.000000")
    Next
End Function

Private Sub AddMove(out As DAO.Recordset, ByVal zip As String, ByVal street As String, ByVal city As String, _
        s As Span, useOld As Object, useNew As Object)
    Dim houses As String, rate(0 To 1) As Variant, txt(0 To 1) As String, i As Long
    houses = s.lo & IIf(s.lo = s.hi, "", " to " & s.hi)
    If s.lo <> s.hi Or Not IsDigits(s.lo) Then houses = houses & ", " & _
        Switch(s.side = "O", "odd side", s.side = "E", "even side", True, "both sides")
    For i = 0 To 1
        If i = 0 Then txt(i) = RatesOf(s.oldCodes, useOld) Else txt(i) = RatesOf(s.newCodes, useNew)
        rate(i) = Null
        If InStr(txt(i), ",") > 0 Then
            txt(i) = "mixed"
        ElseIf txt(i) <> "no rate" Then
            rate(i) = Val(txt(i))
            txt(i) = RateText(rate(i))
        End If
    Next
    out.AddNew
    SetFields out, "County", Mid$(s.newCodes, 7, 3), "CountyName", CountyName(s.newCodes), "City", city, "Zip", zip, _
        "Street", street, "Side", s.side, "LoTxt", s.lo, "HiTxt", s.hi, "LoNum", Val(s.lo), "Houses", houses, _
        "OldCodes", s.oldCodes, "NewCodes", s.newCodes, "OldUse", rate(0), "NewUse", rate(1), _
        "OldRate", txt(0), "NewRate", txt(1)
    out.Update
End Sub

' The street or city most rows have; a tie goes to the alphabetically first.
Private Function MostCommon(rows() As Row, ByVal n As Long, ByVal wantCity As Boolean) As String
    Dim count As Object, i As Long, s As String
    Set count = NewMap("")
    For i = 0 To n - 1
        s = IIf(wantCity, rows(i).city, rows(i).street)
        count(s) = count(s) + 1
        If i = 0 Then MostCommon = s
        If count(s) > count(MostCommon) Or (count(s) = count(MostCommon) And s < MostCommon) Then MostCommon = s
    Next
End Function

' One report line per street and code change, its house numbers together
' (940; 950; 991 to 995, odd side).
Private Sub GroupMoves(db As DAO.Database)
    Dim rs As DAO.Recordset, out As DAO.Recordset, k As String, last As String, nm As Variant
    MakeTable db, "MoveGroups", "County TEXT(3), CountyName TEXT(40), City TEXT(40), Zip TEXT(5), Street TEXT(80), " & _
        "LoNum LONG, Houses MEMO, OldCodes TEXT(120), NewCodes TEXT(120), OldUse DOUBLE, NewUse DOUBLE, " & _
        "OldRate TEXT(20), NewRate TEXT(20)"
    Set rs = db.OpenRecordset("SELECT * FROM Moves ORDER BY Zip, Street, OldCodes, NewCodes, LoNum, LoTxt, Side", _
        dbOpenSnapshot)
    Set out = db.OpenRecordset("MoveGroups", dbOpenTable)
    Do Until rs.EOF
        k = rs!Zip & "|" & rs!Street & "|" & rs!OldCodes & "|" & rs!NewCodes
        If k <> last Then
            If last <> "" Then out.Update
            out.AddNew
            For Each nm In Array("County", "CountyName", "City", "Zip", "Street", "LoNum", "Houses", "OldCodes", _
                    "NewCodes", "OldUse", "NewUse", "OldRate", "NewRate")
                out(nm) = rs(nm)
            Next
            last = k
        Else
            out!Houses = out!Houses & "; " & rs!Houses
        End If
        rs.MoveNext
    Loop
    If last <> "" Then out.Update
    out.Close
End Sub

'======================================================== the ship-to list

' Loads the ship-to list (.xlsx or .csv) into the ShipTos table. The list is
' kept: a later list adds new ship-tos and updates the ones it has, so a later
' list only needs the new ones. A ship-to whose address changed loses its
' typed map code.
Public Function LoadShipToFile(ByVal path As String) As Boolean
    Dim rs As DAO.Recordset, v As Variant, col As Object, head As Long, r As Long, nm As Variant, missing As String
    Dim acct As String, shipTo As String, before As String, isNew As Boolean
    Dim added As Long, changed As Long, same As Long, moved As Long
    On Error GoTo Fail
    If LCase$(Right$(path, 4)) = ".csv" Then v = ReadCsv(path) Else v = ReadSheet(path)

    ' the header row: the first of the top ten rows naming City and Address 1
    Do
        head = head + 1
        If head > 10 Or head > UBound(v, 1) Then Halt "Couldn't find the column names in that file. It needs at " & _
            "least Acct #, Ship-To #, Address 1, Address 2 and City. Nothing changed."
        Set col = Headers(v, head)
    Loop Until col.Exists("city") And col.Exists("address1")
    For Each nm In Array("Acct #", "Ship-To #", "Address 1", "Address 2", "City")
        If Not col.Exists(HeaderKey(nm)) Then missing = missing & ", " & nm
    Next
    If missing <> "" Then Halt "That list is missing " & Mid$(missing, 3) & ". Nothing changed."

    Set rs = CurrentDb.OpenRecordset("ShipTos", dbOpenTable)
    rs.Index = "PrimaryKey"
    For r = head + 1 To UBound(v, 1)
        acct = CellText(v(r, col("acct")))
        shipTo = CellText(v(r, col("shipto")))
        If acct & shipTo <> "" Then
            rs.Seek "=", acct, shipTo
            isNew = rs.NoMatch
            If isNew Then
                rs.AddNew
                SetFields rs, "AcctNo", acct, "ShipToNo", shipTo, "FirstSeen", Now
            Else
                rs.Edit
                before = UCase$(rs!Address1 & "|" & rs!Address2 & "|" & rs!City)
            End If
            For Each nm In Array("CustomerName", "ShipToName", "Address1", "Address2", "City", "State", "County", _
                    "TaxExemption", "ProductTypes", "CustomerStatus", "ShipToStatus")
                If col.Exists(LCase$(nm)) Then rs(nm) = Left$(CellText(v(r, col(LCase$(nm)))), rs(nm).Size) Else rs(nm) = ""
            Next
            If col.Exists("tax") Then rs!Tax = RateValue(v(r, col("tax"))) Else rs!Tax = Null
            rs!LastSeen = Now
            If isNew Then
                added = added + 1
            ElseIf before = UCase$(rs!Address1 & "|" & rs!Address2 & "|" & rs!City) Then
                same = same + 1
            Else
                changed = changed + 1
                If rs!PinnedCode & "" <> "" Then moved = moved + 1
                rs!PinnedCode = Null
                rs!PinnedOn = Null
            End If
            rs.Update
        End If
    Next
    rs.Close
    gLastMessage = "Loaded the ship-to list: " & Plural(added, "new ship-to", "new ship-tos") & ", " & _
        Num(changed) & " with a changed address, " & Num(same) & " already here and the same."
    If moved > 0 Then gLastMessage = gLastMessage & " " & Plural(moved, "ship-to's", "ship-tos'") & _
        " typed map code was cleared because the address changed."
    If Not col.Exists("tax") Then gLastMessage = gLastMessage & " The list has no Tax column, so rates can't be compared."
    LoadShipToFile = True
    Exit Function
Fail:
    SayStopped "Loading the list stopped", Err.Number, Err.Description
End Function

' Matches every ship-to against this quarter and last quarter and sorts each
' into Fix (the rate in the system isn't the state's), Map (couldn't be placed
' for sure; look it up and type the code), OK, or Skipped (inactive, or not in
' Missouri). False if there's no list or no quarter yet.
Public Function CheckShipTos() As Boolean
    Dim rs As DAO.Recordset, qNew As Quarter, qOld As Quarter, q As String, done As Long, total As Long, k As Variant
    q = NowQuarter()
    total = DCount("*", "ShipTos")
    If q = "" Or total = 0 Then Exit Function
    OpenQuarter qNew, q
    If LastQuarter() <> "" Then OpenQuarter qOld, LastQuarter()
    Set rs = CurrentDb.OpenRecordset("ShipTos", dbOpenTable)
    Do Until rs.EOF
        rs.Edit
        CheckOne rs, qNew, qOld, Format$(DateSerial(Left$(q, 4), Mid$(q, 5, 2), Right$(q, 2)), "mmm d")
        rs.Update
        rs.MoveNext
        done = done + 1
        If done Mod 200 = 0 Then Progress "Checking the ship-tos", done / total
    Loop
    rs.Close
    qNew.db.Close
    If Not qOld.db Is Nothing Then qOld.db.Close

    ' this quarter's results go in the history
    CurrentDb.Execute "DELETE FROM Checks WHERE Quarter='" & q & "'", dbFailOnError
    CurrentDb.Execute "INSERT INTO Checks (Quarter, CheckedOn, AcctNo, ShipToNo, Code, How, UseRate, Tax, Result, Why) " & _
        "SELECT '" & q & "', CheckedOn, AcctNo, ShipToNo, CodeNow, HowNow, UseNow, Tax, Result, Why " & _
        "FROM ShipTos WHERE Result<>'Skipped'", dbFailOnError
    For Each k In Array("Fix", "Map", "OK", "Skipped")
        PutValue CurrentDb, "Setting", "ShipTo" & k, DCount("*", "ShipTos", "Result='" & k & "'")
    Next
    PutValue CurrentDb, "Setting", "ShipToByCounty", _
        DCount("*", "ShipTos", "WhereNow='county' AND HowNow<>'PINNED' AND Result IN ('OK','Fix')")
    PutValue CurrentDb, "Setting", "ShipToCheckedFor", q
    CheckShipTos = True
End Function

Private Sub OpenQuarter(q As Quarter, ByVal nm As String)
    Set q.db = DBEngine.OpenDatabase(QuarterFile(nm), False, True)
    Set q.useRate = RateMap(q.db, "UseRate")
    Set q.salesRate = RateMap(q.db, "SalesRate")
    OpenCursor q.byCity, q.db, "idxCity", "CityKey", "NameKey"
    OpenCursor q.byCounty, q.db, "idxCounty", "County", "NameKey"
End Sub

' One ship-to: where it is, the state's use rate there, and what to do.
Private Sub CheckOne(rs As DAO.Recordset, qNew As Quarter, qOld As Quarter, ByVal started As String)
    Dim p As Place, was As Place, pinned As String, result As String, why As String, useNow As Variant, useLast As Variant
    useNow = Null
    useLast = Null
    pinned = rs!PinnedCode & ""
    If UCase$(rs!CustomerStatus & "") = "INACTIVE" Or UCase$(rs!ShipToStatus & "") = "INACTIVE" Then
        result = "Skipped": why = "inactive"
    ElseIf InStr("||MO|MISSOURI|", "|" & UCase$(rs!State & "") & "|") = 0 Then
        result = "Skipped": why = "not a Missouri address"
    Else
        p = PlaceShipTo(rs, qNew)
        ' the county's code counts against a typed one when the county's was the typed one last quarter
        If pinned <> "" And p.near <> "" And p.near <> pinned And Not qOld.db Is Nothing Then
            If PlaceShipTo(rs, qOld).near = pinned Then p.code = p.near
        End If
        If pinned <> "" And p.code <> "" And p.code <> pinned Then
            result = "Map": why = "you typed " & pinned & ", but the state's file now puts it in " & p.code
        Else
            If pinned <> "" Then p.code = pinned: p.how = "PINNED": p.used = "typed"
            useNow = RateOf(qNew.useRate, p.code)
            If p.code = "" Then
                result = "Map": why = p.note
            ElseIf IsNull(useNow) Then
                result = "Map": why = "the state's rate file has no use rate for " & p.code
            End If
        End If
    End If
    If result = "" Then
        If Not qOld.db Is Nothing Then
            If pinned <> "" Then was.code = pinned Else was = PlaceShipTo(rs, qOld)
            useLast = RateOf(qOld.useRate, was.code)
        End If
        result = "Fix"
        If IsNull(rs!Tax) Then
            why = "no rate set up"
            If rs!TaxExemption & "" <> "" Then result = "OK": why = "exempt, no rate set up"
        ElseIf SameRate(rs!Tax, useNow) Then
            result = "OK"
        ElseIf SameRate(rs!Tax, RateOf(qNew.salesRate, p.code)) Then
            why = "has the sales rate, not the use rate"
        ElseIf SameRate(rs!Tax, useLast) Then
            why = "new rate on " & started
            If was.code <> p.code Then why = "moved from " & was.code & " to " & p.code & " on " & started
        Else
            why = "doesn't match the state's rate"
        End If
    End If
    SetFields rs, "Result", result, "Why", Left$(why, 255), "CodeNow", p.code, "HowNow", p.how, "WhereNow", p.where, _
        "LineNow", p.used, "UseNow", useNow, "CodeLast", was.code, "UseLast", useLast, _
        "Exempt", IIf(rs!TaxExemption & "" <> "", "Yes", ""), "CheckedOn", Now
    If pinned <> "" And IsNull(rs!PinnedOn) Then rs!PinnedOn = Now
End Sub

Private Function SameRate(ByVal a As Variant, ByVal b As Variant) As Boolean
    SameRate = Nz(Abs(a - b) < 0.000001, False)
End Function

'====================================================== placing an address

' Both address lines, Address 2 first (it usually holds the street, but
' people use either). If they place on different codes, or neither places, it
' goes to the map; code comes back "" and note says why.
Private Function PlaceShipTo(rs As DAO.Recordset, q As Quarter) As Place
    Dim two As Place, one As Place, p As Place, code2 As String, code1 As String
    two = PlaceLine(rs!Address2 & "", rs!City & "", rs!County & "", q)
    one = PlaceLine(rs!Address1 & "", rs!City & "", rs!County & "", q)
    two.used = "Address 2"
    one.used = "Address 1"
    code2 = two.code & two.near       ' a line has one or the other
    code1 = one.code & one.near
    If code2 <> "" And code1 <> "" And code2 <> code1 Then
        p.how = "MIXED"
        p.note = "Address 2 is in " & code2 & " but Address 1 is in " & code1
    ElseIf two.code <> "" Then
        p = two
        If one.code <> "" Then p.used = "both"
    ElseIf one.code <> "" Then
        p = one
    Else
        p = two
        If two.how = "" Or (one.how = "MIXED" And two.how <> "MIXED") Then p = one
        If p.how = "" Then p.how = "NONE": p.note = "no address"
        p.used = ""
    End If
    PlaceShipTo = p
End Function

' One address line: the street within the mail city (the state's City Name is
' the postal city). When it isn't placed there, the list's county can back up
' the city's street, but never places the address by itself: the same street
' elsewhere in the county can be another town's. Only EXACT and CLOSE count as
' placed; anything else comes back with no code.
Private Function PlaceLine(ByVal line As String, ByVal city As String, ByVal county As String, q As Quarter) As Place
    Dim a As Address, reads As Collection, p As Place, c As Place, cc As String
    If Trim$(line) = "" Then Exit Function
    a = SplitAddress(line)
    p.how = "NONE"
    p.note = "no street on that line"
    If a.street <> "" Then
        Set reads = Readings(a.street)
        p = MatchRows(q.byCity, CityKeyOf(city), a, reads, county)
        If p.how <> "NONE" Then p.where = "city"
        cc = CountyCodeOf(county)
        If cc <> "" And (p.how = "NONE" Or p.how = "STREET") Then
            c = MatchRows(q.byCounty, cc, a, reads, county)
            c.where = "county"
            If p.how = "NONE" Then
                If c.code <> "" Then
                    c.note = "not in the state's file under that city; the county has that street in " & c.code
                    If c.how <> "STREET" Then c.near = c.code
                    c.how = "MIXED"
                    c.code = ""
                End If
                If c.how <> "NONE" Then p = c
            ElseIf c.how <> "NONE" And c.code <> p.code Then
                ' right street, but the house isn't there: a house the file doesn't
                ' have yet, or a city name that's another town's. The county has to agree
                p.note = "that street under that city is " & p.code & ", but the county's rows say " & _
                    IIf(c.code = "", "more than one code", c.code)
                p.how = "MIXED"
                p.code = ""
                p.where = "county"
            ElseIf c.how = "EXACT" Or c.how = "CLOSE" Then
                p = c
            End If
        End If
    End If
    If p.code <> "" And Not CountyAgrees(county, p.code) Then
        p.note = "the list says " & county & ", but the state's row is in " & CountyName(p.code) & " (" & p.code & ")"
        p.how = "MIXED"
    End If
    If p.how <> "EXACT" And p.how <> "CLOSE" Then p.code = ""
    PlaceLine = p
End Function

' The address against the rows filed under one city or county: the street as
' written (EXACT), then a word left off or spelled another way (CLOSE), then
' the right street with a number the state doesn't list (STREET). MIXED when
' the rows disagree.
Private Function MatchRows(cur As Cursor, ByVal key As String, a As Address, reads As Collection, _
        ByVal county As String) As Place
    Dim rows() As Row, hits() As Row, n As Long, nHit As Long, i As Long, rd As Variant, tried As String
    Dim p As Place, exact As Variant, onStreet As Boolean, streetCodes As String
    ReDim rows(0 To 100)
    For Each rd In reads
        If InStr(tried, "|" & rd(1) & "|") = 0 Then ReadRows cur, key, rd(1), rows, n
        tried = tried & "|" & rd(1) & "|"
    Next
    ReDim hits(0 To n)
    For Each exact In Array(True, False)
        nHit = 0
        For i = 0 To n - 1
            If exact Then onStreet = (rows(i).full = a.street) Else onStreet = Fits(rows(i), reads)
            If onStreet Then
                If Not exact Then AddTo streetCodes, rows(i).code
                If HasHouse(rows(i), a) Then hits(nHit) = rows(i): nHit = nHit + 1
            End If
        Next
        p.code = CodesOf(hits, nHit, county)
        If InStr(p.code, ",") > 0 Then
            p.how = "MIXED"
            p.note = IIf(exact, "the state's file has more than one code here: ", _
                "more than one street fits what was written: ") & p.code
            p.code = ""
        ElseIf p.code <> "" Then
            p.how = IIf(exact, "EXACT", "CLOSE")
        End If
        If p.how <> "" Then MatchRows = p: Exit Function
    Next
    p.how = "NONE"
    If streetCodes = "" Then
        p.note = "street not found there"
    ElseIf a.num = "" Then
        p.note = "no house number on that line"
    ElseIf InStr(streetCodes, ",") > 0 Then
        p.note = "the street is there, but not that house number"
    Else
        p.how = "STREET"
        p.code = streetCodes
        p.note = "that house number isn't in the state's file; the rest of the street is " & p.code
    End If
    MatchRows = p
End Function

' The codes the rows that hit come down to. The state lists wide ranges, then
' the houses inside them that have a different code, so a narrower row on the
' same street beats a wider one, but only in the same place: another town can
' have the same street and house number. When rows still disagree, the
' list's county decides, if that leaves one.
Private Function CodesOf(hits() As Row, ByVal n As Long, ByVal county As String) As String
    Dim i As Long, j As Long, keep As Boolean, inCounty As String
    For i = 0 To n - 1
        keep = True
        For j = 0 To n - 1
            If hits(j).full = hits(i).full And hits(j).hi - hits(j).lo < hits(i).hi - hits(i).lo Then
                If SamePlace(hits(i), hits(j)) Then keep = False
            End If
        Next
        If keep Then
            AddTo CodesOf, hits(i).code
            If county <> "" And CountyAgrees(county, hits(i).code) Then AddTo inCounty, hits(i).code
        End If
    Next
    If InStr(CodesOf, ",") > 0 And inCounty <> "" And InStr(inCounty, ",") = 0 Then CodesOf = inCounty
End Function

' The same zip, or the same mail city and the same town (the code's first
' nine characters, town and county).
Private Function SamePlace(a As Row, b As Row) As Boolean
    SamePlace = (a.zip = b.zip) Or (Left$(a.code, 9) = Left$(b.code, 9) And CityKeyOf(a.city) = CityKeyOf(b.city))
End Function

' '1234 N Main St Ste 5' -> number '1234', street 'N MAIN ST'.
Private Function SplitAddress(ByVal line As String) As Address
    Dim a As Address, t As String
    t = Tokens(line)
    If t Like "#*" Then
        a.num = Split(t, " ")(0)
        a.n = Val(a.num)
        t = Mid$(t, Len(a.num) + 2)
        If t & " " Like "1 2 *" Then t = Mid$(t, 5)   ' '123 1/2 Main': the half became the words 1 and 2
    End If
    a.street = Canon(CutUnit(t))
    SplitAddress = a
End Function

' Every sensible way to split a street into (direction before, name, suffix,
' direction after). 'Henley Lake' may be a name or 'Henley' plus Lake.
Private Function Readings(ByVal street As String) As Collection
    Dim t() As String, i As Long, k As Long, a As Long, z As Long, pre As String, suf As String, post As String
    Dim nm As String, ok As Boolean
    Set Readings = New Collection
    t = Split(street, " ")
    For i = 0 To 7
        a = 0: z = UBound(t)
        pre = "": suf = "": post = "": ok = True
        If i And 1 Then
            ok = a < z And mDir.Exists(t(a))
            If ok Then pre = t(a): a = a + 1
        End If
        If ok And (i And 2) > 0 Then
            ok = a < z And mDir.Exists(t(z))
            If ok Then post = t(z): z = z - 1
        End If
        If ok And (i And 4) > 0 Then
            ok = a < z And mSuffix.Exists(t(z)) And Not (z - a = 1 And InStr("|HWY|CR|FR|I|", "|" & t(a) & "|") > 0)
            If ok Then suf = t(z): z = z - 1
        End If
        If ok Then
            nm = t(a)
            For k = a + 1 To z
                nm = nm & " " & t(k)
            Next
            Readings.Add Array(pre, nm, suf, post)
        End If
    Next
End Function

' Does a reading name the same street as the row, with nothing it says
' contradicting the row? A direction or suffix left out is fine.
Private Function Fits(r As Row, reads As Collection) As Boolean
    Dim rd As Variant
    For Each rd In reads
        If rd(1) = r.nm And (rd(2) = "" Or rd(2) = r.suf) Then
            If rd(0) & rd(3) = "" Or r.pre & r.post = "" Then Fits = True
            If rd(0) <> "" And (rd(0) = r.pre Or rd(0) = r.post) Then Fits = True
            If rd(3) <> "" And (rd(3) = r.pre Or rd(3) = r.post) Then Fits = True
        End If
    Next
End Function

' Is the house number in the row's range, on the right side of the street?
Private Function HasHouse(r As Row, a As Address) As Boolean
    If a.num = "" Then Exit Function
    If r.lettered Then
        HasHouse = (a.num = r.loTxt Or a.num = r.hiTxt)
    Else
        HasHouse = a.n >= r.lo And a.n <= r.hi And (r.side = "B" Or (a.n / 2 = Int(a.n / 2)) = (r.side = "E"))
    End If
End Function

' Opens a quarter's Boundary table on an index, whose two fields are k1 and k2.
Private Sub OpenCursor(cur As Cursor, db As DAO.Database, ByVal idx As String, ByVal k1 As String, ByVal k2 As String)
    Dim nm As Variant, i As Long
    Set cur.rs = db.OpenRecordset("Boundary", dbOpenTable)
    cur.rs.Index = idx
    Set cur.k1 = cur.rs(k1)
    Set cur.k2 = cur.rs(k2)
    ' ReadRows reads these by number, in this order
    For Each nm In Array("Lo", "Hi", "LoTxt", "HiTxt", "Side", "PreKey", "NameKey", "SufKey", "PostKey", "FullKey", _
            "Street", "City", "Zip", "JCode")
        Set cur.f(i) = cur.rs(nm)
        i = i + 1
    Next
End Sub

' Adds the rows filed under two keys to the list, and leaves the table on the
' row after them.
Private Sub ReadRows(cur As Cursor, ByVal k1 As String, ByVal k2 As String, rows() As Row, n As Long)
    cur.rs.Seek "=", k1, k2
    If cur.rs.NoMatch Then Exit Sub
    Do Until cur.rs.EOF
        If cur.k1.Value <> k1 Or cur.k2.Value <> k2 Then Exit Do
        If n > UBound(rows) Then ReDim Preserve rows(0 To 2 * n)
        With rows(n)
            .lettered = IsNull(cur.f(0).Value)
            If .lettered Then .lo = 0: .hi = 0 Else .lo = cur.f(0).Value: .hi = cur.f(1).Value
            .loTxt = cur.f(2).Value & ""
            .hiTxt = cur.f(3).Value & ""
            .side = cur.f(4).Value
            .pre = cur.f(5).Value
            .nm = cur.f(6).Value
            .suf = cur.f(7).Value
            .post = cur.f(8).Value
            .full = cur.f(9).Value
            .street = cur.f(10).Value
            .city = cur.f(11).Value
            .zip = cur.f(12).Value
            .code = cur.f(13).Value
        End With
        n = n + 1
        cur.rs.MoveNext
    Loop
End Sub

'=============================================== the street spelling rules

' The word lists, read once.
Private Sub LoadWords()
    Dim s As String, w As Variant, nm As String
    Set mDir = NewMap("N N|S S|E E|W W|NE NE|NW NW|SE SE|SW SW")
    s = "NORTH N|SOUTH S|EAST E|WEST W|NORTHEAST NE|NORTHWEST NW|SOUTHEAST SE|SOUTHWEST SW|"
    s = s & "ALLEY ALY|ALLEE ALY|ALLY ALY|ANNEX ANX|ANEX ANX|ARCADE ARC|AVENUE AVE|AV AVE|AVEN AVE|"
    s = s & "AVENU AVE|AVN AVE|AVNUE AVE|BAYOU BYU|BEACH BCH|BEND BND|BLUFF BLF|BLUF BLF|BOTTOM BTM|"
    s = s & "BOULEVARD BLVD|BOUL BLVD|BOULV BLVD|BRANCH BR|BRIDGE BRG|BROOK BRK|BYPASS BYP|CAMP CP|"
    s = s & "CANYON CYN|CAPE CPE|CAUSEWAY CSWY|CENTER CTR|CENTRE CTR|CENT CTR|CNTR CTR|CNTER CTR|"
    s = s & "CIRCLE CIR|CIRC CIR|CIRCL CIR|CRCL CIR|CRCLE CIR|CLIFF CLF|CLUB CLB|COMMON CMN|CORNER COR|"
    s = s & "CORNERS CORS|COURSE CRSE|COURT CT|CRT CT|COVE CV|CREEK CRK|CRESCENT CRES|CREST CRST|"
    s = s & "CROSSING XING|CRSSNG XING|CROSSROAD XRD|CURVE CURV|DALE DL|DAM DM|DIVIDE DV|DRIVE DR|"
    s = s & "DRIV DR|DRV DR|ESTATE EST|ESTATES EST|ESTS EST|EXPRESSWAY EXPY|EXPR EXPY|EXPRESS EXPY|"
    s = s & "EXPW EXPY|EXTENSION EXT|EXTN EXT|EXTNSN EXT|FALLS FLS|FERRY FRY|FIELD FLD|FIELDS FLDS|"
    s = s & "FLAT FLT|FOREST FRST|FORGE FRG|FORK FRK|FORT FT|FREEWAY FWY|GARDEN GDN|GARDENS GDNS|"
    s = s & "GATEWAY GTWY|GLEN GLN|GREEN GRN|GROVE GRV|HARBOR HBR|HAVEN HVN|HEIGHTS HTS|HEIGHT HTS|"
    s = s & "HT HTS|HIGHWAY HWY|HIGHWY HWY|HIWAY HWY|HIWY HWY|HWAY HWY|HILL HL|HILLS HLS|HOLLOW HOLW|"
    s = s & "HOLLOWS HOLW|HLLW HOLW|INLET INLT|ISLAND IS|JUNCTION JCT|JCTION JCT|KNOLL KNL|LAKE LK|"
    s = s & "LAKES LKS|LANDING LNDG|LNDNG LNDG|LANE LN|MANOR MNR|MEADOW MDW|MEADOWS MDWS|MILL ML|"
    s = s & "MILLS MLS|MOUNT MT|MOUNTAIN MTN|ORCHARD ORCH|PARKS PARK|PARKWAY PKWY|PARKWY PKWY|"
    s = s & "PKWAY PKWY|PKY PKWY|PINE PNE|PINES PNES|PLACE PL|PLAIN PLN|PLAINS PLNS|PLAZA PLZ|PLZA PLZ|"
    s = s & "POINT PT|POINTS PTS|PORT PRT|PRAIRIE PR|RANCH RNCH|RIDGE RDG|RDGE RDG|RIVER RIV|ROAD RD|"
    s = s & "ROUTE RTE|RT RTE|SHORE SHR|SHORES SHRS|SPRING SPG|SPRINGS SPGS|SQUARE SQ|SQR SQ|SQU SQ|"
    s = s & "STATION STA|STREET ST|STR ST|STRT ST|SUMMIT SMT|TERRACE TER|TERR TER|TRACE TRCE|TRACK TRAK|"
    s = s & "TRAFFICWAY TRFY|TRAIL TRL|TRAILS TRL|TRLS TRL|TUNNEL TUNL|TURNPIKE TPKE|VALLEY VLY|VIEW VW|"
    s = s & "VILLAGE VLG|VILLE VL|VISTA VIS|WELL WL|WELLS WLS|SAINT ST|INTERSTATE I|IH I|COUNTY CO|"
    s = s & "BUSINESS BUS|PRIVATE PVT|MISSOURI MO"
    Set mWords = NewMap(s)
    ' the short spellings are the street suffixes, and these besides
    Set mSuffix = NewMap("LOOP LOOP|MALL MALL|OVAL OVAL|PASS PASS|PATH PATH|PIKE PIKE|ROW ROW|RUN RUN|SPUR SPUR|" & _
        "WALK WALK|WAY WAY")
    For Each w In mWords.Items
        If Not mDir.Exists(w) And InStr("|I|CO|BUS|PVT|MO|", "|" & w & "|") = 0 Then mSuffix(w) = w
    Next
    Set mUnit = NewMap("")
    For Each w In Split("# APARTMENT APT BLDG BSMT BUILDING DEPT FL FLOOR FRNT LBBY LOT LOWR NO OFC OFFICE REAR RM " & _
            "ROOM SPACE SPC STE SUITE TRAILER TRLR UNIT UPPR", " ")
        mUnit(w) = w
    Next
    Set mCityWords = NewMap("SAINT ST|SAINTE STE|MOUNT MT|FORT FT")
    Set mCountyWords = NewMap("SAINT ST|SAINTE STE|COUNTY |CO |CNTY ")

    ' The county codes as the DOR writes them. Ste. Genevieve is 193 there and
    ' 186 at the Census Bureau, so both are here; the later one is the DOR's.
    s = "001 Adair|003 Andrew|005 Atchison|007 Audrain|009 Barry|011 Barton|013 Bates|015 Benton|"
    s = s & "017 Bollinger|019 Boone|021 Buchanan|023 Butler|025 Caldwell|027 Callaway|029 Camden|"
    s = s & "031 Cape Girardeau|033 Carroll|035 Carter|037 Cass|039 Cedar|041 Chariton|043 Christian|"
    s = s & "045 Clark|047 Clay|049 Clinton|051 Cole|053 Cooper|055 Crawford|057 Dade|059 Dallas|"
    s = s & "061 Daviess|063 DeKalb|065 Dent|067 Douglas|069 Dunklin|071 Franklin|073 Gasconade|"
    s = s & "075 Gentry|077 Greene|079 Grundy|081 Harrison|083 Henry|085 Hickory|087 Holt|089 Howard|"
    s = s & "091 Howell|093 Iron|095 Jackson|097 Jasper|099 Jefferson|101 Johnson|103 Knox|105 Laclede|"
    s = s & "107 Lafayette|109 Lawrence|111 Lewis|113 Lincoln|115 Linn|117 Livingston|119 McDonald|"
    s = s & "121 Macon|123 Madison|125 Maries|127 Marion|129 Mercer|131 Miller|133 Mississippi|"
    s = s & "135 Moniteau|137 Monroe|139 Montgomery|141 Morgan|143 New Madrid|145 Newton|147 Nodaway|"
    s = s & "149 Oregon|151 Osage|153 Ozark|155 Pemiscot|157 Perry|159 Pettis|161 Phelps|163 Pike|"
    s = s & "165 Platte|167 Polk|169 Pulaski|171 Putnam|173 Ralls|175 Randolph|177 Ray|179 Reynolds|"
    s = s & "181 Ripley|183 St. Charles|185 St. Clair|186 Ste. Genevieve|187 St. Francois|189 St. Louis|"
    s = s & "193 Ste. Genevieve|195 Saline|197 Schuyler|199 Scotland|201 Scott|203 Shannon|205 Shelby|"
    s = s & "207 Stoddard|209 Stone|211 Sullivan|213 Taney|215 Texas|217 Vernon|219 Warren|"
    s = s & "221 Washington|223 Wayne|225 Webster|227 Worth|229 Wright|510 St. Louis City"
    Set mCountyName = NewMap("")
    Set mCountyCode = NewMap("STGENEVIEVE 193")
    For Each w In Split(s, "|")
        nm = Mid$(w, 5) & IIf(w Like "*City", "", " County")
        mCountyName(Left$(w, 3)) = nm
        mCountyCode(Squeeze(nm, mCountyWords)) = Left$(w, 3)
    Next
End Sub

' Uppercase, periods and apostrophes dropped, anything else that isn't a
' letter, digit or # a space, and each word to its standard spelling. The
' words come back joined by single spaces.
Private Function CleanWords(ByVal text As String, swap As Object) As String
    Dim i As Long, w As Variant
    text = Replace(Replace(UCase$(text), ".", ""), "'", "")
    For i = 1 To Len(text)
        If Not Mid$(text, i, 1) Like "[A-Z0-9#]" Then Mid$(text, i, 1) = " "
    Next
    For Each w In Split(Replace(text, "#", " # "), " ")
        If swap.Exists(w) Then w = swap(w)
        If w <> "" Then CleanWords = CleanWords & " " & w
    Next
    CleanWords = Mid$(CleanWords, 2)
End Function

Private Function Squeeze(ByVal text As String, swap As Object) As String
    Squeeze = Replace(Replace(CleanWords(text, swap), " ", ""), "#", "")
End Function

Private Function Tokens(ByVal text As String) As String
    If mWords Is Nothing Then LoadWords
    Tokens = CleanWords(text, mWords)
End Function

' The postal city, standardized so the state's different spellings match:
' SAINT LOUIS = ST. LOUIS, O'FALLON = O FALLON.
Public Function CityKeyOf(ByVal city As String) As String
    If mWords Is Nothing Then LoadWords
    CityKeyOf = Squeeze(city, mCityWords)
End Function

' The list's county -> the DOR's three-digit county code; "" if unknown.
Private Function CountyCodeOf(ByVal county As String) As String
    Dim k As String
    If mWords Is Nothing Then LoadWords
    k = Squeeze(county, mCountyWords)
    If k Like "#" Or k Like "##" Or k Like "###" Then CountyCodeOf = Right$("00" & k, 3): Exit Function
    If mCountyCode.Exists(k) Then CountyCodeOf = mCountyCode(k)
End Function

' Does the list's county fit a code? A county name that can't be read passes,
' and a plain "St. Louis" passes for the city or the county.
Private Function CountyAgrees(ByVal county As String, ByVal code As String) As Boolean
    Dim cc As String
    cc = CountyCodeOf(county)
    CountyAgrees = cc = "" Or cc = Mid$(code, 7, 3) Or _
        (Mid$(code, 7, 3) = "510" And Squeeze(county, mCountyWords) = "STLOUIS" And Not UCase$(county) Like "* C*")
End Function

Private Function CountyName(ByVal code As String) As String
    If mWords Is Nothing Then LoadWords
    CountyName = "County " & Mid$(code, 7, 3)
    If mCountyName.Exists(Mid$(code, 7, 3)) Then CountyName = mCountyName(Mid$(code, 7, 3))
End Function

' A highway id: a number (50, 13A) or one to three letters (K, CC, AB).
Private Function IsRouteId(ByVal w As String) As Boolean
    If w Like "#*" Then
        IsRouteId = Not w Like "*[!A-Z0-9]*"
    ElseIf w <> "" And Len(w) <= 3 And Not w Like "*[!A-Z]*" Then
        IsRouteId = Not (mSuffix.Exists(w) Or mDir.Exists(w))
    End If
End Function

' STATE HWY K, ROUTE K, MO 13, US HWY 61, US 61 -> HWY <id>; CO RD 12 -> CR 12; FARM RD 12 -> FR 12.
Private Function Canon(ByVal street As String) As String
    Dim t() As String, i As Long, two As String, out As String
    t = Split(street & "  ", " ")   ' two blanks at the end, to look ahead into
    Do While i < UBound(t) - 1
        two = t(i) & " " & t(i + 1)
        If (two Like "STATE *" Or two Like "MO *" Or two Like "US *") And _
                (two Like "* HWY" Or two Like "* RTE" Or two Like "* RD") And IsRouteId(t(i + 2)) Then
            out = out & " HWY " & t(i + 2)
            i = i + 3
        ElseIf (two = "CO RD" Or two = "FARM RD") And IsRouteId(t(i + 2)) Then
            out = out & IIf(two = "CO RD", " CR ", " FR ") & t(i + 2)
            i = i + 3
        ElseIf ((t(i) = "HWY" Or t(i) = "RTE") And IsRouteId(t(i + 1))) Or _
                ((t(i) = "MO" Or t(i) = "US") And t(i + 1) Like "#*" And IsRouteId(t(i + 1))) Then
            out = out & " HWY " & t(i + 1)
            i = i + 2
        Else
            out = out & " " & t(i)
            i = i + 1
        End If
    Loop
    Canon = Mid$(out, 2)
End Function

' Drop a unit (STE 5, LOT 4, REAR) and everything after it; never the first word.
Private Function CutUnit(ByVal street As String) As String
    Dim w As Variant
    For Each w In Split(street, " ")
        If CutUnit <> "" And mUnit.Exists(w) Then Exit For
        CutUnit = JoinWords(CutUnit, w)
    Next
End Function

' The state's four street fields -> "name|pre|suf|post|full", standardized.
Public Function StreetPieces(ByVal pre As String, ByVal nm As String, ByVal suf As String, ByVal post As String) As String
    pre = Split(Tokens(pre) & " ", " ")(0)
    suf = Split(Tokens(suf) & " ", " ")(0)
    post = Split(Tokens(post) & " ", " ")(0)
    nm = Canon(CutUnit(Tokens(nm)))
    StreetPieces = nm & "|" & pre & "|" & suf & "|" & post & "|" & Canon(JoinWords(pre, nm, suf, post))
End Function

Private Function JoinWords(ParamArray w() As Variant) As String
    Dim i As Long
    For i = 0 To UBound(w)
        If w(i) <> "" Then JoinWords = JoinWords & " " & w(i)
    Next
    JoinWords = Mid$(JoinWords, 2)
End Function

'========================================================= the data folder

' Where the quarters' files live: a folder on this PC's own drive, never the
' server. %LOCALAPPDATA% and the like are filled in.
Private Function DataFolder() As String
    Dim p() As String, i As Long
    p = Split(GetOpt("DataFolder"), "%")
    For i = 1 To UBound(p) Step 2
        p(i) = Environ$(p(i))
    Next
    DataFolder = Join(p, "")
End Function

' "20261001" -> ...\Quarter 2026-10-01.accdb
Public Function QuarterFile(ByVal q As String) As String
    QuarterFile = DataFolder() & "\Quarter " & Left$(q, 4) & "-" & Mid$(q, 5, 2) & "-" & Right$(q, 2) & ".accdb"
End Function

' The quarters in the data folder, oldest first.
Private Function Quarters() As String()
    Dim f As String, all As String
    f = Dir$(DataFolder() & "\Quarter ????-??-??.accdb")
    Do While f <> ""
        AddTo all, Replace(Mid$(f, 9, 10), "-", "")
        f = Dir$()
    Loop
    Quarters = Split(all, ", ")
End Function

Public Function NowQuarter() As String
    Dim q() As String
    q = Quarters()
    If UBound(q) >= 0 Then NowQuarter = q(UBound(q))
End Function

Public Function LastQuarter() As String
    Dim q() As String
    q = Quarters()
    If UBound(q) >= 1 Then LastQuarter = q(UBound(q) - 1)
End Function

' Deletes a file if it's there; stops if it can't.
Private Sub KillFile(ByVal p As String)
    If Dir$(p) = "" Then Exit Sub
    On Error Resume Next
    Kill p
    On Error GoTo 0
    If Dir$(p) <> "" Then Halt "Couldn't delete " & p & ". Close Access, open it again and retry."
End Sub

'=========================================================== reading files

' The first sheet of an Excel file as a grid of values, row 1 first, with a
' blank row and column at the end. The hidden Excel is always closed.
Private Function ReadSheet(ByVal path As String) As Variant
    Dim xl As Object, wb As Object, why As String
    On Error GoTo Fail
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(path, 0, True)
    With wb.Worksheets(1).UsedRange
        ReadSheet = .Parent.Range("A1").Resize(.Row + .Rows.Count, .Column + .Columns.Count).Value2
    End With
CloseIt:
    On Error Resume Next
    wb.Close False
    xl.Quit
    On Error GoTo 0
    If why <> "" Then Halt "Couldn't open " & Mid$(path, InStrRev(path, "\") + 1) & " in Excel: " & why & ". Nothing changed."
    Exit Function
Fail:
    why = Err.Description
    Resume CloseIt
End Function

' A CSV file as the same kind of grid, its text kept as written (Excel would
' turn 10-12 into a date).
Private Function ReadCsv(ByVal path As String) As Variant
    Dim f As Integer, s As String, lines() As String, grid() As Variant, v As Variant, r As Long, c As Long, wide As Long
    f = FreeFile
    Open path For Binary Access Read Shared As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f
    If s = "" Then Halt "That file is empty. Nothing changed."
    lines = Split(Replace(NoMark(s), vbCr, ""), vbLf)
    For r = 0 To UBound(lines)
        c = UBound(Split(lines(r), ","))
        If c > wide Then wide = c
    Next
    ReDim grid(1 To UBound(lines) + 1, 1 To wide + 1)
    For r = 0 To UBound(lines)
        c = 0
        For Each v In SplitCsv(lines(r))
            c = c + 1
            grid(r + 1, c) = v
        Next
    Next
    ReadCsv = grid
End Function

' One CSV line's fields. Between quotes a comma is text, and two quotes in a
' row are one.
Private Function SplitCsv(ByVal s As String) As String()
    Dim q() As String, i As Long
    q = Split(s, """")            ' the odd pieces are between quotes
    For i = 1 To UBound(q)
        If i Mod 2 = 1 Then
            q(i) = Replace(q(i), ",", vbNullChar)
        ElseIf q(i) = "" And i < UBound(q) Then
            q(i) = """"
        End If
    Next
    q = Split(Join(q, ""), ",")
    For i = 0 To UBound(q)
        q(i) = Replace(q(i), vbNullChar, ",")
    Next
    SplitCsv = q
End Function

' Some of the state's files start with the three bytes of a UTF-8 mark (Q3 2026 did); drop it.
Private Function NoMark(ByVal s As String) As String
    NoMark = s
    If Left$(s, 3) = Chr$(239) & Chr$(187) & Chr$(191) Then NoMark = Mid$(s, 4)
End Function

' The column names in one row of a grid -> their column numbers. The names
' are kept as HeaderKey writes them; of two the same, the first counts.
Private Function Headers(v As Variant, ByVal r As Long) As Object
    Dim c As Long
    Set Headers = NewMap("")
    For c = UBound(v, 2) To 1 Step -1
        Headers.Item(HeaderKey(CellText(v(r, c)))) = c
    Next
End Function

' A column name's letters and digits: "Ship-To #" -> "shipto"
Private Function HeaderKey(ByVal h As String) As String
    Dim i As Long
    For i = 1 To Len(h)
        If Mid$(h, i, 1) Like "[A-Za-z0-9]" Then HeaderKey = HeaderKey & LCase$(Mid$(h, i, 1))
    Next
End Function

' A cell as text: trimmed, and "" for empty, NULL or an error.
Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    CellText = Trim$(v & "")
    If UCase$(CellText) = "NULL" Then CellText = ""
End Function

' 0.08475, "0.08475", "8.475%" or 8.475 -> 0.08475. Empty -> Null.
Private Function RateValue(ByVal v As Variant) As Variant
    Dim s As String, x As Double
    RateValue = Null
    s = Replace(CellText(v), "%", "")
    If Not IsNumeric(s) Then Exit Function
    x = Val(s)
    If InStr(v, "%") > 0 Or x > 0.5 Then x = x / 100
    RateValue = Round(x, 6)
End Function

'========================================================= small functions

' A lookup table, from "key value|key value" ("" for an empty one).
Private Function NewMap(ByVal pairs As String) As Object
    Dim p As Variant
    Set NewMap = CreateObject("Scripting.Dictionary")
    For Each p In Split(pairs, "|")
        NewMap.Item(Split(p, " ")(0)) = Split(p, " ")(1)
    Next
End Function

' Puts an item in its place in a sorted list like "A, B, C", once.
Private Sub AddTo(list As String, ByVal item As String)
    Dim p As Variant, out As String, isIn As Boolean
    For Each p In Split(list, ", ")
        If p = item Then Exit Sub
        If item < p And Not isIn Then out = out & ", " & item: isIn = True
        out = out & ", " & p
    Next
    If Not isIn Then out = out & ", " & item
    list = Mid$(out, 3)
End Sub

Private Function IsDigits(ByVal s As String) As Boolean
    IsDigits = s <> "" And Len(s) < 10 And Not s Like "*[!0-9]*"
End Function

Private Function FolderOf(ByVal path As String) As String
    FolderOf = Left$(path, InStrRev(path, "\"))
End Function

' Sets a record's fields: name, value, name, value.
Private Sub SetFields(rs As DAO.Recordset, ParamArray kv() As Variant)
    Dim i As Long
    For i = 0 To UBound(kv) Step 2
        rs(kv(i)).Value = kv(i + 1)
    Next
End Sub

Private Function CountSql(db As DAO.Database, ByVal sql As String) As Long
    CountSql = db.OpenRecordset(sql, dbOpenSnapshot)(0).Value
End Function

Private Function GetOpt(ByVal k As String) As String
    GetOpt = Nz(DLookup("SettingValue", "Settings", "SettingName='" & k & "'"), "")
End Function

' A count saved in this quarter's file when the two were compared.
Private Function InfoGet(ByVal k As String) As String
    InfoGet = CurrentDb.OpenRecordset("SELECT InfoValue FROM [;DATABASE=" & QuarterFile(NowQuarter()) & "].Info " & _
        "WHERE InfoName='" & k & "'", dbOpenSnapshot)(0).Value
End Function

' Saves a value under its name in Settings, or in a quarter's Info table.
Private Sub PutValue(db As DAO.Database, ByVal kind As String, ByVal k As String, ByVal v As String)
    Dim tbl As String
    tbl = IIf(kind = "Info", "Info", "Settings")
    db.Execute "DELETE FROM " & tbl & " WHERE " & kind & "Name='" & k & "'", dbFailOnError
    db.Execute "INSERT INTO " & tbl & " (" & kind & "Name, " & kind & "Value) VALUES ('" & k & "','" & _
        Replace(v, "'", "''") & "')", dbFailOnError
End Sub

Private Function PickFile(ByVal title As String, ByVal what As String, ByVal pattern As String, _
        ByVal startIn As String) As String
    If gQuiet Then Exit Function
    With Application.FileDialog(3)
        .Title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add what, pattern
        If startIn <> "" Then .InitialFileName = startIn
        If .Show = -1 Then PickFile = .SelectedItems(1)
    End With
End Function

Private Sub Progress(ByVal what As String, ByVal part As Double)
    SysCmd acSysCmdInitMeter, what, 100
    SysCmd acSysCmdUpdateMeter, Int(100 * part)
    DoEvents
End Sub

Private Sub Say(ByVal msg As String, ByVal style As VbMsgBoxStyle)
    gLastMessage = msg
    If Not gQuiet Then MsgBox msg, style, APP_NAME
End Sub

' Stops what's running, with the message to show.
Private Sub Halt(ByVal msg As String)
    Err.Raise STOPPED, , msg
End Sub

Private Sub SayStopped(ByVal what As String, ByVal num As Long, ByVal why As String)
    TidyUp
    Say IIf(num = STOPPED, why, what & ": " & why & " (error " & num & ")"), vbExclamation
End Sub

Private Sub TidyUp()
    On Error Resume Next
    Close
    SysCmd acSysCmdRemoveMeter
    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False
End Sub
