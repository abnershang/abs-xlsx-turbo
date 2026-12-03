Attribute VB_Name = "AbsCommands"
Option Explicit

Private Const ADDIN_TITLE As String = "ABS XLSX Turbo"
Private Const NUMBER_GROUPED As String = "#,##0.0_);(#,##0.0)"
Private Const NUMBER_CURRENCY As String = "$#,##0.0_);($#,##0.0)"
Private Const NUMBER_PERCENT As String = "#0.0%_);(#0.0%)"
Private Const NUMBER_MULTIPLE As String = "#0.0""x"""
Private Const MAX_DECIMAL_CELLS As Double = 100000
Private Const MIN_ZOOM As Long = 10
Private Const MAX_ZOOM As Long = 400
Private Const ZOOM_STEP As Long = 5

Private Enum AbsCommand
    FormatFont
    AutoColorFont
    FormatFill
    FormatBorder
    FormatNumber
    FormatAlignment
    IncreaseDecimals
    DecreaseDecimals
    IncreaseZoom
    DecreaseZoom
    HideGridlines
End Enum

Public Sub Auto_Open()
    RegisterAbsKeys
End Sub

Public Sub Auto_Close()
    ResetAbsKeys
End Sub

Private Function AbsBindings() As Variant
    AbsBindings = Array(Array("t", "AbsFont"), Array("a", "AbsAutoFont"), _
        Array("v", "AbsFill"), _
        Array("r", "AbsBorder"), Array("n", "AbsNumber"), Array("m", "AbsAlign"), _
        Array(".", "AbsDecimalUp"), Array(",", "AbsDecimalDown"), _
        Array("k", "AbsZoomIn"), Array("l", "AbsZoomOut"), Array("z", "AbsHideGridlines"))
End Function

Public Sub RegisterAbsKeys()
    Dim binding As Variant
    Dim macroPrefix As String
    macroPrefix = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AbsCommands."
    For Each binding In AbsBindings()
        Application.OnKey "^+" & CStr(binding(0)), macroPrefix & CStr(binding(1))
    Next binding
End Sub

Public Sub ResetAbsKeys()
    Dim binding As Variant
    For Each binding In AbsBindings()
        Application.OnKey "^+" & CStr(binding(0))
    Next binding
End Sub

Public Sub RibbonHome(ByVal control As IRibbonControl)
    MsgBox "Select cells and use the ABS ribbon or these Control + Shift shortcuts:" & _
        vbCrLf & vbCrLf & _
        "T  Cycle font color" & vbCrLf & "A  Auto font color" & vbCrLf & _
        "V  Fill" & vbCrLf & _
        "R  Border" & vbCrLf & "N  Number format" & vbCrLf & _
        "M  Alignment" & vbCrLf & "Period  Increase decimal" & vbCrLf & _
        "Comma  Decrease decimal" & vbCrLf & "K  Zoom in" & vbCrLf & _
        "L  Zoom out" & vbCrLf & "Z  Hide gridlines", vbInformation, ADDIN_TITLE
End Sub

Public Sub RibbonFont(ByVal control As IRibbonControl)
    AbsFont
End Sub

Public Sub RibbonAutoFont(ByVal control As IRibbonControl)
    AbsAutoFont
End Sub

Public Sub RibbonFill(ByVal control As IRibbonControl)
    AbsFill
End Sub

Public Sub RibbonBorder(ByVal control As IRibbonControl)
    AbsBorder
End Sub

Public Sub RibbonNumber(ByVal control As IRibbonControl)
    AbsNumber
End Sub

Public Sub RibbonAlign(ByVal control As IRibbonControl)
    AbsAlign
End Sub

Public Sub RibbonDecimalUp(ByVal control As IRibbonControl)
    AbsDecimalUp
End Sub

Public Sub RibbonDecimalDown(ByVal control As IRibbonControl)
    AbsDecimalDown
End Sub

Public Sub RibbonZoomIn(ByVal control As IRibbonControl)
    AbsZoomIn
End Sub

Public Sub RibbonZoomOut(ByVal control As IRibbonControl)
    AbsZoomOut
End Sub

Public Sub RibbonHideGridlines(ByVal control As IRibbonControl)
    AbsHideGridlines
End Sub

Public Sub AbsFont()
    ApplyCommand FormatFont
End Sub

Public Sub AbsAutoFont()
    ApplyCommand AutoColorFont
End Sub

Public Sub AbsFill()
    ApplyCommand FormatFill
End Sub

Public Sub AbsBorder()
    ApplyCommand FormatBorder
End Sub

Public Sub AbsNumber()
    ApplyCommand FormatNumber
End Sub

Public Sub AbsAlign()
    ApplyCommand FormatAlignment
End Sub

Public Sub AbsDecimalUp()
    ApplyCommand IncreaseDecimals
End Sub

Public Sub AbsDecimalDown()
    ApplyCommand DecreaseDecimals
End Sub

Public Sub AbsZoomIn()
    ApplyCommand IncreaseZoom
End Sub

Public Sub AbsZoomOut()
    ApplyCommand DecreaseZoom
End Sub

Public Sub AbsHideGridlines()
    ApplyCommand HideGridlines
End Sub

Private Sub ApplyCommand(ByVal command As AbsCommand)
    On Error GoTo Failed
    Dim window As Window
    Select Case command
        Case IncreaseZoom, DecreaseZoom
            ChangeZoom command = IncreaseZoom
            Exit Sub
        Case HideGridlines
            Set window = Application.ActiveWindow
            If window Is Nothing Then Exit Sub
            If TypeOf window.ActiveSheet Is Excel.Worksheet Then window.DisplayGridlines = False
            Exit Sub
    End Select

    Dim currentSelection As Object
    Dim selected As Range
    Dim area As Range
    Set currentSelection = Application.Selection
    If Not TypeOf currentSelection Is Excel.Range Then
        MsgBox "Select worksheet cells to use this command.", vbInformation, ADDIN_TITLE
        Exit Sub
    End If
    Set selected = currentSelection

    If command = IncreaseDecimals Or command = DecreaseDecimals Then
        If selected.CountLarge > MAX_DECIMAL_CELLS Then
            MsgBox "Select 100,000 cells or fewer for decimal formatting.", vbInformation, ADDIN_TITLE
            Exit Sub
        End If
    End If

    For Each area In selected.Areas
        Select Case command
            Case FormatFont: CycleFont area
            Case AutoColorFont: ColorByContent area
            Case FormatFill: CycleFill area
            Case FormatBorder: CycleBorder area
            Case FormatNumber: CycleNumber area
            Case FormatAlignment: CycleAlignment area
            Case IncreaseDecimals: ChangeDecimals area, True
            Case DecreaseDecimals: ChangeDecimals area, False
        End Select
    Next area
    Exit Sub

Failed:
    MsgBox "Excel could not finish the command. " & Err.Description, vbExclamation, ADDIN_TITLE
End Sub

Private Sub CycleFont(ByVal area As Range)
    With area.Font
        Select Case .Color
            Case RGB(0, 0, 255): .Color = RGB(0, 128, 0)
            Case RGB(0, 128, 0): .Color = RGB(255, 0, 0)
            Case RGB(255, 0, 0): .Color = RGB(0, 0, 0)
            Case Else: .Color = RGB(0, 0, 255)
        End Select
    End With
End Sub

Private Sub ColorByContent(ByVal area As Range)
    Dim inputs As Range
    Dim formulas As Range
    Dim cell As Range

    ' SpecialCells raises error 1004 for no matches and can expand a single cell.
    If area.CountLarge = 1 Then
        If area.HasFormula Then
            Set formulas = area
        ElseIf Application.WorksheetFunction.IsNumber(area.Value2) Then
            Set inputs = area
        End If
    Else
        On Error Resume Next
        Set inputs = area.SpecialCells(xlCellTypeConstants, xlNumbers)
        Set formulas = area.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
    End If

    If Not inputs Is Nothing Then inputs.Font.Color = RGB(0, 0, 255)
    If formulas Is Nothing Then Exit Sub
    For Each cell In formulas.Cells
        cell.Font.Color = FormulaFontColor(cell.Formula)
    Next cell
End Sub

Private Function FormulaFontColor(ByVal formula As String) As Long
    Dim i As Long
    Dim ch As String
    Dim inText As Boolean
    Dim inSheetName As Boolean
    Dim brackets As Long
    Dim hasBook As Boolean
    Dim errorEnd As Long

    FormulaFontColor = RGB(0, 0, 0)
    ' Only a reference ending in ! counts. Ignore strings and structured references.
    For i = 1 To Len(formula)
        ch = Mid$(formula, i, 1)
        If inText Then
            If ch = """" Then inText = False
        ElseIf inSheetName Then
            If ch = "'" Then inSheetName = False
            If ch = "[" Then hasBook = True
        ElseIf brackets > 0 Then
            Select Case ch
                Case "'": i = i + 1
                Case "[": brackets = brackets + 1
                Case "]": brackets = brackets - 1
            End Select
        Else
            Select Case ch
                Case """": inText = True
                Case "'": inSheetName = True
                Case "["
                    brackets = 1
                    hasBook = True
                Case "#"
                    ' Error literals such as #REF! and #DIV/0! are not sheet links.
                    errorEnd = i + 1
                    Do While Mid$(formula, errorEnd, 1) Like "[A-Z0-9/]"
                        errorEnd = errorEnd + 1
                    Loop
                    If Mid$(formula, errorEnd, 1) = "!" Then i = errorEnd
                Case "!"
                    If hasBook Then
                        FormulaFontColor = RGB(255, 0, 0)
                        Exit Function
                    End If
                    FormulaFontColor = RGB(0, 128, 0)
                Case " ", "+", "-", "*", "/", "^", "&", "=", "<", ">", ",", ";", "(", ")", ":"
                    hasBook = False
            End Select
        End If
    Next i
End Function

Private Sub CycleFill(ByVal area As Range)
    Dim nextColor As Long
    With area.Interior
        If .Pattern = xlPatternNone Then
            nextColor = RGB(255, 255, 153)
        Else
            Select Case .Color
                Case RGB(255, 255, 153): nextColor = RGB(204, 255, 255)
                Case RGB(204, 255, 255): nextColor = RGB(192, 192, 192)
                Case Else
                    .Pattern = xlPatternNone
                    Exit Sub
            End Select
        End If
        .Pattern = xlSolid
        .Color = nextColor
    End With
End Sub

Private Function HasLine(ByVal edge As Border) As Boolean
    Dim style As Variant
    style = edge.LineStyle
    If Not IsNull(style) Then HasLine = (style <> xlLineStyleNone)
End Function

Private Sub SetLine(ByVal edge As Border, ByVal visible As Boolean)
    If visible Then
        edge.LineStyle = xlContinuous
        edge.Weight = xlThin
        edge.Color = RGB(0, 0, 0)
    Else
        edge.LineStyle = xlLineStyleNone
    End If
End Sub

Private Sub CycleBorder(ByVal area As Range)
    Dim topEdge As Border
    Dim rightEdge As Border
    Dim hadTop As Boolean
    Dim hadRight As Boolean
    Set topEdge = area.Borders(xlEdgeTop)
    Set rightEdge = area.Borders(xlEdgeRight)
    hadTop = HasLine(topEdge)
    hadRight = HasLine(rightEdge)
    SetLine topEdge, Not hadTop
    SetLine rightEdge, hadTop Xor hadRight
End Sub

Private Function NormalizeNumberFormat(ByVal source As String) As String
    Dim literal As Variant
    For Each literal In Array("(", ")", "$")
        source = Replace(source, "\" & CStr(literal), CStr(literal))
        source = Replace(source, """" & CStr(literal) & """", CStr(literal))
    Next literal
    If LCase$(Right$(source, 3)) = """x""" Then
        source = Left$(source, Len(source) - 3) & """x"""
    ElseIf LCase$(Right$(source, 2)) = "\x" Then
        source = Left$(source, Len(source) - 2) & """x"""
    ElseIf LCase$(Right$(source, 1)) = "x" Then
        source = Left$(source, Len(source) - 1) & """x"""
    End If
    NormalizeNumberFormat = source
End Function

Private Sub CycleNumber(ByVal area As Range)
    Dim currentFormat As Variant
    Dim normalized As String
    currentFormat = area.NumberFormat
    If VarType(currentFormat) = vbString Then
        normalized = NormalizeNumberFormat(CStr(currentFormat))
    End If

    Select Case normalized
        Case NUMBER_GROUPED: area.NumberFormat = NUMBER_CURRENCY
        Case NUMBER_CURRENCY: area.NumberFormat = NUMBER_PERCENT
        Case NUMBER_PERCENT: area.NumberFormat = NUMBER_MULTIPLE
        Case Else: area.NumberFormat = NUMBER_GROUPED
    End Select
End Sub

Private Sub CycleAlignment(ByVal area As Range)
    Dim firstCell As Range
    Dim merged As Range
    Set firstCell = area.Cells(1, 1)
    If firstCell.MergeCells Then
        Set merged = firstCell.MergeArea
        If merged.Address = area.Address Then merged.UnMerge
    End If
    Select Case area.HorizontalAlignment
        Case xlGeneral: area.HorizontalAlignment = xlCenterAcrossSelection
        Case xlCenterAcrossSelection: area.HorizontalAlignment = xlLeft
        Case xlLeft: area.HorizontalAlignment = xlRight
        Case Else: area.HorizontalAlignment = xlGeneral
    End Select
End Sub

Private Sub ChangeZoom(ByVal increase As Boolean)
    Dim window As Window
    Dim zoomLevel As Long
    Set window = Application.ActiveWindow
    If window Is Nothing Then Exit Sub
    If increase Then
        zoomLevel = CLng(window.Zoom) + ZOOM_STEP
    Else
        zoomLevel = CLng(window.Zoom) - ZOOM_STEP
    End If
    If zoomLevel < MIN_ZOOM Then zoomLevel = MIN_ZOOM
    If zoomLevel > MAX_ZOOM Then zoomLevel = MAX_ZOOM
    If zoomLevel <> window.Zoom Then window.Zoom = zoomLevel
End Sub

Private Sub ChangeDecimals(ByVal area As Range, ByVal increase As Boolean)
    Dim currentFormat As Variant
    Dim nextFormat As String
    Dim cell As Range
    currentFormat = area.NumberFormat
    If VarType(currentFormat) = vbString Then
        nextFormat = AdjustDecimals(CStr(currentFormat), increase)
        If nextFormat <> currentFormat Then area.NumberFormat = nextFormat
        Exit Sub
    End If
    For Each cell In area.Cells
        currentFormat = cell.NumberFormat
        If VarType(currentFormat) = vbString Then
            nextFormat = AdjustDecimals(CStr(currentFormat), increase)
            If nextFormat <> currentFormat Then cell.NumberFormat = nextFormat
        End If
    Next cell
End Sub

Private Function AdjustDecimals(ByVal source As String, ByVal increase As Boolean) As String
    Dim mask As String
    Dim start As Long
    Dim separator As Long
    Dim width As Long
    mask = FormatMask(source)
    start = 1
    Do
        separator = InStr(start, mask, ";")
        If separator = 0 Then Exit Do
        width = separator - start
        AdjustDecimals = AdjustDecimals & AdjustSection(Mid$(source, start, width), _
            Mid$(mask, start, width), increase) & ";"
        start = separator + 1
    Loop
    AdjustDecimals = AdjustDecimals & AdjustSection(Mid$(source, start), Mid$(mask, start), increase)
End Function

' Keep character positions while hiding literals, padding, currency tags and conditions.
Private Function FormatMask(ByVal source As String) As String
    Dim cursor As Long
    Dim start As Long
    Dim closing As Long
    Dim tag As String
    FormatMask = source
    cursor = 1
    Do While cursor <= Len(source)
        Select Case Mid$(source, cursor, 1)
            Case """"
                start = cursor
                cursor = cursor + 1
                Do While cursor <= Len(source)
                    If Mid$(source, cursor, 1) = """" Then
                        If Mid$(source, cursor + 1, 1) <> """" Then
                            cursor = cursor + 1
                            Exit Do
                        End If
                        cursor = cursor + 1
                    End If
                    cursor = cursor + 1
                Loop
                Mid$(FormatMask, start, cursor - start) = Space$(cursor - start)
            Case "\", "_", "*"
                Mid$(FormatMask, cursor, 2) = "  "
                cursor = cursor + 2
            Case "["
                closing = InStr(cursor + 1, source, "]")
                If closing > 0 Then
                    tag = LCase$(Mid$(source, cursor + 1, closing - cursor - 1))
                    If Len(Replace(Replace(Replace(tag, "h", ""), "m", ""), "s", "")) <> 0 Then
                        Mid$(FormatMask, cursor, closing - cursor + 1) = Space$(closing - cursor + 1)
                    End If
                    cursor = closing
                End If
                cursor = cursor + 1
            Case Else
                cursor = cursor + 1
        End Select
    Loop
End Function

Private Function IsPlaceholder(ByVal character As String) As Boolean
    IsPlaceholder = Len(character) = 1 And InStr(1, "0#?", character, vbBinaryCompare) > 0
End Function

Private Function IsNonDecimal(ByVal mask As String) As Boolean
    Dim cursor As Long
    Dim slash As Long
    Dim before As Long
    Dim after As Long
    Dim nextCharacter As String
    For cursor = 1 To Len(mask)
        If InStr(1, "ymdhs@", LCase$(Mid$(mask, cursor, 1)), vbBinaryCompare) > 0 Then
            IsNonDecimal = True
            Exit Function
        End If
    Next cursor
    slash = InStr(mask, "/")
    Do While slash > 0
        before = slash - 1
        Do While before > 0
            If Mid$(mask, before, 1) <> " " Then Exit Do
            before = before - 1
        Loop
        after = slash + 1
        Do While Mid$(mask, after, 1) = " "
            after = after + 1
        Loop
        nextCharacter = Mid$(mask, after, 1)
        If before > 0 And Len(nextCharacter) > 0 Then
            If IsPlaceholder(Mid$(mask, before, 1)) And _
                InStr(1, "0#?123456789", nextCharacter, vbBinaryCompare) > 0 Then
                IsNonDecimal = True
                Exit Function
            End If
        End If
        slash = InStr(slash + 1, mask, "/")
    Loop
End Function

Private Function AdjustSection(ByVal section As String, ByVal mask As String, _
    ByVal increase As Boolean) As String
    Dim start As Long
    Dim cursor As Long
    Dim dot As Long
    Dim places As Long
    Dim character As String
    Dim token As String
    Dim nextToken As String
    Dim beforeScaling As Long

    AdjustSection = section
    If LCase$(Trim$(mask)) = "general" Then
        If increase Then
            start = InStr(1, mask, "general", vbTextCompare)
            AdjustSection = Left$(section, start - 1) & "0.0" & Mid$(section, start + 7)
        End If
        Exit Function
    End If
    If IsNonDecimal(mask) Then Exit Function

    For start = 1 To Len(mask)
        character = Mid$(mask, start, 1)
        If IsPlaceholder(character) Then Exit For
        If character = "." And IsPlaceholder(Mid$(mask, start + 1, 1)) Then Exit For
    Next start
    If start > Len(mask) Then Exit Function

    cursor = start
    Do
        character = Mid$(mask, cursor, 1)
        If Not IsPlaceholder(character) And character <> "," Then Exit Do
        cursor = cursor + 1
    Loop
    If Mid$(mask, cursor, 1) = "." And IsPlaceholder(Mid$(mask, cursor + 1, 1)) Then
        dot = cursor - start + 1
        cursor = cursor + 1
        Do While IsPlaceholder(Mid$(mask, cursor, 1))
            places = places + 1
            cursor = cursor + 1
        Loop
    End If

    token = Mid$(section, start, cursor - start)
    If increase Then
        If places >= 30 Then Exit Function
        If dot = 0 Then
            beforeScaling = Len(token)
            Do While beforeScaling > 0
                If Mid$(token, beforeScaling, 1) <> "," Then Exit Do
                beforeScaling = beforeScaling - 1
            Loop
            nextToken = Left$(token, beforeScaling) & ".0" & Mid$(token, beforeScaling + 1)
        Else
            nextToken = Left$(token, dot) & "0" & Mid$(token, dot + 1)
        End If
    ElseIf places = 0 Then
        Exit Function
    ElseIf places = 1 Then
        nextToken = Left$(token, dot - 1)
        If Len(nextToken) = 0 Then nextToken = "0"
    Else
        nextToken = Left$(token, Len(token) - 1)
    End If
    AdjustSection = Left$(section, start - 1) & nextToken & Mid$(section, cursor)
End Function
