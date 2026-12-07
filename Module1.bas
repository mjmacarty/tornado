Attribute VB_Name = "SensitivityAnalysis"
'==============================================================================
' SENSITIVITY ANALYSIS ADD-IN
' Tornado Chart & Spider Chart Generator
' Free to use and distribute
'
' Ribbon button (customUI14.xml) calls: RunSensitivityAnalysis
' For testing without the ribbon, run: RunAnalysis  (Alt+F8)
'==============================================================================
Option Explicit

'--- Constants ----------------------------------------------------------------
Private Const ADDIN_NAME    As String = "Sensitivity Analysis"
Private Const TORNADO_SHEET As String = "Tornado Chart"
Private Const SPIDER_SHEET  As String = "Spider Chart"
Private Const MAX_INPUTS    As Integer = 20
Private Const SPIDER_POINTS As Integer = 9      ' -40% to +40% in 10% steps
Private Const SPIDER_RANGE  As Double = 0.4

'--- Public Types (must be Public to share across procedures) -----------------
Public Type InputDef
    Label         As String
    cell          As Range
    BaseValue     As Double
    SavedFormula  As String     ' original contents, restored exactly (formula or constant)
    LowPct        As Double
    HighPct       As Double
End Type

Public Type SensitivityConfig
    OutputCell      As Range
    OutputLabel     As String
    OutputFormat    As String
    BaseOutput      As Double
    NumInputs       As Integer
    Inputs(1 To 20) As InputDef
End Type

Public Type SensitivityResult
    Label                 As String
    LowOutput             As Double
    HighOutput            As Double
    Swing                 As Double
    LowPct                As Double
    HighPct               As Double
    SpiderPcts(0 To 8)    As Double
    SpiderOutputs(0 To 8) As Double
End Type

'==============================================================================
' ENTRY POINTS
'==============================================================================
' Called by the ribbon button
Public Sub RunSensitivityAnalysis(control As IRibbonControl)
    RunAnalysis
End Sub

' Same as the ribbon button; can be run from Alt+F8 or the VBA editor
Public Sub RunAnalysis()
    Dim cfg As SensitivityConfig
    Dim results(1 To 20) As SensitivityResult
    Dim calcMode As XlCalculation
    Dim wb As Workbook
    Dim msg As String

    If Not GetUserInputs(cfg) Then Exit Sub

    Set wb = cfg.OutputCell.Worksheet.Parent
    calcMode = Application.Calculation

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    RunSensitivity cfg, results
    RestoreInputs cfg
    BuildTornadoChart wb, results, cfg
    BuildSpiderChart wb, results, cfg

    Application.Calculation = calcMode
    Application.Calculate
    wb.Worksheets(TORNADO_SHEET).Activate
    wb.Worksheets(TORNADO_SHEET).Range("A1").Select
    Application.ScreenUpdating = True

    MsgBox "Sensitivity analysis complete!" & vbCrLf & _
           "- Tornado Chart tab created" & vbCrLf & _
           "- Spider Chart tab created", vbInformation, ADDIN_NAME
    Exit Sub

ErrHandler:
    msg = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo -1
    On Error Resume Next
    RestoreInputs cfg
    Application.Calculation = calcMode
    Application.Calculate
    Application.ScreenUpdating = True
    MsgBox msg & vbCrLf & vbCrLf & "Your input cells have been restored.", _
           vbCritical, ADDIN_NAME
End Sub

'==============================================================================
' USER INPUT
'==============================================================================
Private Function GetUserInputs(cfg As SensitivityConfig) As Boolean
    Dim outRng As Range
    Dim inRng As Range
    Dim area As Range
    Dim cell As Range
    Dim pctStr As String
    Dim defaultPct As Double
    Dim listText As String
    Dim i As Integer
    Dim j As Integer

    GetUserInputs = False

    ' Step 1: output cell
    On Error Resume Next
    Set outRng = Application.InputBox( _
        Prompt:="Select the OUTPUT cell (the result your model calculates):", _
        Title:=ADDIN_NAME & " - Step 1 of 3", _
        Type:=8)
    On Error GoTo 0
    If outRng Is Nothing Then Exit Function
    If outRng.Count <> 1 Then
        MsgBox "Please select exactly one output cell.", vbExclamation, ADDIN_NAME
        Exit Function
    End If
    If Not IsNumberCell(outRng) Then
        MsgBox "The output cell must contain a number.", vbExclamation, ADDIN_NAME
        Exit Function
    End If

    ' Step 2: input cells
    On Error Resume Next
    Set inRng = Application.InputBox( _
        Prompt:="Select the INPUT cells to vary. Drag over a block, or hold Ctrl " & _
                "to add more blocks." & vbCrLf & _
                "Blank cells and text labels are skipped. Up to " & MAX_INPUTS & _
                " inputs.", _
        Title:=ADDIN_NAME & " - Step 2 of 3", _
        Type:=8)
    On Error GoTo 0
    If inRng Is Nothing Then Exit Function

    ' Step 3: variation
    pctStr = InputBox( _
        "Enter the percentage variation to apply to each input." & vbCrLf & _
        "Example: enter 10 for +/-10%", _
        ADDIN_NAME & " - Step 3 of 3", "10")
    If pctStr = "" Then Exit Function
    If Not IsNumeric(pctStr) Then
        MsgBox "Please enter a number, such as 10.", vbExclamation, ADDIN_NAME
        Exit Function
    End If
    defaultPct = Abs(CDbl(pctStr)) / 100
    If defaultPct <= 0 Or defaultPct >= 1 Then
        MsgBox "Please enter a percentage between 0 and 100.", vbExclamation, ADDIN_NAME
        Exit Function
    End If

    ' Output details
    Set cfg.OutputCell = outRng
    cfg.BaseOutput = CDbl(outRng.Value)
    cfg.OutputLabel = GetCellLabel(outRng)
    cfg.OutputFormat = outRng.NumberFormat
    If cfg.OutputFormat = "General" Then cfg.OutputFormat = "#,##0"

    ' Input details - walk every area of the selection (Ctrl-click or comma-separated);
    ' blank cells and text labels are skipped, so whole blocks can be selected
    i = 0
    For Each area In inRng.Areas
        For Each cell In area.Cells
            If IsNumberCell(cell) And Not IsSameCell(cell, outRng) _
               And Not AlreadyAdded(cfg, i, cell) Then
                i = i + 1
                If i > MAX_INPUTS Then
                    MsgBox "Your selection contains more than " & MAX_INPUTS & _
                           " numeric cells. Please select fewer inputs.", _
                           vbExclamation, ADDIN_NAME
                    Exit Function
                End If
                Set cfg.Inputs(i).cell = cell
                cfg.Inputs(i).BaseValue = CDbl(cell.Value)
                cfg.Inputs(i).SavedFormula = cell.Formula
                cfg.Inputs(i).Label = GetCellLabel(cell)
                cfg.Inputs(i).LowPct = -defaultPct
                cfg.Inputs(i).HighPct = defaultPct
            End If
        Next cell
    Next area
    cfg.NumInputs = i

    If i = 0 Then
        MsgBox "No numeric input cells were found in your selection.", _
               vbExclamation, ADDIN_NAME
        Exit Function
    End If

    ' Confirm what was found before changing anything
    listText = ""
    For j = 1 To i
        listText = listText & vbCrLf & "  " & cfg.Inputs(j).Label & _
                   "  (" & cfg.Inputs(j).cell.Address(False, False) & ")"
    Next j
    If MsgBox("Output: " & cfg.OutputLabel & "  (" & outRng.Address(False, False) & ")" & _
              vbCrLf & vbCrLf & i & " input(s) found, each varied +/-" & _
              Format(defaultPct, "0%") & ":" & listText & vbCrLf & vbCrLf & _
              "Run the analysis?", vbOKCancel + vbQuestion, ADDIN_NAME) <> vbOK Then
        Exit Function
    End If

    GetUserInputs = True
End Function

Private Function IsSameCell(a As Range, b As Range) As Boolean
    IsSameCell = False
    If a.Worksheet Is b.Worksheet Then
        If a.Address = b.Address Then IsSameCell = True
    End If
End Function

' True if this cell is already among the first n inputs (overlapping selections)
Private Function AlreadyAdded(cfg As SensitivityConfig, n As Integer, cell As Range) As Boolean
    Dim k As Integer
    AlreadyAdded = False
    For k = 1 To n
        If IsSameCell(cfg.Inputs(k).cell, cell) Then
            AlreadyAdded = True
            Exit Function
        End If
    Next k
End Function

'==============================================================================
' CORE SENSITIVITY CALCULATION
'==============================================================================
Private Sub RunSensitivity(cfg As SensitivityConfig, results() As SensitivityResult)
    Dim i As Integer
    Dim j As Integer
    Dim stepSize As Double
    Dim pct As Double

    stepSize = (2 * SPIDER_RANGE) / (SPIDER_POINTS - 1)

    For i = 1 To cfg.NumInputs
        results(i).Label = cfg.Inputs(i).Label
        results(i).LowPct = cfg.Inputs(i).LowPct
        results(i).HighPct = cfg.Inputs(i).HighPct

        ' Low
        cfg.Inputs(i).cell.Value = cfg.Inputs(i).BaseValue * (1 + cfg.Inputs(i).LowPct)
        results(i).LowOutput = ReadOutput(cfg, cfg.Inputs(i).Label)

        ' High
        cfg.Inputs(i).cell.Value = cfg.Inputs(i).BaseValue * (1 + cfg.Inputs(i).HighPct)
        results(i).HighOutput = ReadOutput(cfg, cfg.Inputs(i).Label)

        results(i).Swing = Abs(results(i).HighOutput - results(i).LowOutput)

        ' Spider points
        For j = 0 To SPIDER_POINTS - 1
            pct = -SPIDER_RANGE + j * stepSize
            If Abs(pct) < 0.0001 Then pct = 0
            results(i).SpiderPcts(j) = pct
            cfg.Inputs(i).cell.Value = cfg.Inputs(i).BaseValue * (1 + pct)
            results(i).SpiderOutputs(j) = ReadOutput(cfg, cfg.Inputs(i).Label)
        Next j

        ' Put the original contents back (keeps formulas as formulas)
        cfg.Inputs(i).cell.Formula = cfg.Inputs(i).SavedFormula
    Next i

    SortResultsBySwing results, cfg.NumInputs
End Sub

' Recalculates and returns the output; stops cleanly if the output errors out
Private Function ReadOutput(cfg As SensitivityConfig, inputLabel As String) As Double
    Application.Calculate
    If Not IsNumberCell(cfg.OutputCell) Then
        Err.Raise vbObjectError + 513, ADDIN_NAME, _
            "The output cell did not return a number when '" & inputLabel & "' was changed."
    End If
    ReadOutput = CDbl(cfg.OutputCell.Value)
End Function

Private Sub SortResultsBySwing(results() As SensitivityResult, n As Integer)
    Dim i As Integer
    Dim j As Integer
    Dim tmp As SensitivityResult
    For i = 1 To n - 1
        For j = 1 To n - i
            If results(j).Swing < results(j + 1).Swing Then
                tmp = results(j)
                results(j) = results(j + 1)
                results(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

'==============================================================================
' TORNADO CHART
' Bars run outward from the base output (the vertical axis line sits at the
' base value). Blue = output goes up, red = output goes down.
' Inputs that work in reverse (lowering the input raises the output) get
' "(down-arrow raises <output>)" in their axis label (arrow written as ChrW(8595)). When both changes push the output the
' same way, each bar is labeled with its input change (e.g. "-10%").
'==============================================================================
Private Sub BuildTornadoChart(wb As Workbook, results() As SensitivityResult, _
                              cfg As SensitivityConfig)
    ' Helper columns that feed the chart (one per bar type)
    ' (kept off to the right so the chart can sit next to the main table)
    Const COL_UP_OUT  As Integer = 26   ' Z: output increase (longer bar)
    Const COL_UP_IN   As Integer = 27   ' AA: output increase (shorter bar, same side)
    Const COL_DN_OUT  As Integer = 28   ' AB: output decrease (longer bar)
    Const COL_DN_IN   As Integer = 29   ' AC: output decrease (shorter bar, same side)
    Const COL_LABEL   As Integer = 30   ' AD: axis label shown on the chart
    Const CLR_UP      As Long = 12419407    ' RGB(79, 129, 189)
    Const CLR_UP_2    As Long = 9592886     ' RGB(54, 96, 146)
    Const CLR_DN      As Long = 5066944     ' RGB(192, 80, 77)
    Const CLR_DN_2    As Long = 3421846     ' RGB(150, 54, 52)

    Dim ws As Worksheet
    Dim chObj As ChartObject
    Dim ch As Chart
    Dim s As Series
    Dim n As Integer
    Dim i As Integer
    Dim r As Integer
    Dim k As Integer
    Dim p As Integer
    Dim col As Integer
    Dim base As Double
    Dim lo As Double
    Dim hi As Double
    Dim minVal As Double
    Dim maxVal As Double
    Dim span As Double
    Dim stepVal As Double
    Dim axisMin As Double
    Dim axisMax As Double
    Dim lowTxt As String
    Dim highTxt As String
    Dim labelTxt(1 To 20, 0 To 3) As String
    Dim seriesOrder As Variant
    Dim seriesName As String
    Dim seriesColor As Long
    Dim isInner As Boolean
    Dim sameSide As Boolean
    Dim anySameSide As Boolean
    Dim e As Integer
    Dim chartLbl As String

    DeleteSheet wb, TORNADO_SHEET
    Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = TORNADO_SHEET
    n = cfg.NumInputs
    base = cfg.BaseOutput
    lowTxt = Format(results(1).LowPct, "+0%;-0%")      ' e.g. -10%
    highTxt = Format(results(1).HighPct, "+0%;-0%")    ' e.g. +10%

    ' Data table - written smallest swing first so the largest plots at the top
    ws.Range("A1:E1").Value = Array("Input", "Low Output", "High Output", "Base Output", "Swing")
    ws.Range(ws.Cells(1, COL_UP_OUT), ws.Cells(1, COL_LABEL)).Value = _
        Array("Increase", "Increase (2nd)", "Decrease", "Decrease (2nd)", "Chart Label")
    minVal = base
    maxVal = base
    For i = 1 To n
        r = n - i + 2
        p = r - 1                                       ' chart point number
        lo = results(i).LowOutput
        hi = results(i).HighOutput
        ws.Cells(r, 1).Value = results(i).Label
        ws.Cells(r, 2).Value = lo
        ws.Cells(r, 3).Value = hi
        ws.Cells(r, 4).Value = base
        ws.Cells(r, 5).Value = results(i).Swing

        ' Increases (right of base)
        If lo > base And hi > base Then
            If hi >= lo Then
                SetBar ws, r, COL_UP_OUT, hi, labelTxt, p, 0, highTxt
                SetBar ws, r, COL_UP_IN, lo, labelTxt, p, 1, lowTxt
            Else
                SetBar ws, r, COL_UP_OUT, lo, labelTxt, p, 0, lowTxt
                SetBar ws, r, COL_UP_IN, hi, labelTxt, p, 1, highTxt
            End If
        ElseIf lo > base Then
            SetBar ws, r, COL_UP_OUT, lo, labelTxt, p, 0, lowTxt
        ElseIf hi > base Then
            SetBar ws, r, COL_UP_OUT, hi, labelTxt, p, 0, highTxt
        End If

        ' Decreases (left of base)
        If lo < base And hi < base Then
            If hi <= lo Then
                SetBar ws, r, COL_DN_OUT, hi, labelTxt, p, 2, highTxt
                SetBar ws, r, COL_DN_IN, lo, labelTxt, p, 3, lowTxt
            Else
                SetBar ws, r, COL_DN_OUT, lo, labelTxt, p, 2, lowTxt
                SetBar ws, r, COL_DN_IN, hi, labelTxt, p, 3, highTxt
            End If
        ElseIf lo < base Then
            SetBar ws, r, COL_DN_OUT, lo, labelTxt, p, 2, lowTxt
        ElseIf hi < base Then
            SetBar ws, r, COL_DN_OUT, hi, labelTxt, p, 2, highTxt
        End If

        ' Labels: tag inputs that work in reverse; label bars only when both point the same way
        sameSide = (lo > base And hi > base) Or (lo < base And hi < base)
        If sameSide Then anySameSide = True
        If Not sameSide Then
            For k = 0 To 3
                labelTxt(p, k) = ""
            Next k
        End If
        chartLbl = results(i).Label
        If lo > base And hi < base Then
            chartLbl = chartLbl & " (" & ChrW(8595) & " raises " & cfg.OutputLabel & ")"
        End If
        ws.Cells(r, COL_LABEL).Value = chartLbl

        If lo < minVal Then minVal = lo
        If hi < minVal Then minVal = hi
        If lo > maxVal Then maxVal = lo
        If hi > maxVal Then maxVal = hi
    Next i

    StyleHeader ws.Range("A1:E1")
    With ws.Range(ws.Cells(1, COL_UP_OUT), ws.Cells(1, COL_LABEL))
        .Font.Bold = True
        .Font.Color = RGB(89, 89, 89)
        .Interior.Color = RGB(242, 242, 242)
    End With
    ws.Range(ws.Cells(2, 2), ws.Cells(n + 1, 5)).NumberFormat = cfg.OutputFormat
    ws.Range(ws.Cells(2, COL_UP_OUT), ws.Cells(n + 1, COL_DN_IN)).NumberFormat = cfg.OutputFormat
    ws.Range(ws.Cells(2, COL_UP_OUT), ws.Cells(n + 1, COL_LABEL)).Font.Color = RGB(128, 128, 128)
    ws.Columns("A:E").AutoFit
    ws.Range(ws.Columns(COL_UP_OUT), ws.Columns(COL_LABEL)).AutoFit

    ws.Cells(n + 3, 1).Value = "How to read: Wider bars = more sensitive. Blue bars raise " & _
        cfg.OutputLabel & ", red bars lower it. (" & ChrW(8595) & " raises " & cfg.OutputLabel & _
        ") = lowering that input raises " & cfg.OutputLabel & ". Where both bars point the same way, each is labeled with its " & _
        "input change. Columns Z:AD feed the chart."
    ws.Cells(n + 3, 1).Font.Italic = True
    ws.Cells(n + 3, 1).Font.Color = RGB(89, 89, 89)

    ' Chart
    Set chObj = ws.ChartObjects.Add( _
        Left:=ws.Columns(7).Left, _
        Top:=ws.Rows(1).Top, _
        Width:=620, _
        Height:=Application.WorksheetFunction.Max(280, n * 32 + 120))
    Set ch = chObj.Chart
    ch.ChartType = xlBarClustered
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    ch.DisplayBlanksAs = xlNotPlotted

    ' Longer bars first, shorter bars last so they draw on top
    seriesOrder = Array(0, 2, 1, 3)
    For i = 0 To 3
        k = seriesOrder(i)
        col = COL_UP_OUT + k
        isInner = (k = 1 Or k = 3)
        If isInner And Not anySameSide Then GoTo NextSeries   ' not needed
        Select Case k
            Case 0: seriesName = "Increases " & cfg.OutputLabel: seriesColor = CLR_UP
            Case 1: seriesName = "Increases (2nd)":               seriesColor = CLR_UP_2
            Case 2: seriesName = "Decreases " & cfg.OutputLabel: seriesColor = CLR_DN
            Case 3: seriesName = "Decreases (2nd)":               seriesColor = CLR_DN_2
        End Select

        Set s = ch.SeriesCollection.NewSeries
        s.Name = seriesName
        s.Values = ws.Range(ws.Cells(2, col), ws.Cells(n + 1, col))
        s.XValues = ws.Range(ws.Cells(2, COL_LABEL), ws.Cells(n + 1, COL_LABEL))
        s.Format.Fill.ForeColor.RGB = seriesColor
        s.Format.Line.Visible = msoFalse

        For p = 1 To n
            If labelTxt(p, k) <> "" Then
                With s.Points(p)
                    .HasDataLabel = True
                    .DataLabel.Text = labelTxt(p, k)
                    .DataLabel.Font.Size = 9
                    If isInner Then
                        .DataLabel.Position = xlLabelPositionInsideEnd
                        .DataLabel.Font.Color = RGB(255, 255, 255)
                    Else
                        .DataLabel.Position = xlLabelPositionOutsideEnd
                        .DataLabel.Font.Color = RGB(64, 64, 64)
                    End If
                End With
            End If
        Next p
NextSeries:
    Next i

    With ch.ChartGroups(1)
        .Overlap = 100
        .GapWidth = 40
    End With

    ' Round axis: clean steps, with room for the labels at the bar ends
    span = maxVal - minVal
    If span <= 0 Then span = Abs(base) * 0.1 + 1
    stepVal = NiceStep(span * 1.3 / 5)
    axisMin = Int((minVal - 0.12 * span) / stepVal) * stepVal
    axisMax = -Int(-(maxVal + 0.12 * span) / stepVal) * stepVal
    With ch.Axes(xlValue)
        .MinimumScale = axisMin
        .MaximumScale = axisMax
        .MajorUnit = stepVal
        .CrossesAt = base
        .TickLabels.NumberFormat = cfg.OutputFormat
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = RGB(217, 217, 217)
        .HasTitle = True
        .AxisTitle.Text = cfg.OutputLabel
    End With
    With ch.Axes(xlCategory)
        .TickLabelPosition = xlTickLabelPositionLow   ' labels on the left edge
        .MajorTickMark = xlNone
        .Format.Line.ForeColor.RGB = RGB(64, 64, 64)  ' this line marks the base output
        .Format.Line.Weight = 1.5
    End With

    ch.HasTitle = True
    ch.ChartTitle.Text = "Tornado Chart: " & cfg.OutputLabel & _
        " (base " & Trim(Application.WorksheetFunction.Text(base, cfg.OutputFormat)) & ")"
    ch.ChartTitle.Font.Size = 14
    ch.ChartTitle.Font.Bold = True

    ' Legend: just "Increases" and "Decreases". Excel orders bar-chart legends
    ' differently from the series, so the 2nd-bar entries are found by color.
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    If anySameSide Then
        For e = ch.Legend.LegendEntries.Count To 1 Step -1
            Select Case ch.Legend.LegendEntries(e).LegendKey.Format.Fill.ForeColor.RGB
                Case CLR_UP_2, CLR_DN_2
                    ch.Legend.LegendEntries(e).Delete
            End Select
        Next e
    End If

    ch.PlotArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
    ch.ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
End Sub

' Writes one bar value to the helper table and remembers its label
Private Sub SetBar(ws As Worksheet, r As Integer, col As Integer, v As Double, _
                   labels() As String, p As Integer, k As Integer, txt As String)
    ws.Cells(r, col).Value = v
    labels(p, k) = txt
End Sub

' Rounds a raw step size up to 1, 2, 2.5 or 5 times a power of ten
Private Function NiceStep(rawStep As Double) As Double
    Dim mag As Double
    Dim norm As Double
    If rawStep <= 0 Then
        NiceStep = 1
        Exit Function
    End If
    mag = 10 ^ Int(Log(rawStep) / Log(10))
    norm = rawStep / mag
    If norm <= 1 Then
        NiceStep = mag
    ElseIf norm <= 2 Then
        NiceStep = 2 * mag
    ElseIf norm <= 2.5 Then
        NiceStep = 2.5 * mag
    ElseIf norm <= 5 Then
        NiceStep = 5 * mag
    Else
        NiceStep = 10 * mag
    End If
End Function

'==============================================================================
' SPIDER CHART
'==============================================================================
Private Sub BuildSpiderChart(wb As Workbook, results() As SensitivityResult, _
                             cfg As SensitivityConfig)
    Dim ws As Worksheet
    Dim chObj As ChartObject
    Dim ch As Chart
    Dim s As Series
    Dim n As Integer
    Dim i As Integer
    Dim j As Integer
    Dim colors(0 To 9) As Long

    DeleteSheet wb, SPIDER_SHEET
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(TORNADO_SHEET))
    ws.Name = SPIDER_SHEET
    n = cfg.NumInputs

    ' Data table
    ws.Cells(1, 1).Value = "Input \ % Change"
    For j = 0 To SPIDER_POINTS - 1
        ws.Cells(1, j + 2).Value = results(1).SpiderPcts(j)
    Next j
    ws.Range(ws.Cells(1, 2), ws.Cells(1, SPIDER_POINTS + 1)).NumberFormat = "+0%;-0%;0%"
    For i = 1 To n
        ws.Cells(i + 1, 1).Value = results(i).Label
        For j = 0 To SPIDER_POINTS - 1
            ws.Cells(i + 1, j + 2).Value = results(i).SpiderOutputs(j)
        Next j
    Next i
    StyleHeader ws.Range(ws.Cells(1, 1), ws.Cells(1, SPIDER_POINTS + 1))
    ws.Range(ws.Cells(1, 2), ws.Cells(1, SPIDER_POINTS + 1)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(2, 2), ws.Cells(n + 1, SPIDER_POINTS + 1)).NumberFormat = cfg.OutputFormat
    ws.Range(ws.Columns(1), ws.Columns(SPIDER_POINTS + 1)).AutoFit

    ws.Cells(n + 3, 1).Value = "How to read: Each line shows how the output changes as one " & _
        "input moves from -40% to +40%. Steeper = more sensitive."
    ws.Cells(n + 3, 1).Font.Italic = True
    ws.Cells(n + 3, 1).Font.Color = RGB(89, 89, 89)

    ' Muted, distinguishable palette
    colors(0) = RGB(31, 119, 180)
    colors(1) = RGB(255, 127, 14)
    colors(2) = RGB(44, 160, 44)
    colors(3) = RGB(214, 39, 40)
    colors(4) = RGB(148, 103, 189)
    colors(5) = RGB(140, 86, 75)
    colors(6) = RGB(227, 119, 194)
    colors(7) = RGB(127, 127, 127)
    colors(8) = RGB(188, 189, 34)
    colors(9) = RGB(23, 190, 207)

    ' Chart
    Set chObj = ws.ChartObjects.Add( _
        Left:=ws.Cells(n + 5, 1).Left, _
        Top:=ws.Rows(n + 5).Top, _
        Width:=640, _
        Height:=400)
    Set ch = chObj.Chart
    ch.ChartType = xlLineMarkers
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    For i = 1 To n
        Set s = ch.SeriesCollection.NewSeries
        s.Name = results(i).Label
        s.Values = ws.Range(ws.Cells(i + 1, 2), ws.Cells(i + 1, SPIDER_POINTS + 1))
        s.XValues = ws.Range(ws.Cells(1, 2), ws.Cells(1, SPIDER_POINTS + 1))
        s.Format.Line.ForeColor.RGB = colors((i - 1) Mod 10)
        s.Format.Line.Weight = 2
        s.MarkerStyle = xlMarkerStyleCircle
        s.MarkerSize = 5
        s.MarkerForegroundColor = colors((i - 1) Mod 10)
        s.MarkerBackgroundColor = colors((i - 1) Mod 10)
    Next i

    ch.HasTitle = True
    ch.ChartTitle.Text = "Spider Chart: " & cfg.OutputLabel
    ch.ChartTitle.Font.Size = 14
    ch.ChartTitle.Font.Bold = True
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionRight

    With ch.Axes(xlValue)
        .TickLabels.NumberFormat = cfg.OutputFormat
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = RGB(217, 217, 217)
        .HasTitle = True
        .AxisTitle.Text = cfg.OutputLabel
    End With
    With ch.Axes(xlCategory)
        .HasMajorGridlines = False
        .TickLabelPosition = xlTickLabelPositionLow   ' keeps labels at the bottom
        .HasTitle = True
        .AxisTitle.Text = "% change in input"
    End With

    ch.PlotArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
    ch.PlotArea.Format.Line.Visible = msoFalse
    ch.ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
End Sub

'==============================================================================
' HELPERS
'==============================================================================
Private Sub RestoreInputs(cfg As SensitivityConfig)
    Dim i As Integer
    For i = 1 To cfg.NumInputs
        If Not cfg.Inputs(i).cell Is Nothing Then
            cfg.Inputs(i).cell.Formula = cfg.Inputs(i).SavedFormula
        End If
    Next i
    Application.Calculate
End Sub

Private Function IsNumberCell(cell As Range) As Boolean
    IsNumberCell = False
    If IsError(cell.Value) Then Exit Function
    If IsEmpty(cell.Value) Then Exit Function
    If Not IsNumeric(cell.Value) Then Exit Function
    IsNumberCell = True
End Function

Private Sub StyleHeader(rng As Range)
    With rng
        .Font.Bold = True
        .Interior.Color = RGB(31, 73, 125)
        .Font.Color = RGB(255, 255, 255)
    End With
End Sub

Private Sub DeleteSheet(wb As Workbook, sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

Private Function GetCellLabel(cell As Range) As String
    Dim lbl As String
    lbl = ""
    If cell.Column > 1 Then lbl = TextLabel(cell.Offset(0, -1))
    If lbl = "" And cell.Row > 1 Then lbl = TextLabel(cell.Offset(-1, 0))
    If lbl = "" Then lbl = cell.Address(False, False)
    GetCellLabel = lbl
End Function

' Returns the cell's text if it is a usable label, otherwise ""
Private Function TextLabel(cell As Range) As String
    TextLabel = ""
    If IsError(cell.Value) Then Exit Function
    If IsEmpty(cell.Value) Then Exit Function
    If IsNumeric(cell.Value) Then Exit Function
    TextLabel = Trim(CStr(cell.Value))
End Function
