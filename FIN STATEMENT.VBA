Option Explicit

' Main entry
Sub Create_TVS_Financial_Report()
    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 1) Prepare data (hardcoded values taken from Screener.in consolidated view: Mar 2014 to Mar 2025)
    Dim years As Variant
    Dim Sales As Variant, OpProfit As Variant, NetProfit As Variant, TotalAssets As Variant

    years = Array("Mar-2014", "Mar-2015", "Mar-2016", "Mar-2017", "Mar-2018", "Mar-2019", _
                  "Mar-2020", "Mar-2021", "Mar-2022", "Mar-2023", "Mar-2024", "Mar-2025")

    ' Values are in Rs. Crores (from Screener.in consolidated series). See citation in comments.
    Sales = Array(8384, 10256, 11377, 12463, 16340, 20160, 18849, 19421, 24355, 31974, 39145, 44089)
    OpProfit = Array(492, 605, 819, 871, 1571, 2163, 2264, 2232, 2755, 4027, 5500, 6575)
    NetProfit = Array(187, 328, 429, 509, 665, 725, 647, 608, 731, 1309, 1779, 2380)
    TotalAssets = Array(3632, 4570, 5146, 6128, 13190, 16696, 19272, 21865, 26919, 35025, 42024, 47651)

    ' 2) Create / clear sheets
    Dim wsData As Worksheet, wsCharts As Worksheet, wsInterp As Worksheet
    Dim wb As Workbook
    Set wb = ThisWorkbook

    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets("Data").Delete
    wb.Worksheets("Charts").Delete
    wb.Worksheets("Interpretation").Delete
    Application.DisplayAlerts = True
    On Error GoTo ErrHandler

    Set wsData = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    wsData.name = "Data"
    Set wsCharts = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    wsCharts.name = "Charts"
    Set wsInterp = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    wsInterp.name = "Interpretation"

    ' 3) Write Data
    With wsData
        .Range("A1").Value = "Year"
        .Range("B1").Value = "Sales (Rs Cr)"
        .Range("C1").Value = "Operating Profit (Rs Cr)"
        .Range("D1").Value = "Net Profit (Rs Cr)"
        .Range("E1").Value = "Total Assets (Rs Cr)"

        Dim i As Long
        For i = LBound(years) To UBound(years)
            .cells(i + 2, 1).Value = years(i)
            .cells(i + 2, 2).Value = Sales(i)
            .cells(i + 2, 3).Value = OpProfit(i)
            .cells(i + 2, 4).Value = NetProfit(i)
            .cells(i + 2, 5).Value = TotalAssets(i)
        Next i

        ' Format header
        .Range("A1:E1").Font.Bold = True
        .Columns("A:E").AutoFit
    End With

    ' 4) Create 4 line charts (one chart per metric) and place on Charts sheet
    Dim chartNames As Variant
    chartNames = Array("Sales", "OperatingProfit", "NetProfit", "TotalAssets")

    Dim chartTitles As Variant
    chartTitles = Array("Sales (Rs Cr) — TVS Motor (Mar 2014 to Mar 2025)", _
                        "Operating Profit (Rs Cr) — TVS Motor", _
                        "Net Profit (Rs Cr) — TVS Motor", _
                        "Total Assets (Rs Cr) — TVS Motor")

    Dim rngX As Range
    Set rngX = wsData.Range("A2:A" & UBound(years) + 2)

    Dim chtObj As ChartObject
    Dim topPos As Long, leftPos As Long
    topPos = 10
    leftPos = 10

    Dim srcRange As Range
    For i = 0 To 3
        Set chtObj = wsCharts.ChartObjects.Add(Left:=leftPos, width:=520, Top:=topPos, height:=300)
        With chtObj.Chart
            Select Case i
                Case 0
                    Set srcRange = wsData.Range("B2:B" & UBound(years) + 2)
                Case 1
                    Set srcRange = wsData.Range("C2:C" & UBound(years) + 2)
                Case 2
                    Set srcRange = wsData.Range("D2:D" & UBound(years) + 2)
                Case 3
                    Set srcRange = wsData.Range("E2:E" & UBound(years) + 2)
            End Select

            .SetSourceData Source:=Union(rngX, srcRange)
            .ChartType = xlLineMarkers
            .HasTitle = True
            .chartTitle.Text = chartTitles(i)
            .Axes(xlCategory).TickLabels.Orientation = xlUpward
            ' Y axis formatting
            .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
            ' Smooth line
            On Error Resume Next
            .SeriesCollection(1).Smooth = True
            On Error GoTo ErrHandler
        End With

        ' increment positions: two charts per row
        If leftPos = 10 Then
            leftPos = 560
        Else
            leftPos = 10
            topPos = topPos + 320
        End If
    Next i

    wsCharts.Columns.AutoFit

    ' 5) Create interpretation sheet (concise bullet points)
    With wsInterp
        .Range("A1").Value = "Concise interpretation (based on 2014-2025 consolidated data)"
        .Range("A1").Font.Bold = True
        .Range("A3").Value = "Key observations:"
        .Range("A3").Font.Bold = True

        Dim interp As Variant
        interp = Array( _
            "1. Sales have shown strong growth from Rs. 8,384 Cr (Mar-2014) to Rs. 44,089 Cr (Mar-2025), indicating consistent top-line expansion.", _
            "2. Operating profit increased materially (from Rs. 492 Cr to Rs. 6,575 Cr), reflecting margin improvement and operating leverage (OPM rose from ~6% to ~15%).", _
            "3. Net profit rose from Rs. 187 Cr (Mar-2014) to Rs. 2,380 Cr (Mar-2025) — notable acceleration especially in the last 5 years.", _
            "4. Total assets expanded from Rs. 3,632 Cr to Rs. 47,651 Cr, reflecting capacity expansion, investments and higher working capital needs.", _
            "5. Interpretation summary: TVS shows a combination of revenue growth, margin expansion and large balance-sheet growth — typical of a capital-intensive growth phase and diversification (e.g., EV investments, financing arms).", _
            "6. Caveat: Interest and depreciation have also increased materially over the period (check P&L line-items) — review interest coverage and ROCE for deeper assessment." _
        )

        Dim r As Long
        r = 5
        For i = LBound(interp) To UBound(interp)
            .cells(r, 1).Value = interp(i)
            .cells(r, 1).WrapText = True
            .rows(r).RowHeight = 18
            r = r + 1
        Next i

        .Columns("A").ColumnWidth = 110
        .Columns("A").WrapText = True
    End With

    ' 6) Export charts to PowerPoint (one chart per slide)
    ExportChartsToPowerPoint wsCharts, chartNames, chartTitles

    ' 7) Export charts + interpretation to Word
    ExportChartsToWord wsCharts, wsInterp, chartTitles

    ' Final touches
    wsData.Activate
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Report created: sheets 'Data', 'Charts', 'Interpretation' + PPTX & DOCX exported to your Documents folder.", vbInformation

    Exit Sub

ErrHandler:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

' --- Helper: Export charts to PowerPoint (late binding) ---
Sub ExportChartsToPowerPoint(wsCharts As Worksheet, chartIDs As Variant, chartTitles As Variant)
    Dim pptApp As Object, pptPres As Object
    Dim slide As Object
    Dim ch As ChartObject
    Dim i As Long, slideIndex As Long
    Dim docPath As String

    On Error Resume Next
    Set pptApp = CreateObject("PowerPoint.Application")
    If pptApp Is Nothing Then
        MsgBox "PowerPoint could not be started. Please ensure PowerPoint is installed.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    pptApp.Visible = True
    Set pptPres = pptApp.Presentations.Add

    ' Find chartobjects on wsCharts in order
    slideIndex = 1
    For Each ch In wsCharts.ChartObjects
        ' Add slide and paste chart as picture
        Set slide = pptPres.Slides.Add(slideIndex, 11) ' ppLayoutTitleOnly = 11 (late binding)
        slide.Shapes.Title.TextFrame.TextRange.Text = ch.Chart.chartTitle.Text
        ch.Chart.CopyPicture Appearance:=1, Format:=2 ' xlScreen, xlPicture
        slide.Shapes.Paste
        ' Position pasted chart
        With slide.Shapes(slide.Shapes.Count)
            .LockAspectRatio = True
            .Top = 80
            .Left = 40
            If .width > pptPres.PageSetup.SlideWidth - 80 Then .width = pptPres.PageSetup.SlideWidth - 80
        End With
        slideIndex = slideIndex + 1
        If slideIndex > UBound(chartTitles) + 2 Then Exit For
    Next ch

    ' Save presentation
    docPath = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\TVS_Financial_Charts_Presentation.pptx"
    On Error Resume Next
    pptPres.SaveAs docPath
    On Error GoTo 0

    ' Keep PowerPoint visible for user
    'pptApp.Quit ' do not quit so user can review
End Sub

' --- Helper: Export charts and interpretation to Word (late binding) ---
Sub ExportChartsToWord(wsCharts As Worksheet, wsInterp As Worksheet, chartTitles As Variant)
    Dim wordApp As Object, doc As Object
    Dim ch As ChartObject
    Dim i As Long
    Dim docPath As String
    Dim para As Object

    On Error Resume Next
    Set wordApp = CreateObject("Word.Application")
    If wordApp Is Nothing Then
        MsgBox "Word could not be started. Please ensure Word is installed.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    wordApp.Visible = True
    Set doc = wordApp.Documents.Add

    ' Title
    Set para = doc.Content.Paragraphs.Add
    para.Range.Text = "TVS Motor — Financial Charts and Interpretation (Mar 2014 - Mar 2025)"
    para.Range.Font.Size = 16
    para.Range.Font.Bold = True
    para.Range.InsertParagraphAfter

    ' Insert charts from sheet
    For Each ch In wsCharts.ChartObjects
        ch.Chart.CopyPicture Appearance:=1, Format:=2
        doc.Content.Paragraphs.Add.Range.Paste
        doc.Content.Paragraphs.Add.Range.InsertParagraphAfter
    Next ch

    ' Insert interpretation
    doc.Content.Paragraphs.Add.Range.InsertParagraphAfter
    doc.Content.Paragraphs.Add.Range.Text = "Interpretation (Concise)"
    doc.Content.Paragraphs(doc.Content.Paragraphs.Count).Range.Font.Bold = True
    doc.Content.Paragraphs.Add.Range.InsertParagraphAfter

    ' Copy interpretation text from sheet
    Dim rngInterp As Range
    Set rngInterp = wsInterp.Range("A5:A20")
    Dim cell As Range
    For Each cell In rngInterp
        If Trim(cell.Value) <> "" Then
            doc.Content.Paragraphs.Add.Range.Text = cell.Value
            doc.Content.Paragraphs(doc.Content.Paragraphs.Count).Range.ListFormat.ApplyBulletDefault
            doc.Content.Paragraphs.Add.Range.InsertParagraphAfter
        End If
    Next cell

    ' Save doc
    docPath = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\TVS_Financial_Charts_and_Interpretation.docx"
    On Error Resume Next
    doc.SaveAs2 docPath
    On Error GoTo 0

    ' Keep Word open for review
    'wordApp.Quit
End Sub


