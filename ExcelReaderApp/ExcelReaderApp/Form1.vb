Imports Microsoft.Office.Interop
'Imports Microsoft.Office.Interop.Word

Public Class Form1
    Dim chartData As New List(Of Measurement)

    Dim excelFilePath As String = ""
    Dim toleranceDb As Double = 1.5  ' ISO 3745 default, user can change this later
    Dim d0 As Double = 1.0           ' Reference distance
    Dim outputFolder As String = ""
    Dim sessionTimestamp As String = ""
    Dim savedChartPaths As New List(Of String)

    Public Class Measurement
        Public Property Distance As Double
        Public Property Frequency As Double
        Public Property Value As Double
    End Class

    Public Class Form1
        Dim excelFilePath As String = ""
    End Class


    Private Function FitLref(measured As List(Of Measurement)) As Double
        Dim bestLref As Double = 0
        Dim minMSE As Double = Double.MaxValue

        ' Compute smart Lref search range from actual measurement values
        Dim minMeasured As Double = measured.Min(Function(m) m.Value)
        Dim maxMeasured As Double = measured.Max(Function(m) m.Value)

        ' Use slightly wider range for safety
        Dim searchStart As Double = Math.Floor(minMeasured) - 2
        Dim searchEnd As Double = Math.Ceiling(maxMeasured) + 2

        For lref = searchStart To searchEnd Step 0.1
            Dim squaredErrorSum As Double = 0

            For Each m In measured
                Dim theory = lref - 20 * Math.Log10(m.Distance / d0)
                Dim diff = m.Value - theory
                squaredErrorSum += diff * diff
            Next

            Dim mse = squaredErrorSum / measured.Count

            If mse < minMSE Then
                minMSE = mse
                bestLref = lref
            End If
        Next

        Return bestLref
    End Function



    Private Sub LoadExcelToDataTableControl(filePath As String)
        Try
            Dim xlApp As New Microsoft.Office.Interop.Excel.Application
            Dim xlWorkbook As Microsoft.Office.Interop.Excel.Workbook = xlApp.Workbooks.Open(filePath)
            Dim xlSheet As Microsoft.Office.Interop.Excel.Worksheet = CType(xlWorkbook.Sheets(1), Microsoft.Office.Interop.Excel.Worksheet)
            Dim usedRange As Microsoft.Office.Interop.Excel.Range = xlSheet.UsedRange

            ' Create DataTable
            Dim dt As New DataTable()

            ' Use row 2 as column names
            For col = 1 To usedRange.Columns.Count
                Dim headerVal As Object = usedRange.Cells(2, col).Value
                dt.Columns.Add(If(headerVal IsNot Nothing, headerVal.ToString(), "Column" & col))
            Next

            ' Data starts from row 3
            For row = 3 To usedRange.Rows.Count
                Dim newRow As DataRow = dt.NewRow()
                For col = 1 To usedRange.Columns.Count
                    Dim val As Object = usedRange.Cells(row, col).Value
                    newRow(col - 1) = If(val IsNot Nothing, val.ToString(), "")
                Next
                dt.Rows.Add(newRow)
            Next


            ' Bind data to UI controls
            DataTable.Visible = True
            DataTable.DataSource = dt

            ' Release COM objects
            xlWorkbook.Close(False)
            xlApp.Quit()
            ReleaseObject(usedRange)
            ReleaseObject(xlSheet)
            ReleaseObject(xlWorkbook)
            ReleaseObject(xlApp)

        Catch ex As Exception
            MessageBox.Show("Failed to load Excel: " & ex.Message)
        End Try
    End Sub



    Private Sub btnOpenFile_MouseDown(sender As Object, e As MouseEventArgs) Handles btnOpenFile.MouseDown
        If e.Button = MouseButtons.Right Then
            If System.IO.File.Exists(excelFilePath) Then
                Process.Start(excelFilePath)
            Else
                MessageBox.Show("Please select a valid Excel file")
            End If
        End If
    End Sub



    Private Sub btnOpenFile_Click(sender As Object, e As EventArgs) Handles btnOpenFile.Click
        Dim ofd As New OpenFileDialog()
        ofd.Filter = "Excel Files|*.xlsx;*.xls"
        If ofd.ShowDialog() = DialogResult.OK Then
            excelFilePath = ofd.FileName
            lblFilePath.Text = excelFilePath
        End If

        ' Optional: call loading helper here
        'LoadExcelToDataTableControl(excelFilePath)

        If String.IsNullOrWhiteSpace(excelFilePath) OrElse Not System.IO.File.Exists(excelFilePath) Then
            MessageBox.Show("Please select a valid Excel file.")
            Exit Sub
        End If

        btnShowCharts.Enabled = True
        btnEditPlaceholders.Enabled = True
    End Sub


    Private Function TryLoadExcelData(ByRef dt As DataTable, ByRef measurements As List(Of Measurement)) As Boolean
        dt = Nothing
        measurements = New List(Of Measurement)

        If String.IsNullOrWhiteSpace(excelFilePath) OrElse Not System.IO.File.Exists(excelFilePath) Then
            MessageBox.Show("Please select a valid Excel file.")
            Return False
        End If


        ' Validate user input
        Dim rowDist, colFreq, rowStart, rowEnd, colStart, colEnd As Integer
        Try
            rowDist = Integer.Parse(txtRowDist.Text.Trim())
            colFreq = Integer.Parse(txtColFreq.Text.Trim())
            rowStart = Integer.Parse(txtRowStart.Text.Trim())
            rowEnd = Integer.Parse(txtRowEnd.Text.Trim())
            colStart = Integer.Parse(txtColStart.Text.Trim())
            colEnd = Integer.Parse(txtColEnd.Text.Trim())

            If rowStart > rowEnd Or colStart > colEnd Then
                MessageBox.Show("Start row/col must be less than or equal to end row/col.")
                Return False
            End If

            If rowDist < 1 Or colFreq < 1 Then
                MessageBox.Show("RowDist and ColFreq must be greater than 0.")
                Return False
            End If
        Catch ex As Exception
            MessageBox.Show("Invalid input: All fields must be integers.")
            Return False
        End Try

        ' Initialize Excel objects
        Dim xlApp As Excel.Application = Nothing
        Dim xlWorkbook As Excel.Workbook = Nothing
        Dim xlSheet As Excel.Worksheet = Nothing

        Try
            xlApp = New Excel.Application
            xlWorkbook = xlApp.Workbooks.Open(excelFilePath)
            xlSheet = CType(xlWorkbook.Sheets(1), Excel.Worksheet)

            ' Read distance column
            Dim distances As New List(Of Double)
            For c = colStart To colEnd
                Dim cellVal As Object = xlSheet.Cells(rowDist, c).Value
                distances.Add(If(IsNumeric(cellVal), CDbl(cellVal), Double.NaN))
            Next

            ' Read frequency column
            Dim frequencies As New List(Of Double)
            For r = rowStart To rowEnd
                Dim cellVal As Object = xlSheet.Cells(r, colFreq).Value
                frequencies.Add(If(IsNumeric(cellVal), CDbl(cellVal), Double.NaN))
            Next

            ' Create DataTable for binding
            dt = New DataTable()
            dt.Columns.Add("Freq / Dist")
            Dim colNames As New HashSet(Of String)
            For Each d In distances
                Dim colName As String = If(Double.IsNaN(d), "?", d.ToString())
                If Not colNames.Contains(colName) Then
                    dt.Columns.Add(colName)
                    colNames.Add(colName)
                Else
                    dt.Columns.Add(colName & "_dup")
                End If
            Next

            ' Fill DataTable with rows
            For i = 0 To frequencies.Count - 1
                Dim row As DataRow = dt.NewRow()
                row(0) = frequencies(i)
                For j = 0 To distances.Count - 1
                    Dim cell = xlSheet.Cells(rowStart + i, colStart + j)
                    Dim val = If(cell IsNot Nothing, cell.Value, "")
                    row(j + 1) = If(IsNumeric(val), val.ToString(), "")
                Next
                dt.Rows.Add(row)
            Next

            ' Fill in-memory chartData list
            For i = 0 To frequencies.Count - 1
                For j = 0 To distances.Count - 1
                    Dim cell = xlSheet.Cells(rowStart + i, colStart + j)
                    If cell IsNot Nothing AndAlso IsNumeric(cell.Value) Then
                        Dim m As New Measurement()
                        m.Frequency = frequencies(i)
                        m.Distance = distances(j)
                        m.Value = CDbl(cell.Value)
                        measurements.Add(m)
                    End If
                Next
            Next

            Return True

        Catch ex As Exception
            MessageBox.Show("Error reading Excel: " & ex.Message)
            Return False

        Finally
            If xlWorkbook IsNot Nothing Then xlWorkbook.Close(False)
            If xlApp IsNot Nothing Then xlApp.Quit()
            ReleaseObject(xlSheet)
            ReleaseObject(xlWorkbook)
            ReleaseObject(xlApp)
        End Try
    End Function


    Private Sub btnLoadData_Click(sender As Object, e As EventArgs) Handles btnLoadData.Click
        Dim dt As New DataTable()
        Dim results As New List(Of Measurement)

        If Not TryLoadExcelData(dt, results) Then
            Exit Sub
        End If

        DataGridView1.DataSource = dt
        chartData = results
    End Sub



    Private Sub ReleaseObject(ByVal obj As Object)
        Try
            System.Runtime.InteropServices.Marshal.ReleaseComObject(obj)
            obj = Nothing
        Catch
            obj = Nothing
        Finally
            GC.Collect()
        End Try
    End Sub



    Private Sub AddCurve(name As String, xVals As List(Of Double), yVals As List(Of Double), lineColor As Color, Optional marker As Boolean = False, Optional dash As DataVisualization.Charting.ChartDashStyle = DataVisualization.Charting.ChartDashStyle.Solid)
        Dim series As New DataVisualization.Charting.Series(name)
        series.ChartType = DataVisualization.Charting.SeriesChartType.Spline
        series.BorderWidth = 2
        series.Color = lineColor
        series.BorderDashStyle = dash ' Allow dashed grid lines

        If marker Then
            series.MarkerStyle = DataVisualization.Charting.MarkerStyle.Circle
            series.MarkerSize = 7
            series.MarkerColor = lineColor
        End If

        For i = 0 To xVals.Count - 1
            series.Points.AddXY(xVals(i), yVals(i))
        Next

        chartDisplay.Series.Add(series)
    End Sub



    Private Sub IncreaseChartFontSize(ByVal chart As DataVisualization.Charting.Chart, Optional ByVal fontSize As Single = -1.0F)
        Dim newFont As Font

        ' Slightly increase base font size
        If fontSize <= 0 Then
            Dim baseFont As Font = chart.Legends(0).Font
            newFont = New Font(baseFont.FontFamily, baseFont.Size + 1.0F)
        Else
            newFont = New Font("Arial", fontSize)
        End If

        ' Configure legend font
        For Each legend As DataVisualization.Charting.Legend In chart.Legends
            legend.Font = newFont
        Next

        ' Configure title font
        For Each title As DataVisualization.Charting.Title In chart.Titles
            title.Font = newFont
        Next

        ' Configure axis fonts
        For Each area As DataVisualization.Charting.ChartArea In chart.ChartAreas
            area.AxisX.LabelStyle.Font = newFont
            area.AxisY.LabelStyle.Font = newFont
            area.AxisX.TitleFont = newFont
            area.AxisY.TitleFont = newFont
        Next

        ' Apply font to all series (for labels)
        For Each series As DataVisualization.Charting.Series In chart.Series
            series.Font = newFont
        Next
    End Sub



    Private Async Sub btnShowCharts_Click(sender As Object, e As EventArgs) Handles btnShowCharts.Click
        Dim dt As New DataTable()
        Dim results As New List(Of Measurement)

        If Not TryLoadExcelData(dt, results) Then Exit Sub




        ' Read font size from textbox, clamp between 8 and 40
        Dim fontSize As Single
        If Single.TryParse(txtFontSize.Text, fontSize) AndAlso fontSize >= 8 AndAlso fontSize <= 40 Then
            IncreaseChartFontSize(chartDisplay, fontSize)
        Else
            IncreaseChartFontSize(chartDisplay, 14.0F) ' Default size 14
        End If




        DataGridView1.DataSource = dt
        chartData = results

        If chartData.Count = 0 Then
            MessageBox.Show("No data loaded.")
            Exit Sub
        End If

        Dim freqGroups = chartData _
                .GroupBy(Function(m) m.Frequency) _
                .OrderBy(Function(g) g.Key) _
                .ToList()

        ' Create temp folder
        sessionTimestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss")
        Dim excelName As String = System.IO.Path.GetFileNameWithoutExtension(excelFilePath)
        outputFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{excelName}_{sessionTimestamp}")

        If Not System.IO.Directory.Exists(outputFolder) Then
            System.IO.Directory.CreateDirectory(outputFolder)
        End If

        For Each group In freqGroups
            Dim points = group.OrderBy(Function(x) x.Distance).ToList()
            Dim lref = FitLref(points)

            ' Build theoretical, upper, lower curves
            Dim distances = points.Select(Function(p) p.Distance).ToList()
            Dim theoretical = distances.Select(Function(d) lref - 20 * Math.Log10(d / d0)).ToList()
            Dim upper = theoretical.Select(Function(v) v + toleranceDb).ToList()
            Dim lower = theoretical.Select(Function(v) v - toleranceDb).ToList()
            Dim measured = points.Select(Function(p) p.Value).ToList()

            ' Check whether any value exceeds the limit
            Dim isFail As Boolean = False
            For i = 0 To measured.Count - 1
                If measured(i) > upper(i) Or measured(i) < lower(i) Then
                    isFail = True
                    Exit For
                End If
            Next

            ' Refresh chart data binding
            chartDisplay.Series.Clear()
            chartDisplay.Annotations.Clear()

            Dim area = chartDisplay.ChartAreas("Main")
            area.AxisX.Title = "Distance (m)"
            area.AxisY.Title = "Sound Pressure Level (dB)"

            Dim allY = theoretical.Concat(upper).Concat(lower).Concat(measured).ToList()
            area.AxisY.Minimum = Math.Floor(allY.Min()) - 1
            area.AxisY.Maximum = Math.Ceiling(allY.Max()) + 1
            area.AxisY.Interval = 2

            area.AxisX.Minimum = distances.Min()
            area.AxisX.Maximum = distances.Max()
            area.AxisX.MajorGrid.LineDashStyle = DataVisualization.Charting.ChartDashStyle.Dot
            area.AxisY.MajorGrid.LineDashStyle = DataVisualization.Charting.ChartDashStyle.Dot

            ' Add Series
            ' Add Series
            AddCurve("Measured", distances, measured, If(isFail, Color.Red, Color.Blue), marker:=True)
            AddCurve("Theoretical", distances, theoretical, Color.Black)
            AddCurve("Upper Limit", distances, upper, Color.DarkGray, dash:=DataVisualization.Charting.ChartDashStyle.Dash)
            AddCurve("Lower Limit", distances, lower, Color.DarkGray, dash:=DataVisualization.Charting.ChartDashStyle.Dash)

            ' Set chart title text directly
            Dim title = $"Freq: {group.Key} Hz"
            If isFail Then title &= " ⚠ Out of Tolerance"
            chartDisplay.Titles(0).Text = title

            ' Save chart image to file
            Dim freqHz As String = group.Key.ToString().Replace(" ", "").Replace(".", "_")
            Dim filename As String = $"{freqHz}Hz.png"
            Dim filepath As String = System.IO.Path.Combine(outputFolder, filename)
            chartDisplay.SaveImage(filepath, DataVisualization.Charting.ChartImageFormat.Png)

            savedChartPaths.Add(filepath)

            Await Task.Delay(100)
        Next

        btnGenerateReport.Enabled = True
    End Sub



    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        txtRowDist.Text = "2"
        txtColFreq.Text = "2"
        txtRowStart.Text = "6"
        txtRowEnd.Text = "32"
        txtColStart.Text = "4"
        txtColEnd.Text = "9"
        txtFontSize.Text = "14"

        btnShowCharts.Enabled = False
        btnEditPlaceholders.Enabled = False
        btnGenerateReport.Enabled = False

        ' Initialize chart control layout
        chartDisplay.Series.Clear()
        chartDisplay.ChartAreas.Clear()
        chartDisplay.Legends.Clear()
        chartDisplay.Titles.Clear()

        chartDisplay.ChartAreas.Add("Main")
        chartDisplay.Legends.Add("Legend")
        chartDisplay.Titles.Add("")

        ' Position legend at top-left
        With chartDisplay.Legends("Legend")
            .Docking = DataVisualization.Charting.Docking.Top
            .Alignment = StringAlignment.Near
        End With

        ' Apply consistent font size
        'IncreaseChartFontSize(txtFontSize, 16.0F)
        ' Read font size from textbox, clamp between 8 and 40
        Dim fontSize As Single
        If Single.TryParse(chartDisplay.Text, fontSize) AndAlso fontSize >= 8 AndAlso fontSize <= 40 Then
            IncreaseChartFontSize(chartDisplay, fontSize)
        Else
            IncreaseChartFontSize(chartDisplay, 14.0F) ' Default size 14
        End If



        'chartDisplay.Location = New Point(96, 116)
        'chartDisplay.Size = New Size(1235, 719)
    End Sub



    Private Sub btnGenerateReport_MouseDown(sender As Object, e As MouseEventArgs) Handles btnGenerateReport.MouseDown
        If e.Button = MouseButtons.Right Then
            If Not String.IsNullOrEmpty(excelFilePath) AndAlso System.IO.File.Exists(excelFilePath) Then
                ' Open folder and select the file
                Process.Start("explorer.exe", "/select,""" & excelFilePath & """")
            Else
                MessageBox.Show("Excel file path is invalid.")
            End If
        End If
    End Sub




    Private Sub btnEditPlaceholders_Click(sender As Object, e As EventArgs) Handles btnEditPlaceholders.Click
        If String.IsNullOrWhiteSpace(excelFilePath) OrElse Not System.IO.File.Exists(excelFilePath) Then
            MessageBox.Show("Please select a valid Excel file.")
            Exit Sub
        End If


        Dim excelDir As String = System.IO.Path.GetDirectoryName(excelFilePath)
        Dim templatePath As String = System.IO.Path.Combine(excelDir, "reporttemplate.docx")


        rulesIniPath = IO.Path.Combine(IO.Path.GetDirectoryName(templatePath), "rules.ini")

        ' Step 1: scan placeholders from template
        Dim phList = GetPlaceholdersFromTemplate(templatePath)
        If phList Is Nothing OrElse phList.Count = 0 Then
            'MsgBox("No placeholders found in template: " & templatePath, vbExclamation, "Generate Report")
            Exit Sub
        End If

        ' Step 2: read default values from rules.ini
        Dim defaults = LoadRules()

        ' Step 3: show dialog for editing placeholders
        Dim dlg As New DlgPlaceholders(phList, defaults)
        If dlg.ShowDialog() = DialogResult.OK Then
        End If
    End Sub







    Private Sub btnGenerateReport_Click(sender As Object, e As EventArgs) Handles btnGenerateReport.Click
        If excelFilePath = "" Or sessionTimestamp = "" Or savedChartPaths.Count = 0 Then
            MessageBox.Show("Please run 'Show Charts' first.")
            Exit Sub
        End If


        If gPlaceholderMap IsNot Nothing AndAlso gPlaceholderMap.Count > 0 Then
        Else
            Dim ans = MsgBox("Some placeholders [like this] are not defined." & vbCrLf &
                     "Please click 'Edit Placeholder' first." & vbCrLf &
                     "Do you want to continue?", vbYesNo + vbQuestion, "Generate Report")
            If ans = vbNo Then Exit Sub
        End If


        Try
            ' Prepare paths
            Dim excelDir As String = System.IO.Path.GetDirectoryName(excelFilePath)
            Dim excelName As String = System.IO.Path.GetFileNameWithoutExtension(excelFilePath)
            Dim templatePath As String = System.IO.Path.Combine(excelDir, "reporttemplate.docx")
            Dim chartFolder As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{excelName}_{sessionTimestamp}")
            Dim reportOutputPath As String = System.IO.Path.Combine(excelDir, $"{sessionTimestamp}.docx")

            ' Check for template
            If Not System.IO.File.Exists(templatePath) Then
                MessageBox.Show("Template not found: " & templatePath)
                Exit Sub
            End If

            ' Check for chart folder
            If Not System.IO.Directory.Exists(chartFolder) Then
                MessageBox.Show("Chart folder not found: " & chartFolder)
                Exit Sub
            End If

            ' Start Word
            Dim wordApp As New Microsoft.Office.Interop.Word.Application
            Dim wordDoc As Microsoft.Office.Interop.Word.Document = wordApp.Documents.Open(templatePath)
            wordApp.Visible = False

            ' First pass: replace placeholders in body and headers/footers
            If gPlaceholderMap IsNot Nothing AndAlso gPlaceholderMap.Count > 0 Then
                ' Body
                For Each kv In gPlaceholderMap
                    With wordDoc.Content.Find
                        .ClearFormatting()
                        .Replacement.ClearFormatting()
                        .Text = kv.Key
                        .Replacement.Text = kv.Value
                        .Execute(Replace:=Microsoft.Office.Interop.Word.WdReplace.wdReplaceAll)
                    End With
                Next

                ' Headers and footers
                For Each sec As Microsoft.Office.Interop.Word.Section In wordDoc.Sections
                    For Each hf As Microsoft.Office.Interop.Word.HeaderFooter In sec.Headers
                        If hf IsNot Nothing Then
                            For Each kv In gPlaceholderMap
                                With hf.Range.Find
                                    .ClearFormatting()
                                    .Replacement.ClearFormatting()
                                    .Text = kv.Key
                                    .Replacement.Text = kv.Value
                                    .Execute(Replace:=Microsoft.Office.Interop.Word.WdReplace.wdReplaceAll)
                                End With
                            Next
                        End If
                    Next
                    For Each hf As Microsoft.Office.Interop.Word.HeaderFooter In sec.Footers
                        If hf IsNot Nothing Then
                            For Each kv In gPlaceholderMap
                                With hf.Range.Find
                                    .ClearFormatting()
                                    .Replacement.ClearFormatting()
                                    .Text = kv.Key
                                    .Replacement.Text = kv.Value
                                    .Execute(Replace:=Microsoft.Office.Interop.Word.WdReplace.wdReplaceAll)
                                End With
                            Next
                        End If
                    Next
                Next
            End If
            ' Placeholder replacement finished

            ' Find the paragraph containing the heading
            Dim foundRange As Microsoft.Office.Interop.Word.Range = Nothing
            For Each para As Microsoft.Office.Interop.Word.Paragraph In wordDoc.Paragraphs
                Dim text As String = para.Range.Text.Trim()
                If text.StartsWith("Anechoic Testing Results Graphs") Then
                    foundRange = para.Range
                    Exit For
                End If
            Next

            If foundRange Is Nothing Then
                MessageBox.Show("Could not find 'Anechoic Testing Results Graphs' in the Word template.")
                wordDoc.Close(False)
                wordApp.Quit()
                Exit Sub
            End If

            ' Move insertion point after the target paragraph
            foundRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
            Dim insertRange As Microsoft.Office.Interop.Word.Range = foundRange.Duplicate

            ' Insert each image
            For Each imgPath In savedChartPaths
                insertRange.InsertParagraphAfter()
                insertRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)

                ' Insert the picture and get the shape reference
                Dim shape As Microsoft.Office.Interop.Word.InlineShape = insertRange.InlineShapes.AddPicture(
                FileName:=imgPath,
                LinkToFile:=False,
                SaveWithDocument:=True
            )

                ' Insert line break after image
                insertRange = shape.Range.Duplicate
                insertRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
                insertRange.InsertParagraphAfter()
                insertRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
            Next

            ' Save the final report
            wordDoc.SaveAs2(reportOutputPath)

            ' Export PDF
            Dim pdfOutputPath As String = System.IO.Path.ChangeExtension(reportOutputPath, "pdf")
            wordDoc.ExportAsFixedFormat(
            OutputFileName:=pdfOutputPath,
            ExportFormat:=Microsoft.Office.Interop.Word.WdExportFormat.wdExportFormatPDF,
            OpenAfterExport:=False,
            OptimizeFor:=Microsoft.Office.Interop.Word.WdExportOptimizeFor.wdExportOptimizeForPrint,
            Item:=Microsoft.Office.Interop.Word.WdExportItem.wdExportDocumentContent,
            IncludeDocProps:=True,
            KeepIRM:=True,
            CreateBookmarks:=Microsoft.Office.Interop.Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks,
            DocStructureTags:=True,
            BitmapMissingFonts:=True,
            UseISO19005_1:=False
        )

            wordDoc.Close()
            wordApp.Quit()

            MessageBox.Show("Report generated: " & reportOutputPath)

        Catch ex As Exception
            MessageBox.Show("Error generating report: " & ex.Message)
        End Try
    End Sub


End Class
