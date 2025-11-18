<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Form1
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Dim ChartArea3 As System.Windows.Forms.DataVisualization.Charting.ChartArea = New System.Windows.Forms.DataVisualization.Charting.ChartArea()
        Dim Legend3 As System.Windows.Forms.DataVisualization.Charting.Legend = New System.Windows.Forms.DataVisualization.Charting.Legend()
        Dim Series3 As System.Windows.Forms.DataVisualization.Charting.Series = New System.Windows.Forms.DataVisualization.Charting.Series()
        Me.btnOpenFile = New System.Windows.Forms.Button()
        Me.btnLoadData = New System.Windows.Forms.Button()
        Me.DataGridView1 = New System.Windows.Forms.DataGridView()
        Me.Label1 = New System.Windows.Forms.Label()
        Me.txtRowDist = New System.Windows.Forms.TextBox()
        Me.txtColFreq = New System.Windows.Forms.TextBox()
        Me.Label2 = New System.Windows.Forms.Label()
        Me.txtRowStart = New System.Windows.Forms.TextBox()
        Me.Label3 = New System.Windows.Forms.Label()
        Me.txtRowEnd = New System.Windows.Forms.TextBox()
        Me.Label4 = New System.Windows.Forms.Label()
        Me.txtColStart = New System.Windows.Forms.TextBox()
        Me.Label5 = New System.Windows.Forms.Label()
        Me.txtColEnd = New System.Windows.Forms.TextBox()
        Me.Label6 = New System.Windows.Forms.Label()
        Me.lblFilePath = New System.Windows.Forms.Label()
        Me.chartDisplay = New System.Windows.Forms.DataVisualization.Charting.Chart()
        Me.btnShowCharts = New System.Windows.Forms.Button()
        Me.btnGenerateReport = New System.Windows.Forms.Button()
        Me.DataTable = New System.Windows.Forms.DataGridView()
        Me.Label7 = New System.Windows.Forms.Label()
        Me.txtFontSize = New System.Windows.Forms.TextBox()
        Me.btnEditPlaceholders = New System.Windows.Forms.Button()
        CType(Me.DataGridView1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.chartDisplay, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataTable, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'btnOpenFile
        '
        Me.btnOpenFile.Location = New System.Drawing.Point(28, 55)
        Me.btnOpenFile.Name = "btnOpenFile"
        Me.btnOpenFile.Size = New System.Drawing.Size(135, 33)
        Me.btnOpenFile.TabIndex = 0
        Me.btnOpenFile.Text = "Browse Excel File"
        Me.btnOpenFile.UseVisualStyleBackColor = True
        '
        'btnLoadData
        '
        Me.btnLoadData.Location = New System.Drawing.Point(169, 83)
        Me.btnLoadData.Name = "btnLoadData"
        Me.btnLoadData.Size = New System.Drawing.Size(169, 33)
        Me.btnLoadData.TabIndex = 1
        Me.btnLoadData.Text = "Load and Show Data"
        Me.btnLoadData.UseVisualStyleBackColor = True
        Me.btnLoadData.Visible = False
        '
        'DataGridView1
        '
        Me.DataGridView1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.DataGridView1.Location = New System.Drawing.Point(12, 116)
        Me.DataGridView1.Name = "DataGridView1"
        Me.DataGridView1.RowHeadersWidth = 51
        Me.DataGridView1.RowTemplate.Height = 24
        Me.DataGridView1.Size = New System.Drawing.Size(62, 51)
        Me.DataGridView1.TabIndex = 2
        Me.DataGridView1.Visible = False
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(24, 12)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(110, 17)
        Me.Label1.TabIndex = 3
        Me.Label1.Text = "Row of Distance"
        '
        'txtRowDist
        '
        Me.txtRowDist.Location = New System.Drawing.Point(140, 9)
        Me.txtRowDist.Name = "txtRowDist"
        Me.txtRowDist.Size = New System.Drawing.Size(66, 22)
        Me.txtRowDist.TabIndex = 4
        '
        'txtColFreq
        '
        Me.txtColFreq.Location = New System.Drawing.Point(313, 9)
        Me.txtColFreq.Name = "txtColFreq"
        Me.txtColFreq.Size = New System.Drawing.Size(66, 22)
        Me.txtColFreq.TabIndex = 5
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(234, 12)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(77, 17)
        Me.Label2.TabIndex = 6
        Me.Label2.Text = "Col of Freq"
        '
        'txtRowStart
        '
        Me.txtRowStart.Location = New System.Drawing.Point(496, 9)
        Me.txtRowStart.Name = "txtRowStart"
        Me.txtRowStart.Size = New System.Drawing.Size(66, 22)
        Me.txtRowStart.TabIndex = 5
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(423, 12)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(69, 17)
        Me.Label3.TabIndex = 6
        Me.Label3.Text = "Row Start"
        '
        'txtRowEnd
        '
        Me.txtRowEnd.Location = New System.Drawing.Point(669, 9)
        Me.txtRowEnd.Name = "txtRowEnd"
        Me.txtRowEnd.Size = New System.Drawing.Size(66, 22)
        Me.txtRowEnd.TabIndex = 5
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(602, 12)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(64, 17)
        Me.Label4.TabIndex = 6
        Me.Label4.Text = "Row End"
        '
        'txtColStart
        '
        Me.txtColStart.Location = New System.Drawing.Point(836, 9)
        Me.txtColStart.Name = "txtColStart"
        Me.txtColStart.Size = New System.Drawing.Size(66, 22)
        Me.txtColStart.TabIndex = 5
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(763, 12)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(62, 17)
        Me.Label5.TabIndex = 6
        Me.Label5.Text = "Col Start"
        '
        'txtColEnd
        '
        Me.txtColEnd.Location = New System.Drawing.Point(991, 9)
        Me.txtColEnd.Name = "txtColEnd"
        Me.txtColEnd.Size = New System.Drawing.Size(66, 22)
        Me.txtColEnd.TabIndex = 5
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(924, 12)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(57, 17)
        Me.Label6.TabIndex = 6
        Me.Label6.Text = "Col End"
        '
        'lblFilePath
        '
        Me.lblFilePath.AutoSize = True
        Me.lblFilePath.Location = New System.Drawing.Point(184, 63)
        Me.lblFilePath.Name = "lblFilePath"
        Me.lblFilePath.Size = New System.Drawing.Size(0, 17)
        Me.lblFilePath.TabIndex = 7
        '
        'chartDisplay
        '
        ChartArea3.Name = "ChartArea1"
        Me.chartDisplay.ChartAreas.Add(ChartArea3)
        Legend3.Name = "Legend1"
        Me.chartDisplay.Legends.Add(Legend3)
        Me.chartDisplay.Location = New System.Drawing.Point(96, 116)
        Me.chartDisplay.Name = "chartDisplay"
        Series3.ChartArea = "ChartArea1"
        Series3.Legend = "Legend1"
        Series3.Name = "Series1"
        Me.chartDisplay.Series.Add(Series3)
        Me.chartDisplay.Size = New System.Drawing.Size(1235, 719)
        Me.chartDisplay.TabIndex = 8
        Me.chartDisplay.Text = "Chart1"
        '
        'btnShowCharts
        '
        Me.btnShowCharts.Location = New System.Drawing.Point(740, 55)
        Me.btnShowCharts.Name = "btnShowCharts"
        Me.btnShowCharts.Size = New System.Drawing.Size(135, 33)
        Me.btnShowCharts.TabIndex = 9
        Me.btnShowCharts.Text = "Show Charts"
        Me.btnShowCharts.UseVisualStyleBackColor = True
        '
        'btnGenerateReport
        '
        Me.btnGenerateReport.Location = New System.Drawing.Point(1092, 55)
        Me.btnGenerateReport.Name = "btnGenerateReport"
        Me.btnGenerateReport.Size = New System.Drawing.Size(135, 33)
        Me.btnGenerateReport.TabIndex = 10
        Me.btnGenerateReport.Text = "Generate Report"
        Me.btnGenerateReport.UseVisualStyleBackColor = True
        '
        'DataTable
        '
        Me.DataTable.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.DataTable.Location = New System.Drawing.Point(12, 231)
        Me.DataTable.Name = "DataTable"
        Me.DataTable.RowHeadersWidth = 51
        Me.DataTable.RowTemplate.Height = 24
        Me.DataTable.Size = New System.Drawing.Size(50, 73)
        Me.DataTable.TabIndex = 11
        Me.DataTable.Visible = False
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(1094, 12)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(61, 17)
        Me.Label7.TabIndex = 6
        Me.Label7.Text = "font size"
        '
        'txtFontSize
        '
        Me.txtFontSize.Location = New System.Drawing.Point(1161, 9)
        Me.txtFontSize.Name = "txtFontSize"
        Me.txtFontSize.Size = New System.Drawing.Size(66, 22)
        Me.txtFontSize.TabIndex = 5
        '
        'btnEditPlaceholders
        '
        Me.btnEditPlaceholders.Location = New System.Drawing.Point(916, 55)
        Me.btnEditPlaceholders.Name = "btnEditPlaceholders"
        Me.btnEditPlaceholders.Size = New System.Drawing.Size(135, 33)
        Me.btnEditPlaceholders.TabIndex = 9
        Me.btnEditPlaceholders.Text = "Edit Placeholder"
        Me.btnEditPlaceholders.UseVisualStyleBackColor = True
        '
        'Form1
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(1390, 981)
        Me.Controls.Add(Me.DataTable)
        Me.Controls.Add(Me.btnGenerateReport)
        Me.Controls.Add(Me.btnEditPlaceholders)
        Me.Controls.Add(Me.btnShowCharts)
        Me.Controls.Add(Me.chartDisplay)
        Me.Controls.Add(Me.lblFilePath)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.txtFontSize)
        Me.Controls.Add(Me.txtColEnd)
        Me.Controls.Add(Me.txtRowEnd)
        Me.Controls.Add(Me.txtColStart)
        Me.Controls.Add(Me.txtRowStart)
        Me.Controls.Add(Me.txtColFreq)
        Me.Controls.Add(Me.txtRowDist)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.DataGridView1)
        Me.Controls.Add(Me.btnLoadData)
        Me.Controls.Add(Me.btnOpenFile)
        Me.Name = "Form1"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.Text = "Excel Auto Report"
        CType(Me.DataGridView1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.chartDisplay, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataTable, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Friend WithEvents btnOpenFile As Button
    Friend WithEvents btnLoadData As Button
    Friend WithEvents DataGridView1 As DataGridView
    Friend WithEvents Label1 As Label
    Friend WithEvents txtRowDist As TextBox
    Friend WithEvents txtColFreq As TextBox
    Friend WithEvents Label2 As Label
    Friend WithEvents txtRowStart As TextBox
    Friend WithEvents Label3 As Label
    Friend WithEvents txtRowEnd As TextBox
    Friend WithEvents Label4 As Label
    Friend WithEvents txtColStart As TextBox
    Friend WithEvents Label5 As Label
    Friend WithEvents txtColEnd As TextBox
    Friend WithEvents Label6 As Label
    Friend WithEvents lblFilePath As Label
    Friend WithEvents chartDisplay As DataVisualization.Charting.Chart
    Friend WithEvents btnShowCharts As Button
    Friend WithEvents btnGenerateReport As Button
    Friend WithEvents DataTable As DataGridView
    Friend WithEvents Label7 As Label
    Friend WithEvents txtFontSize As TextBox
    Friend WithEvents btnEditPlaceholders As Button
End Class
