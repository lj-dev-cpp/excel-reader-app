
Public Class DlgPlaceholders
    Private placeholders As List(Of String)
    Private defaults As Dictionary(Of String, String)

    Public Sub New(phList As List(Of String), defaultsFromIni As Dictionary(Of String, String))
        InitializeComponent()
        placeholders = phList
        defaults = defaultsFromIni
    End Sub

    'Private Sub DlgPlaceholders_Load(sender As Object, e As EventArgs) Handles MyBase.Load
    '    dgvPlaceholders.Columns.Clear()
    '    dgvPlaceholders.Columns.Add("Placeholder", "Placeholder")
    '    dgvPlaceholders.Columns(0).ReadOnly = True
    '    dgvPlaceholders.Columns.Add("Value", "Value")

    '    For Each ph In placeholders
    
    '        If defaults.ContainsKey(ph) Then val = defaults(ph)
    '        dgvPlaceholders.Rows.Add(ph, val)
    '    Next
    '    dgvPlaceholders.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
    'End Sub

    Private Sub DlgPlaceholders_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        dgvPlaceholders.Columns.Clear()
        dgvPlaceholders.Columns.Add("Placeholder", "Placeholder")
        dgvPlaceholders.Columns(0).ReadOnly = True
        dgvPlaceholders.Columns.Add("Value", "Value")

        Dim todayStr As String = DateTime.Now.ToString("yyyy-MM-dd")  ' Date format used for date placeholders

        For Each ph In placeholders
            Dim val As String
            If gPlaceholderMap IsNot Nothing AndAlso gPlaceholderMap.ContainsKey(ph) Then
                val = gPlaceholderMap(ph)  ' Use value already stored in the map if present
            ElseIf defaults IsNot Nothing AndAlso defaults.ContainsKey(ph) Then
                val = defaults(ph)         ' rules.ini
            Else
                ' For DATE / DATE2 / DATE3 use today's date
                If String.Equals(ph, "[DATE]", StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(ph, "[DATE2]", StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(ph, "[DATE3]", StringComparison.OrdinalIgnoreCase) Then
                    val = todayStr
                Else
                    val = ph
                End If
            End If
            dgvPlaceholders.Rows.Add(ph, val)
        Next

        dgvPlaceholders.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
    End Sub



    Private Sub btnOK_Click(sender As Object, e As EventArgs) Handles btnOK.Click
        gPlaceholderMap.Clear()
        For Each row As DataGridViewRow In dgvPlaceholders.Rows
            If row.IsNewRow Then Continue For
            Dim ph As String = row.Cells(0).Value.ToString()
            Dim val As String = ""
            If row.Cells(1).Value IsNot Nothing Then val = row.Cells(1).Value.ToString()
            gPlaceholderMap(ph) = val
        Next
        Me.DialogResult = DialogResult.OK
        Me.Close()
    End Sub

    Private Sub btnCancel_Click(sender As Object, e As EventArgs) Handles btnCancel.Click
        Me.DialogResult = DialogResult.Cancel
        Me.Close()
    End Sub
End Class

