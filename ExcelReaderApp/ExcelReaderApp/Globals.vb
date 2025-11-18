Imports System.Collections.Generic
Imports Microsoft.Office.Interop

Module Globals
    ' Global placeholder map
    Public gPlaceholderMap As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)

    ' Path to rules.ini (same folder as template)
    Public rulesIniPath As String





    ' Scan [PLACEHOLDER] tags from a Word template
    'Public Function GetPlaceholdersFromTemplate(templatePath As String) As List(Of String)
    '    Dim result As New List(Of String)

    '    Dim wordApp As New Word.Application
    '    Dim wordDoc As Word.Document = Nothing
    '    Try
    '        wordDoc = wordApp.Documents.Open(templatePath, ReadOnly:=True, Visible:=False)

    '        Dim allText As String = wordDoc.Content.Text
    '        Dim matches = System.Text.RegularExpressions.Regex.Matches(allText, "\[[A-Za-z0-9_]+\]")
    '        For Each m As System.Text.RegularExpressions.Match In matches
    '            Dim ph As String = m.Value
    '            If Not result.Contains(ph) Then
    '                result.Add(ph)
    '            End If
    '        Next
    '    Finally
    '        If wordDoc IsNot Nothing Then wordDoc.Close(False)
    '        wordApp.Quit()
    '    End Try

    '    Return result
    'End Function

    Public Function GetPlaceholdersFromTemplate(templatePath As String) As List(Of String)
        Dim result As New List(Of String)()

        ' Basic validation
        ' Basic validation
        If String.IsNullOrWhiteSpace(templatePath) Then
            MsgBox("Template path is empty or null.", vbExclamation, "Invalid Template")
            Return result
        End If

        If Not IO.File.Exists(templatePath) Then
            MsgBox("Template file not found: " & templatePath, vbExclamation, "Invalid Template")
            Return result
        End If

        Dim ext = IO.Path.GetExtension(templatePath).ToLowerInvariant()
        If ext <> ".docx" AndAlso ext <> ".doc" Then
            MsgBox("Unsupported file type (" & ext & "). Only .docx and .doc are supported.", vbExclamation, "Invalid Template")
            Return result
        End If



        Dim wordApp As Microsoft.Office.Interop.Word.Application = Nothing
        Dim wordDoc As Microsoft.Office.Interop.Word.Document = Nothing
        Dim uniq As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim rx As New System.Text.RegularExpressions.Regex("\[[A-Za-z0-9_]+\]",
        System.Text.RegularExpressions.RegexOptions.Compiled)

        Try
            wordApp = New Microsoft.Office.Interop.Word.Application()
            wordApp.Visible = False
            wordApp.DisplayAlerts = Microsoft.Office.Interop.Word.WdAlertLevel.wdAlertsNone

            wordDoc = wordApp.Documents.Open(templatePath, ReadOnly:=True, Visible:=False)

            ' Scan main body and all story ranges
            Dim ranges As New List(Of Microsoft.Office.Interop.Word.Range)
            ranges.Add(wordDoc.Content)
            For Each sr As Microsoft.Office.Interop.Word.Range In wordDoc.StoryRanges
                Dim r As Microsoft.Office.Interop.Word.Range = sr
                While r IsNot Nothing
                    ranges.Add(r)
                    r = r.NextStoryRange
                End While
            Next

            For Each r In ranges
                Dim t As String = If(r IsNot Nothing, r.Text, String.Empty)
                If t.Length = 0 Then Continue For
                For Each m As System.Text.RegularExpressions.Match In rx.Matches(t)
                    uniq.Add(m.Value)
                Next
            Next

            result = uniq.ToList()

        Catch
            ' On error, just return what we have collected
        Finally
            If wordDoc IsNot Nothing Then
                Try : wordDoc.Close(False) : Catch : End Try
                Try : Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc) : Catch : End Try
                wordDoc = Nothing
            End If
            If wordApp IsNot Nothing Then
                Try : wordApp.Quit() : Catch : End Try
                Try : Runtime.InteropServices.Marshal.ReleaseComObject(wordApp) : Catch : End Try
                wordApp = Nothing
            End If
            GC.Collect() : GC.WaitForPendingFinalizers()
        End Try

        Return result
    End Function




    ' Load key=value pairs from rules.ini
    Public Function LoadRules() As Dictionary(Of String, String)
        Dim dict As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        If Not IO.File.Exists(rulesIniPath) Then Return dict

        For Each line In IO.File.ReadAllLines(rulesIniPath)
            Dim t = line.Trim()
            If t = "" OrElse t.StartsWith("#") Then Continue For
            Dim parts = t.Split({"="}, 2, StringSplitOptions.None)
            If parts.Length = 2 Then
                dict("[" & parts(0).Trim() & "]") = parts(1).Trim()
            End If
        Next
        Return dict
    End Function


End Module

