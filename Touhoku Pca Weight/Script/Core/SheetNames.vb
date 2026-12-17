Imports System.Text

''' <summary>
''' Excel worksheet names: at most 31 characters, none of \ / ? * [ ] :, not empty,
''' not starting or ending with an apostrophe, and different from the other sheets.
''' </summary>
Public Module SheetNames
    ''' <summary>Longest name Excel accepts.</summary>
    Public Const MAX_LENGTH As Integer = 31

    Private Const FORBIDDEN As String = "\/?*[]:"

    ''' <summary>
    ''' Make a name Excel accepts: forbidden characters become "_", it is cut to 31 characters,
    ''' and a number is added when another sheet already has the name.
    ''' </summary>
    ''' <param name="wanted">Name the user typed.</param>
    ''' <param name="otherNames">Names of the other sheets in the workbook.</param>
    ''' <param name="fallback">Name to use when nothing is left.</param>
    ''' <returns>A safe, unique name.</returns>
    Public Function SafeSheetName(wanted As String, otherNames As IEnumerable(Of String), Optional fallback As String = "Sheet1") As String
        Dim sb As New StringBuilder()
        For Each c In If(wanted, "")
            If FORBIDDEN.IndexOf(c) >= 0 OrElse Char.IsControl(c) Then
                sb.Append("_"c)
            Else
                sb.Append(c)
            End If
        Next
        Dim name = sb.ToString().Trim().Trim("'"c).Trim()
        If name.Length = 0 Then
            name = fallback
        End If
        name = Cut(name, MAX_LENGTH)

        Dim taken As New HashSet(Of String)(If(otherNames, Enumerable.Empty(Of String)()), StringComparer.OrdinalIgnoreCase)
        If Not taken.Contains(name) Then
            Return name
        End If
        For i = 2 To 999
            Dim suffix = $" ({i})"
            Dim candidate = Cut(name, MAX_LENGTH - suffix.Length).TrimEnd() & suffix
            If Not taken.Contains(candidate) Then
                Return candidate
            End If
        Next
        Return name
    End Function

    ' Cut by text elements so a surrogate pair is never split
    Private Function Cut(s As String, maxLength As Integer) As String
        If s.Length <= maxLength Then
            Return s
        End If
        Dim cutAt = maxLength
        If Char.IsHighSurrogate(s(cutAt - 1)) Then
            cutAt -= 1
        End If
        Return s.Substring(0, cutAt)
    End Function
End Module
