Imports System.Globalization
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>
''' Strict parsing of what the user types. Full-width digits from a Japanese IME are read as
''' ordinary digits, "1,500" is 1500 (never 1), and anything else is rejected so the user is asked again.
''' </summary>
Public Module InputParser
    ''' <summary>
    ''' Largest accepted count (pieces, boxes, sets...).
    ''' </summary>
    Public Const MAX_COUNT As Integer = 99999

    ' 12, 1500, 1,500 (ASCII digits only, after NormalizeInput)
    Private ReadOnly CountPattern As New Regex("^(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)$", RegexOptions.CultureInvariant)

    ''' <summary>
    ''' Turn full-width digits, comma, dot and spaces into ASCII, then trim.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <returns>Normalized text, never Nothing.</returns>
    Public Function NormalizeInput(text As String) As String
        If text Is Nothing Then
            Return ""
        End If
        Dim sb As New StringBuilder(text.Length)
        For Each c In text
            Select Case c
                Case "０"c To "９"c
                    sb.Append(ChrW(AscW(c) - AscW("０"c) + AscW("0"c)))
                Case "，"c, "、"c
                    sb.Append(","c)
                Case "．"c
                    sb.Append("."c)
                Case "　"c
                    sb.Append(" "c)
                Case Else
                    sb.Append(c)
            End Select
        Next
        Return sb.ToString().Trim()
    End Function

    ''' <summary>
    ''' Read a count: a whole number from 0 to MAX_COUNT. Empty input means 0.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <param name="count">The count when valid, otherwise 0.</param>
    ''' <returns>True when valid.</returns>
    Public Function ParseCount(text As String, ByRef count As Integer) As Boolean
        count = 0
        Dim s = NormalizeInput(text)
        If s.Length = 0 Then
            Return True
        End If
        If Not CountPattern.IsMatch(s) Then
            Return False
        End If
        Dim n As Long
        If Not Long.TryParse(s, NumberStyles.AllowThousands, CultureInfo.InvariantCulture, n) OrElse n > MAX_COUNT Then
            Return False
        End If
        count = CInt(n)
        Return True
    End Function

    ''' <summary>
    ''' Read a yes/no answer typed as 1 or 0 (full-width accepted). Empty input is not an answer.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <param name="yes">True for 1, False for 0.</param>
    ''' <returns>True when the answer is 0 or 1.</returns>
    Public Function ParseYesNo(text As String, ByRef yes As Boolean) As Boolean
        yes = False
        Select Case NormalizeInput(text)
            Case "1"
                yes = True
                Return True
            Case "0"
                Return True
            Case Else
                Return False
        End Select
    End Function
End Module
