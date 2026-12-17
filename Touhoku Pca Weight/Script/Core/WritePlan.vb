''' <summary>
''' What one write does to a cell.
''' </summary>
Public Enum CellWriteKind
    ''' <summary>A number.</summary>
    Number
    ''' <summary>A number for a weight; the cell is also coloured blue, as before.</summary>
    Weight
    ''' <summary>Text kept exactly as typed (codes keep leading zeros, "=" is not a formula).</summary>
    Text
    ''' <summary>Text that Excel may read as a date or number, as if typed into the cell.</summary>
    General
    ''' <summary>Empty the cell (its whole merged area).</summary>
    Clear
End Enum

''' <summary>
''' One write to the worksheet.
''' </summary>
Public NotInheritable Class CellWrite
    ''' <summary>Cell address, e.g. BA92.</summary>
    Public ReadOnly Property Cell As String

    ''' <summary>Kind of write.</summary>
    Public ReadOnly Property Kind As CellWriteKind

    ''' <summary>Value: Double for Number and Weight, String for Text and General, Nothing for Clear.</summary>
    Public ReadOnly Property Value As Object

    Friend Sub New(cell As String, kind As CellWriteKind, value As Object)
        Me.Cell = cell
        Me.Kind = kind
        Me.Value = value
    End Sub

    Public Overrides Function ToString() As String
        Return $"{Cell} {Kind} {Value}"
    End Function
End Class

''' <summary>
''' Everything the questions produced, kept in memory until it is written to Excel in one go.
''' Nothing here touches Excel, so a failed save never loses what the user typed.
''' </summary>
Public NotInheritable Class WritePlan
    Private ReadOnly _writes As New List(Of CellWrite)

    ''' <summary>Writes in the order they were added.</summary>
    Public ReadOnly Property Writes As IReadOnlyList(Of CellWrite)
        Get
            Return _writes
        End Get
    End Property

    ''' <summary>New name for the worksheet (before it is made safe), or Nothing to keep the name.</summary>
    Public Property SheetName As String

    ''' <summary>Write a number.</summary>
    Public Sub SetNumber(cell As String, value As Double)
        _writes.Add(New CellWrite(cell, CellWriteKind.Number, value))
    End Sub

    ''' <summary>Write a weight and colour the cell.</summary>
    Public Sub SetWeight(cell As String, value As Double)
        _writes.Add(New CellWrite(cell, CellWriteKind.Weight, value))
    End Sub

    ''' <summary>Write text exactly as typed.</summary>
    Public Sub SetText(cell As String, value As String)
        _writes.Add(New CellWrite(cell, CellWriteKind.Text, If(value, "")))
    End Sub

    ''' <summary>Write text that Excel may read as a date or number.</summary>
    Public Sub SetGeneral(cell As String, value As String)
        _writes.Add(New CellWrite(cell, CellWriteKind.General, If(value, "")))
    End Sub

    ''' <summary>Empty a cell.</summary>
    Public Sub Clear(cell As String)
        _writes.Add(New CellWrite(cell, CellWriteKind.Clear, Nothing))
    End Sub

    ''' <summary>Write a count only when it is above 0 (as the app always did).</summary>
    Public Sub SetCount(cell As String, count As Integer)
        If count > 0 Then
            SetNumber(cell, count)
        End If
    End Sub

    ''' <summary>Rebar row: name (AH), weight (CM, coloured) and count (BA), only when the count is above 0. Names are written as before, so "4500" stays a number.</summary>
    Public Sub SetRebar(row As String, name As String, weight As Double, count As Integer)
        If count > 0 Then
            SetGeneral($"AH{row}", name)
            SetWeight($"CM{row}", weight)
            SetNumber($"BA{row}", count)
        End If
    End Sub

    ''' <summary>Rebar row with a title (X).</summary>
    Public Sub SetRebar(row As String, title As String, name As String, weight As Double, count As Integer)
        If count > 0 Then
            SetGeneral($"X{row}", title)
            SetRebar(row, name, weight, count)
        End If
    End Sub

    ''' <summary>Rebar row with a diameter (S) and a title (X).</summary>
    Public Sub SetRebar(row As String, diameter As String, title As String, name As String, weight As Double, count As Integer)
        If count > 0 Then
            SetGeneral($"S{row}", diameter)
            SetRebar(row, title, name, weight, count)
        End If
    End Sub
End Class
