Imports System.Runtime.InteropServices
Imports Microsoft.Office.Interop.Excel

''' <summary>
''' What the app needs to know about a workbook before asking the questions.
''' </summary>
Friend NotInheritable Class WorkbookInfo
    ''' <summary>Worksheet names, in order.</summary>
    Friend ReadOnly Property SheetNames As New List(Of String)

    ''' <summary>1-based index of the sheet that was active when the file was saved.</summary>
    Friend Property ActiveIndex As Integer = 1

    ''' <summary>True when Excel could only open it read-only (open on another PC, or a read-only file).</summary>
    Friend Property IsReadOnly As Boolean
End Class

''' <summary>
''' All Excel work. Each call starts its own hidden Excel and always closes it again,
''' even after an error, so no Excel is left running and no other Excel is touched.
''' </summary>
Friend Module ExcelSession
    ''' <summary>
    ''' Colour of a weight cell, as before.
    ''' </summary>
    Private ReadOnly WEIGHT_COLOR As Integer = RGB(0, 176, 240)

    ''' <summary>
    ''' Read the sheet names and whether the file can be saved.
    ''' </summary>
    ''' <param name="path">Workbook path.</param>
    Friend Function Inspect(path As String) As WorkbookInfo
        Dim info As New WorkbookInfo
        WithWorkbook(path,
            Sub(wb)
                info.IsReadOnly = wb.ReadOnly
                For Each obj In wb.Worksheets
                    info.SheetNames.Add(CType(obj, Worksheet).Name)
                Next
                Dim active = TryCast(wb.ActiveSheet, Worksheet)
                If active IsNot Nothing Then
                    info.ActiveIndex = Math.Max(1, info.SheetNames.IndexOf(active.Name) + 1)
                End If
            End Sub)
        Return info
    End Function

    ''' <summary>
    ''' Write the plan to one worksheet and save the workbook.
    ''' </summary>
    ''' <param name="path">Workbook path.</param>
    ''' <param name="plan">What to write.</param>
    ''' <param name="sheetIndex">1-based worksheet index.</param>
    Friend Sub Apply(path As String, plan As WritePlan, sheetIndex As Integer)
        WithWorkbook(path,
            Sub(wb)
                If wb.ReadOnly Then
                    Throw New InvalidOperationException("ファイルが読み取り専用か、ほかの場所で開かれています。")
                End If
                Dim ws = CType(wb.Worksheets(sheetIndex), Worksheet)
                For Each w In plan.Writes
                    ApplyWrite(ws, w)
                Next
                If plan.SheetName IsNot Nothing Then
                    Dim others As New List(Of String)
                    For Each obj In wb.Worksheets
                        Dim other = CType(obj, Worksheet)
                        If other.Index <> ws.Index Then
                            others.Add(other.Name)
                        End If
                    Next
                    Dim newName = SafeSheetName(plan.SheetName, others, ws.Name)
                    If newName <> ws.Name Then
                        ws.Name = newName
                    End If
                End If
                wb.Save()
            End Sub)
    End Sub

    ''' <summary>
    ''' Write one cell on the given sheet (never on whichever sheet happens to be active).
    ''' </summary>
    Private Sub ApplyWrite(ws As Worksheet, w As CellWrite)
        Dim rng = ws.Range(w.Cell)
        Select Case w.Kind
            Case CellWriteKind.Number
                rng.Value2 = w.Value
            Case CellWriteKind.Weight
                rng.Value2 = w.Value
                rng.Interior.Color = WEIGHT_COLOR
            Case CellWriteKind.Text
                rng.NumberFormat = "@"
                rng.Value2 = w.Value
            Case CellWriteKind.General
                rng.FormulaR1C1 = w.Value
            Case CellWriteKind.Clear
                rng.MergeArea.ClearContents()
        End Select
    End Sub

    ''' <summary>
    ''' Open the workbook in a new hidden Excel, run the work, then close the workbook without saving
    ''' (the work saves itself when it should) and quit that Excel.
    ''' </summary>
    Private Sub WithWorkbook(path As String, work As Action(Of Workbook))
        Dim xlApp As Application = Nothing
        Dim books As Workbooks = Nothing
        Dim wb As Workbook = Nothing
        Try
            xlApp = New Application With {
                .Visible = False,
                .DisplayAlerts = False,
                .ScreenUpdating = False
            }
            books = xlApp.Workbooks
            wb = books.Open(path, UpdateLinks:=0)
            work(wb)
        Finally
            If wb IsNot Nothing Then
                Try
                    wb.Close(SaveChanges:=False)
                Catch ex As COMException
                    ' Excel is quitting anyway
                End Try
                Marshal.ReleaseComObject(wb)
            End If
            If books IsNot Nothing Then
                Marshal.ReleaseComObject(books)
            End If
            If xlApp IsNot Nothing Then
                Try
                    xlApp.Quit()
                Catch ex As COMException
                    ' already gone
                End Try
                Marshal.ReleaseComObject(xlApp)
            End If
            ' Release the Range/Worksheet wrappers too, so EXCEL.EXE really ends
            GC.Collect()
            GC.WaitForPendingFinalizers()
            GC.Collect()
            GC.WaitForPendingFinalizers()
        End Try
    End Sub
End Module
