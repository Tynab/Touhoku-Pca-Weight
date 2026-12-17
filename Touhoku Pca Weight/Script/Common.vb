Imports System.Console
Imports System.ConsoleColor
Imports System.IO
Imports System.IO.Directory
Imports System.Runtime.CompilerServices
Imports System.Threading.Thread
Imports System.Windows.Forms

Friend Module Common
#Region "Helper"
    ''' <summary>
    ''' Update valid license.
    ''' </summary>
    Friend Sub UpdVldLic()
        My.Settings.Chk_Key = True
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Carry the settings (licence included) over from the previous version after an update.
    ''' </summary>
    Friend Sub UpgradeSettings()
        If My.Settings.UpgradeRequired Then
            My.Settings.Upgrade()
            My.Settings.UpgradeRequired = False
            My.Settings.Save()
        End If
    End Sub

    ''' <summary>
    ''' Fade in form.
    ''' </summary>
    <Extension()>
    Friend Sub FIFrm(frm As Form)
        While frm.Opacity < 1
            frm.Opacity += 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub

    ''' <summary>
    ''' Fade out form.
    ''' </summary>
    <Extension()>
    Friend Sub FOFrm(frm As Form)
        While frm.Opacity > 0
            frm.Opacity -= 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub
#End Region

#Region "Master"
    ''' <summary>
    ''' Run application.
    ''' </summary>
    Friend Sub RunApp()
        HdrSty("アップデートの確認...")
        CheckForUpdate()

        Dim filePath = PickWorkbook()
        If filePath Is Nothing Then
            Return
        End If

        ' Look at the file first, so a problem shows up before any question is asked
        Intro()
        HdrSty("ファイルを確認しています..." & vbCrLf)
        Dim info As WorkbookInfo
        Try
            info = Inspect(filePath)
        Catch ex As Exception
            ShowError($"「エクセル」ファイルを開けませんでした。{vbCrLf}{ex.Message}")
            Return
        End Try
        If info.IsReadOnly OrElse (File.GetAttributes(filePath) And FileAttributes.ReadOnly) <> 0 Then
            ShowError("このファイルは読み取り専用か、ほかの場所で開かれています。閉じてからもう一度実行してください。")
            Return
        End If
        If info.SheetNames.Count = 0 Then
            ShowError("このファイルにはシートがありません。")
            Return
        End If

        Dim sheetIndex = ChooseSheet(info)
        If Not ConfirmNotFilled(info.SheetNames(sheetIndex - 1)) Then
            Return
        End If

        ' Ask every question first; Excel is only opened again to write the answers
        Dim plan As New WritePlan
        WtTouhokuPca(plan)

        Intro()
        HdrSty("保存しています..." & vbCrLf)
        Dim backup = MakeBackup(filePath)
        Do
            Try
                Apply(filePath, plan, sheetIndex)
                Exit Do
            Catch ex As Exception
                If MessageBox.Show($"保存できませんでした。入力した内容はまだ残っています。{vbCrLf}{ex.Message}{vbCrLf}{vbCrLf}ファイルを閉じてから「再試行」を押してください。",
                                   "エラー", MessageBoxButtons.RetryCancel, MessageBoxIcon.Error) <> DialogResult.Retry Then
                    PrintPlan(plan)
                    Return
                End If
            End Try
        Loop

        If backup IsNot Nothing Then
            TitSty($"保存しました。元のファイルのコピー: {backup}{vbCrLf}")
        End If
        Try
            Process.Start(filePath)
        Catch ex As Exception
            ShowError($"保存しましたが、ファイルを開けませんでした。{vbCrLf}{filePath}")
        End Try
    End Sub

    ''' <summary>
    ''' Let the user pick the workbook.
    ''' </summary>
    ''' <returns>Path, or Nothing when cancelled.</returns>
    Private Function PickWorkbook() As String
        Using ofd As New OpenFileDialog With {
            .Multiselect = False,
            .Title = "「エクセル」ドキュメントを開く",
            .Filter = "「エクセル」ドキュメント|*.xlsx;*.xls"
        }
            Return If(ofd.ShowDialog() = DialogResult.OK, ofd.FileName, Nothing)
        End Using
    End Function

    ''' <summary>
    ''' Choose the worksheet to fill. With one sheet there is nothing to ask.
    ''' </summary>
    ''' <returns>1-based sheet index.</returns>
    Private Function ChooseSheet(info As WorkbookInfo) As Integer
        If info.SheetNames.Count = 1 Then
            Return 1
        End If
        Do
            Intro()
            WrngSty($"シートを選んでください（Enter = {info.ActiveIndex}）{vbCrLf}")
            For i = 1 To info.SheetNames.Count
                Dim mark = If(i = info.ActiveIndex, " *", "")
                DescSty($"{vbTab}{i}: {info.SheetNames(i - 1)}{mark}{vbCrLf}")
            Next
            PrefInp(vbTab & "番号: ")
            Dim n As Integer
            If ParseCount(ReadInput(), n) Then
                If n = 0 Then
                    Return info.ActiveIndex
                End If
                If n <= info.SheetNames.Count Then
                    Return n
                End If
            End If
        Loop
    End Function

    ''' <summary>
    ''' A sheet this app already filled (its name ends with 様邸) keeps the old value of every item
    ''' answered 0 or left empty, so ask before going on.
    ''' </summary>
    ''' <returns>True to go on.</returns>
    Private Function ConfirmNotFilled(sheetName As String) As Boolean
        If Not sheetName.EndsWith("様邸", StringComparison.Ordinal) Then
            Return True
        End If
        Return MessageBox.Show($"シート「{sheetName}」は入力済みのようです。{vbCrLf}0 または空欄にした項目は、前回の値のまま残ります。{vbCrLf}新しいテンプレートを使うことをおすすめします。続けますか？",
                               "確認", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) = DialogResult.Yes
    End Function

    ''' <summary>
    ''' Copy the workbook next to itself before it is overwritten.
    ''' </summary>
    ''' <returns>Path of the copy, or Nothing when it could not be made.</returns>
    Private Function MakeBackup(filePath As String) As String
        Try
            Dim backup = Path.Combine(Path.GetDirectoryName(filePath),
                                      $"{Path.GetFileNameWithoutExtension(filePath)}_backup{Path.GetExtension(filePath)}")
            File.Copy(filePath, backup, True)
            Return backup
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

    ''' <summary>
    ''' When saving failed for good, show every answer so nothing typed is lost.
    ''' </summary>
    Private Sub PrintPlan(plan As WritePlan)
        Clear()
        ErrSty("保存できませんでした。入力した内容は次のとおりです（セル: 値）。" & vbCrLf)
        If plan.SheetName IsNot Nothing Then
            DescSty($"シート名: {plan.SheetName}{vbCrLf}")
        End If
        For Each w In plan.Writes
            Dim value = If(w.Kind = CellWriteKind.Clear, "（空欄にする）", Convert.ToString(w.Value, Globalization.CultureInfo.InvariantCulture))
            DescSty($"{w.Cell}: {value}{vbCrLf}")
        Next
        ErrSty("終了するには、任意のキーを押してください...")
        WaitKey()
    End Sub

    ''' <summary>
    ''' Show an error in the console and wait for a key.
    ''' </summary>
    Friend Sub ShowError(message As String)
        ErrSty(vbCrLf & message & vbCrLf)
        ErrSty("終了するには、任意のキーを押してください...")
        WaitKey()
    End Sub
#End Region

#Region "Main"
    ''' <summary>
    ''' Create directory advanced.
    ''' </summary>
    ''' <param name="path">Folder path.</param>
    Friend Sub CrtDirAdv(path As String)
        If Not Exists(path) Then
            CreateDirectory(path)
        End If
    End Sub

    ''' <summary>
    ''' Delete file advanced.
    ''' </summary>
    ''' <param name="path">File path.</param>
    Friend Sub DelFileAdv(path As String)
        If File.Exists(path) Then
            File.Delete(path)
        End If
    End Sub

    ''' <summary>
    ''' Header Yes/No question (1/0). Asks again, in red, until the answer is 1 or 0 (full-width accepted).
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <returns>True for 1.</returns>
    Friend Function HdrYNQ(caption As String) As Boolean
        Intro()
        PrefSel(caption)
        Dim yes As Boolean
        Do Until ParseYesNo(ReadInput(), yes)
            Intro()
            PrefWrng(caption)
        Loop
        Return yes
    End Function
#End Region

#Region "Timer"
    ''' <summary>
    ''' Start timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StrtAdv(tmr As Timer)
        If Not tmr.Enabled Then
            tmr.Start()
        End If
    End Sub

    ''' <summary>
    ''' Stop timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StopAdv(tmr As Timer)
        If tmr.Enabled Then
            tmr.Stop()
        End If
    End Sub
#End Region

#Region "Actor"
    ''' <summary>
    ''' Header style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub HdrSty(caption As String)
        ForegroundColor = DarkYellow
        Write(caption)
    End Sub

    ''' <summary>
    ''' Intro style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub IntroSty(caption As String)
        ForegroundColor = Blue
        Write(caption)
    End Sub

    ''' <summary>
    ''' Title style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub TitSty(caption As String)
        ForegroundColor = Green
        Write(caption)
    End Sub

    ''' <summary>
    ''' Input style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub InpSty(caption As String)
        ForegroundColor = Cyan
        Write(caption)
    End Sub

    ''' <summary>
    ''' Description style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub DescSty(caption As String)
        ForegroundColor = Magenta
        Write(caption)
    End Sub

    ''' <summary>
    ''' Warning style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub WrngSty(caption As String)
        ForegroundColor = Yellow
        Write(caption)
    End Sub

    ''' <summary>
    ''' Error style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Friend Sub ErrSty(caption As String)
        ForegroundColor = Red
        Write(caption)
    End Sub

    ''' <summary>
    ''' Prefix input.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub PrefInp(caption As String)
        InpSty(caption)
        ForegroundColor = White
    End Sub

    ''' <summary>
    ''' Prefix select.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub PrefSel(caption As String)
        WrngSty(caption)
        ForegroundColor = White
    End Sub

    ''' <summary>
    ''' Prefix warning.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub PrefWrng(caption As String)
        WrngSty(caption)
        ForegroundColor = Red
    End Sub

    ''' <summary>
    ''' Suffix description.
    ''' </summary>
    ''' <param name="description">Description.</param>
    Private Sub SfxDesc(description As String)
        DescSty(description)
        PrefInp(": ")
    End Sub

    ''' <summary>
    ''' Intro.
    ''' </summary>
    Private Sub Intro()
        Clear()
        IntroSty(My.Resources.gr_name & vbCrLf)
        IntroSty(My.Resources.cc_text & vbCrLf)
        TitSty(vbCrLf & My.Resources.app_true_name & vbCrLf & vbCrLf)
    End Sub

    ''' <summary>
    ''' Header count input.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <returns>Input value.</returns>
    Friend Function HdrNInp(caption As String) As Integer
        Intro()
        Return DtlNInp(caption)
    End Function

    ''' <summary>
    ''' Header string warning.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Friend Sub HdrWrng(caption As String)
        Intro()
        WrngSty(caption)
    End Sub

    ''' <summary>
    ''' Detail count input: a whole number, 0 or more (empty = 0). Asks again until it is one.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <returns>Input value.</returns>
    Friend Function DtlNInp(caption As String) As Integer
        Do
            PrefInp(caption)
            Dim n As Integer
            If ParseCount(ReadInput(), n) Then
                Return n
            End If
            CountError()
        Loop
    End Function

    ''' <summary>
    ''' Detail string input.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <returns>Input value.</returns>
    Friend Function DtlSInp(caption As String) As String
        PrefInp(caption)
        Return ReadInput()
    End Function

    ''' <summary>
    ''' Detail count input with a description. Asks again until it is a whole number, 0 or more.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <param name="description">Description.</param>
    ''' <returns>Input value.</returns>
    Friend Function DtlNInpDesc(caption As String, description As String) As Integer
        Do
            InpSty(caption)
            SfxDesc(description)
            Dim n As Integer
            If ParseCount(ReadInput(), n) Then
                Return n
            End If
            CountError()
        Loop
    End Function

    ''' <summary>
    ''' Say what a count must look like.
    ''' </summary>
    Private Sub CountError()
        ErrSty(vbTab & $"0 以上の整数を入力してください（最大 {MAX_COUNT}）。" & vbCrLf)
    End Sub

    ''' <summary>
    ''' Wait for a key, when there is a console to read from.
    ''' </summary>
    Friend Sub WaitKey()
        Try
            ReadKey(True)
        Catch ex As InvalidOperationException
            ' input redirected: nothing to wait for
        End Try
    End Sub

    ''' <summary>
    ''' Read a line; end the app when the input is closed.
    ''' </summary>
    ''' <returns>Line typed.</returns>
    Private Function ReadInput() As String
        Dim line = ReadLine()
        If line Is Nothing Then
            Environment.Exit(0)
        End If
        Return line
    End Function
#End Region
End Module
