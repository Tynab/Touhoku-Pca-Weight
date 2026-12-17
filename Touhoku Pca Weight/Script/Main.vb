Imports System.Console
Imports System.Text.Encoding
Imports System.Windows.Forms

Public Module Main
    ''' <summary>
    ''' Main.
    ''' </summary>
    <STAThread>
    Public Sub Main()
        OutputEncoding = UTF8
        Try
            UpgradeSettings()
            Do Until My.Settings.Chk_Key
                If IsValidLicenceKey(InputBox("シリアルを入力", "ライセンスキー")) Then
                    UpdVldLic()
                ElseIf MessageBox.Show("ライセンスが間違っています！", "エラー", MessageBoxButtons.RetryCancel, MessageBoxIcon.Error) <> DialogResult.Retry Then
                    ErrSty("終了するには、任意のキーを押してください...")
                    WaitKey()
                    Return
                End If
            Loop
            RunApp()
        Catch ex As Exception
            ShowError($"予期しないエラーが発生しました。{vbCrLf}{ex.Message}")
        End Try
    End Sub
End Module
