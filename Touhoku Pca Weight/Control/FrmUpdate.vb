Imports System.Diagnostics.Process
Imports System.Math
Imports System.Net
Imports System.Windows.Forms
Imports System.Windows.Forms.Keys

Public Class FrmUpdate
#Region "Fields"
    Private ReadOnly _wc As New WebClient
    Private _ok As Boolean
    Private _lastProgress As Date
    Private Const STALL_SECONDS As Integer = 60
#End Region

#Region "Properties"
    ''' <summary>
    ''' Update to download, set by the caller before ShowDialog.
    ''' </summary>
    Friend Property Pending As UpdateInfo
#End Region

#Region "Overridden"
    ' Hide sub window
    Protected Overrides ReadOnly Property CreateParams() As CreateParams
        Get
            Dim cp As CreateParams = MyBase.CreateParams
            cp.ExStyle = cp.ExStyle Or &H80
            Return cp
        End Get
    End Property

    ' Deny Alt+F4
    Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
        Return keyData = (Alt Or F4) OrElse MyBase.ProcessCmdKey(msg, keyData)
    End Function
#End Region

#Region "Events"
    ' Load frm
    Private Sub FrmUpdate_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        lblCapacity.Text = ""
        lblPercent.Text = ""
        pnlProgressBar.Width = 1
    End Sub

    ' Shown frm
    Private Sub FrmUpdate_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        FIFrm()
        If Pending Is Nothing Then
            Close()
            Return
        End If
        CrtDirAdv(FRNT_PATH)
        DelFileAdv(FILE_SETUP_ADR)
        _lastProgress = Now
        tmrMain.StrtAdv()
        AddHandler _wc.DownloadProgressChanged, AddressOf Upd_DownloadProgressChanged
        AddHandler _wc.DownloadFileCompleted, AddressOf Upd_DownloadFileCompleted
        _wc.DownloadFileAsync(Pending.Url, FILE_SETUP_ADR)
    End Sub

    ' Update download progress
    Private Sub Upd_DownloadProgressChanged(sender As Object, e As DownloadProgressChangedEventArgs)
        _lastProgress = Now
        If e.TotalBytesToReceive > 0 Then
            lblCapacity.Text = String.Format("{0} MB / {1} MB", (e.BytesReceived / 1024D / 1024D).ToString("0.00"), (e.TotalBytesToReceive / 1024D / 1024D).ToString("0.00"))
            lblPercent.Text = $"{e.ProgressPercentage}%"
            pnlProgressBar.Width = Max(1, CInt(Ceiling(e.ProgressPercentage * Width / 100D)))
        Else
            lblCapacity.Text = String.Format("{0} MB", (e.BytesReceived / 1024D / 1024D).ToString("0.00"))
        End If
    End Sub

    ' Download finished: keep the installer only if it arrived whole and matches its SHA-256
    Private Sub Upd_DownloadFileCompleted(sender As Object, e As System.ComponentModel.AsyncCompletedEventArgs)
        tmrMain.StopAdv()
        _ok = Not e.Cancelled AndAlso e.Error Is Nothing AndAlso IsFileSha256(FILE_SETUP_ADR, Pending.Sha256)
        If Not _ok Then
            Try
                DelFileAdv(FILE_SETUP_ADR)
            Catch ex As Exception
            End Try
            MsgBox("アップデートのダウンロードまたは検証に失敗しました。後でもう一度お試しください。", MsgBoxStyle.MsgBoxSetForeground Or MsgBoxStyle.Exclamation, Title:="更新")
        End If
        Close()
    End Sub

    ' tmr main
    Private Sub TmrMain_Tick(sender As Object, e As EventArgs) Handles tmrMain.Tick
        ' Give up when no data has arrived for STALL_SECONDS
        If (Now - _lastProgress).TotalSeconds > STALL_SECONDS Then
            tmrMain.StopAdv()
            _wc.CancelAsync()
        End If
    End Sub

    ' Closing frm
    Private Sub FrmUpdate_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        FOFrm()
    End Sub

    ' Closed frm
    Private Sub FrmUpdate_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        _wc.Dispose()
        If _ok Then
            Start(FILE_SETUP_ADR)
            KillPrcs(My.Resources.app_name)
        End If
    End Sub
#End Region
End Class