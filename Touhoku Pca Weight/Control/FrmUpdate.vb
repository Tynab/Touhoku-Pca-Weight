Imports System.ComponentModel
Imports System.Math
Imports System.Net
Imports System.Windows.Forms

''' <summary>
''' Downloads the installer and checks its SHA-256. It never starts the installer itself:
''' the caller does that only when Verified is True.
''' </summary>
Public Class FrmUpdate
#Region "Fields"
    Private ReadOnly _wc As New WebClient
    Private _lastProgress As Date
    Private _started As Boolean
    Private _finished As Boolean
    Private _closing As Boolean
    Private _verified As Boolean
    Private _cancelledByUser As Boolean

    ''' <summary>
    ''' Give up when no data has arrived for this many seconds.
    ''' </summary>
    Private Const STALL_SECONDS As Integer = 60
#End Region

#Region "Properties"
    ''' <summary>
    ''' Installer to download, set by the caller before ShowDialog.
    ''' </summary>
    Friend Property Installer As InstallerInfo

    ''' <summary>
    ''' True when the file arrived whole and its SHA-256 matches.
    ''' </summary>
    Friend ReadOnly Property Verified As Boolean
        Get
            Return _verified
        End Get
    End Property

    ''' <summary>
    ''' True when the user stopped the download (Esc or Alt+F4).
    ''' </summary>
    Friend ReadOnly Property CancelledByUser As Boolean
        Get
            Return _cancelledByUser
        End Get
    End Property
#End Region

#Region "Overridden"
    ' Esc cancels the download
    Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
        If keyData = Keys.Escape Then
            Close()
            Return True
        End If
        Return MyBase.ProcessCmdKey(msg, keyData)
    End Function
#End Region

#Region "Events"
    ' Load frm
    Private Sub FrmUpdate_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        lblCapacity.Text = ""
        lblPercent.Text = ""
        lblText.Text = "更新中...（Esc でキャンセル）"
        pnlProgressBar.Width = 1
    End Sub

    ' Shown frm
    Private Sub FrmUpdate_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        FIFrm()
        If Installer Is Nothing Then
            Close()
            Return
        End If
        Try
            CrtDirAdv(FRNT_PATH)
            DelFileAdv(FILE_SETUP_ADR)
            AddHandler _wc.DownloadProgressChanged, AddressOf Upd_DownloadProgressChanged
            AddHandler _wc.DownloadFileCompleted, AddressOf Upd_DownloadFileCompleted
            _lastProgress = Now
            _started = True
            tmrMain.StrtAdv()
            _wc.DownloadFileAsync(Installer.Url, FILE_SETUP_ADR)
        Catch ex As Exception
            _started = False
            tmrMain.StopAdv()
            Close()
        End Try
    End Sub

    ' Update download progress
    Private Sub Upd_DownloadProgressChanged(sender As Object, e As DownloadProgressChangedEventArgs)
        _lastProgress = Now
        If _closing Then
            Return
        End If
        If e.TotalBytesToReceive > 0 Then
            lblCapacity.Text = String.Format("{0} MB / {1} MB", (e.BytesReceived / 1024D / 1024D).ToString("0.00"), (e.TotalBytesToReceive / 1024D / 1024D).ToString("0.00"))
            lblPercent.Text = $"{e.ProgressPercentage}%"
            pnlProgressBar.Width = Max(1, CInt(Ceiling(e.ProgressPercentage * Width / 100D)))
        Else
            lblCapacity.Text = String.Format("{0} MB", (e.BytesReceived / 1024D / 1024D).ToString("0.00"))
        End If
    End Sub

    ' Download finished: keep the installer only if it arrived whole and matches its SHA-256
    Private Sub Upd_DownloadFileCompleted(sender As Object, e As AsyncCompletedEventArgs)
        _finished = True
        _verified = Not e.Cancelled AndAlso e.Error Is Nothing AndAlso FileMatchesSha256(FILE_SETUP_ADR, Installer.Sha256)
        If Not _verified Then
            TryDeleteSetup()
        End If
        If Not _closing Then
            tmrMain.StopAdv()
            Close()
        End If
    End Sub

    ' tmr main: stop a download that no longer makes progress
    Private Sub TmrMain_Tick(sender As Object, e As EventArgs) Handles tmrMain.Tick
        If Not _finished AndAlso (Now - _lastProgress).TotalSeconds > STALL_SECONDS Then
            tmrMain.StopAdv()
            _wc.CancelAsync()
        End If
    End Sub

    ' Closing frm: closing before the download ends cancels it
    Private Sub FrmUpdate_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        If _started AndAlso Not _finished Then
            _cancelledByUser = True
            _verified = False
            _wc.CancelAsync()
        End If
        _closing = True
        tmrMain.StopAdv()
        FOFrm()
    End Sub

    ' Closed frm
    Private Sub FrmUpdate_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        If Not _verified Then
            TryDeleteSetup()
        End If
        _wc.Dispose()
    End Sub
#End Region

#Region "Helpers"
    Private Sub TryDeleteSetup()
        Try
            DelFileAdv(FILE_SETUP_ADR)
        Catch ex As Exception
            ' still locked: it is deleted before the next download
        End Try
    End Sub
#End Region
End Class
