Imports System.Net
Imports System.Reflection

''' <summary>
''' Update check. It installs only an .msi from this repository's own GitHub release whose
''' SHA-256 matches what GitHub reports; in any other case it offers to open the download page.
''' Any network problem means "no update now" and the app keeps running.
''' </summary>
Friend Module Updater
    ''' <summary>
    ''' Network timeout for the update check, in milliseconds.
    ''' </summary>
    Friend Const NET_TIMEOUT_MS As Integer = 10000

    ''' <summary>
    ''' WebClient whose requests give up after NET_TIMEOUT_MS.
    ''' </summary>
    Friend NotInheritable Class TimedWebClient
        Inherits WebClient

        Friend Sub New()
            Encoding = System.Text.Encoding.UTF8
            Headers(HttpRequestHeader.UserAgent) = "Touhoku-Pca-Weight-Updater"
        End Sub

        Protected Overrides Function GetWebRequest(address As Uri) As WebRequest
            Dim req = MyBase.GetWebRequest(address)
            req.Timeout = NET_TIMEOUT_MS
            Dim http = TryCast(req, HttpWebRequest)
            If http IsNot Nothing Then
                http.ReadWriteTimeout = NET_TIMEOUT_MS
            End If
            Return req
        End Function
    End Class

    ''' <summary>
    ''' Version of this build, taken from AssemblyVersion so there is one source.
    ''' </summary>
    Friend ReadOnly Property CurrentVersion As Version
        Get
            Return NormalizeVersion(Assembly.GetExecutingAssembly().GetName().Version)
        End Get
    End Property

    ''' <summary>
    ''' Check for a newer version and, if the user agrees, download and install it.
    ''' </summary>
    Friend Sub CheckForUpdate()
        Dim remoteText As String
        Try
            Using wc As New TimedWebClient
                remoteText = wc.DownloadString(My.Resources.link_ver)
            End Using
        Catch ex As Exception
            Return ' offline, blocked or slow: no update now
        End Try

        Dim tag = TagFor(remoteText)
        If tag Is Nothing OrElse Not IsNewer(ParseVersion(remoteText), CurrentVersion) Then
            Return
        End If

        If MsgBox($"「{My.Resources.app_true_name}」新しいバージョン {tag} が利用可能です。{vbCrLf}今すぐ更新しますか？",
                  MsgBoxStyle.YesNo Or MsgBoxStyle.Question Or MsgBoxStyle.MsgBoxSetForeground, "更新") <> MsgBoxResult.Yes Then
            Return
        End If

        Dim info As InstallerInfo = Nothing
        Try
            Using wc As New TimedWebClient
                wc.Headers(HttpRequestHeader.Accept) = "application/vnd.github+json"
                info = ParseRelease(wc.DownloadString(ReleaseApiUrl(tag)), tag)
            End Using
        Catch ex As Exception
            info = Nothing
        End Try

        If info Is Nothing OrElse info.Sha256 Is Nothing Then
            OfferReleasePage(tag, "自動更新に必要なインストーラーの情報を確認できませんでした。")
            Return
        End If

        Dim verified As Boolean
        Dim cancelled As Boolean
        Using frm As New FrmUpdate()
            frm.Installer = info
            frm.ShowDialog()
            verified = frm.Verified
            cancelled = frm.CancelledByUser
        End Using

        If verified Then
            Try
                Process.Start(FILE_SETUP_ADR)
            Catch ex As Exception
                OfferReleasePage(tag, "インストーラーを起動できませんでした。")
                Return
            End Try
            Environment.Exit(0) ' let the installer replace this app
        ElseIf Not cancelled Then
            OfferReleasePage(tag, "アップデートのダウンロードまたは検証に失敗しました。")
        End If
    End Sub

    ''' <summary>
    ''' Ask whether to open the release page to download by hand.
    ''' </summary>
    Private Sub OfferReleasePage(tag As String, reason As String)
        If MsgBox(reason & vbCrLf & "ダウンロードページを開きますか？",
                  MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation Or MsgBoxStyle.MsgBoxSetForeground, "更新") = MsgBoxResult.Yes Then
            Try
                Process.Start(ReleasePageUrl(tag))
            Catch ex As Exception
                ' no browser available: nothing more to do
            End Try
        End If
    End Sub
End Module
