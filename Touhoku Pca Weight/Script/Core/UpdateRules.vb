Imports System.IO
Imports System.Security.Cryptography
Imports System.Text.RegularExpressions
Imports System.Web.Script.Serialization

''' <summary>
''' An installer found on this repository's GitHub release.
''' </summary>
Public NotInheritable Class InstallerInfo
    ''' <summary>Release tag, e.g. v22.12.1.</summary>
    Public Property Tag As String

    ''' <summary>Download address of the .msi on github.com.</summary>
    Public Property Url As Uri

    ''' <summary>SHA-256 that GitHub reports for the file (lower-case hex), or Nothing when GitHub gives none.</summary>
    Public Property Sha256 As String
End Class

''' <summary>
''' Update rules with no UI: versions, release data, trusted addresses and file hashes.
''' </summary>
Public Module UpdateRules
    ''' <summary>GitHub owner of this app.</summary>
    Public Const REPO_OWNER As String = "Tynab"

    ''' <summary>GitHub repository of this app.</summary>
    Public Const REPO_NAME As String = "Touhoku-Pca-Weight"

    Private ReadOnly TagPattern As New Regex("^v[0-9]{1,5}(?:\.[0-9]{1,5}){1,3}$", RegexOptions.CultureInvariant)
    Private ReadOnly DigestPattern As New Regex("^sha256:([0-9a-fA-F]{64})$", RegexOptions.CultureInvariant)

    ''' <summary>
    ''' Make missing build and revision parts 0, so 22.11.24 equals 22.11.24.0.
    ''' </summary>
    Public Function NormalizeVersion(v As Version) As Version
        If v Is Nothing Then
            Return Nothing
        End If
        Return New Version(v.Major, v.Minor, Math.Max(v.Build, 0), Math.Max(v.Revision, 0))
    End Function

    ''' <summary>
    ''' Release tag for a version text from the server ("22.11.24" or "v22.11.24"), or Nothing when it is not a version.
    ''' </summary>
    Public Function TagFor(versionText As String) As String
        If versionText Is Nothing Then
            Return Nothing
        End If
        Dim s = versionText.Trim()
        If s.StartsWith("v", StringComparison.OrdinalIgnoreCase) Then
            s = s.Substring(1)
        End If
        s = "v" & s
        Return If(TagPattern.IsMatch(s), s, Nothing)
    End Function

    ''' <summary>
    ''' Parse a version text from the server, or Nothing.
    ''' </summary>
    Public Function ParseVersion(versionText As String) As Version
        Dim tag = TagFor(versionText)
        If tag Is Nothing Then
            Return Nothing
        End If
        Dim v As Version = Nothing
        Return If(Version.TryParse(tag.Substring(1), v), NormalizeVersion(v), Nothing)
    End Function

    ''' <summary>
    ''' True only when the server version is strictly newer.
    ''' </summary>
    Public Function IsNewer(remote As Version, current As Version) As Boolean
        If remote Is Nothing OrElse current Is Nothing Then
            Return False
        End If
        Return NormalizeVersion(remote) > NormalizeVersion(current)
    End Function

    ''' <summary>GitHub API address of the release with this tag.</summary>
    Public Function ReleaseApiUrl(tag As String) As String
        Return $"https://api.github.com/repos/{REPO_OWNER}/{REPO_NAME}/releases/tags/{tag}"
    End Function

    ''' <summary>Release page that people can open to download by hand.</summary>
    Public Function ReleasePageUrl(tag As String) As String
        If tag Is Nothing OrElse Not TagPattern.IsMatch(tag) Then
            Return $"https://github.com/{REPO_OWNER}/{REPO_NAME}/releases"
        End If
        Return $"https://github.com/{REPO_OWNER}/{REPO_NAME}/releases/tag/{tag}"
    End Function

    ''' <summary>
    ''' "sha256:" followed by 64 hex characters, returned as lower-case hex; otherwise Nothing.
    ''' </summary>
    Public Function ParseSha256Digest(digest As String) As String
        If digest Is Nothing Then
            Return Nothing
        End If
        Dim m = DigestPattern.Match(digest.Trim())
        Return If(m.Success, m.Groups(1).Value.ToLowerInvariant(), Nothing)
    End Function

    ''' <summary>
    ''' Only an .msi attached to this repository's release with this tag, on https://github.com, is trusted.
    ''' </summary>
    Public Function IsTrustedInstallerUrl(url As String, tag As String) As Boolean
        If url Is Nothing OrElse tag Is Nothing OrElse Not TagPattern.IsMatch(tag) Then
            Return False
        End If
        Dim u As Uri = Nothing
        If Not Uri.TryCreate(url, UriKind.Absolute, u) Then
            Return False
        End If
        If u.Scheme <> Uri.UriSchemeHttps OrElse Not String.Equals(u.Host, "github.com", StringComparison.OrdinalIgnoreCase) OrElse
            Not u.IsDefaultPort OrElse u.UserInfo.Length > 0 OrElse u.Query.Length > 0 OrElse u.Fragment.Length > 0 Then
            Return False
        End If
        Dim prefix = $"/{REPO_OWNER}/{REPO_NAME}/releases/download/{tag}/"
        Dim path = u.AbsolutePath
        Return path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) AndAlso
            path.Length > prefix.Length + 4 AndAlso
            path.IndexOf("/"c, prefix.Length) < 0 AndAlso
            path.EndsWith(".msi", StringComparison.OrdinalIgnoreCase)
    End Function

    ''' <summary>
    ''' Read the GitHub API answer for a release and pick its one trusted .msi.
    ''' Returns Nothing when the tag differs, the release is a draft or pre-release,
    ''' or there is not exactly one trusted .msi. Sha256 is Nothing when GitHub gives no digest.
    ''' </summary>
    ''' <param name="json">Body of GET /repos/{owner}/{repo}/releases/tags/{tag}.</param>
    ''' <param name="tag">Expected tag.</param>
    Public Function ParseRelease(json As String, tag As String) As InstallerInfo
        If String.IsNullOrWhiteSpace(json) OrElse tag Is Nothing Then
            Return Nothing
        End If
        Dim release As Dictionary(Of String, Object)
        Try
            release = TryCast(New JavaScriptSerializer().DeserializeObject(json), Dictionary(Of String, Object))
        Catch ex As ArgumentException
            Return Nothing
        Catch ex As InvalidOperationException
            Return Nothing
        End Try
        If release Is Nothing Then
            Return Nothing
        End If
        If Not String.Equals(GetString(release, "tag_name"), tag, StringComparison.OrdinalIgnoreCase) Then
            Return Nothing
        End If
        If GetBool(release, "draft") OrElse GetBool(release, "prerelease") Then
            Return Nothing
        End If
        Dim assetsObj As Object = Nothing
        If Not release.TryGetValue("assets", assetsObj) Then
            Return Nothing
        End If
        Dim assets = TryCast(assetsObj, Object())
        If assets Is Nothing Then
            Return Nothing
        End If
        Dim found As InstallerInfo = Nothing
        For Each item In assets
            Dim asset = TryCast(item, Dictionary(Of String, Object))
            If asset Is Nothing Then
                Continue For
            End If
            Dim url = GetString(asset, "browser_download_url")
            If Not IsTrustedInstallerUrl(url, tag) Then
                Continue For
            End If
            If found IsNot Nothing Then
                Return Nothing ' more than one installer: do not guess
            End If
            found = New InstallerInfo With {
                .Tag = tag,
                .Url = New Uri(url),
                .Sha256 = ParseSha256Digest(GetString(asset, "digest"))
            }
        Next
        Return found
    End Function

    ''' <summary>
    ''' SHA-256 of a file as lower-case hex, or Nothing when it can't be read.
    ''' </summary>
    Public Function FileSha256(path As String) As String
        Try
            Using fs = File.OpenRead(path), sha = SHA256.Create()
                Return BitConverter.ToString(sha.ComputeHash(fs)).Replace("-", "").ToLowerInvariant()
            End Using
        Catch ex As IOException
            Return Nothing
        Catch ex As UnauthorizedAccessException
            Return Nothing
        Catch ex As ArgumentException
            Return Nothing
        End Try
    End Function

    ''' <summary>
    ''' True when the file exists and its SHA-256 is the expected one.
    ''' </summary>
    Public Function FileMatchesSha256(path As String, expected As String) As Boolean
        If String.IsNullOrEmpty(expected) Then
            Return False
        End If
        Dim actual = FileSha256(path)
        Return actual IsNot Nothing AndAlso String.Equals(actual, expected, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function GetString(d As Dictionary(Of String, Object), key As String) As String
        Dim v As Object = Nothing
        Return If(d.TryGetValue(key, v), TryCast(v, String), Nothing)
    End Function

    Private Function GetBool(d As Dictionary(Of String, Object), key As String) As Boolean
        Dim v As Object = Nothing
        Return d.TryGetValue(key, v) AndAlso TypeOf v Is Boolean AndAlso DirectCast(v, Boolean)
    End Function
End Module
