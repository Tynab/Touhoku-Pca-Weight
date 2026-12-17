Imports System.IO
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class UpdateRulesTests
    Private Const TAG As String = "v22.12.1"
    Private Const HEX As String = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
    Private Const GOOD_URL As String = "https://github.com/Tynab/Touhoku-Pca-Weight/releases/download/v22.12.1/Touhoku.Pca.Weight.Setup.msi"

    Private Shared Function Asset(url As String, digest As String) As String
        Dim d = If(digest Is Nothing, "null", """" & digest & """")
        Return "{""name"":""x.msi"",""browser_download_url"":""" & url & """,""digest"":" & d & "}"
    End Function

    Private Shared Function Release(tag As String, ParamArray assets As String()) As String
        Return "{""tag_name"":""" & tag & """,""draft"":false,""prerelease"":false,""assets"":[" & String.Join(",", assets) & "]}"
    End Function

    <TestMethod>
    Public Sub TagFor_AddsPrefixAndRejectsJunk()
        Assert.AreEqual("v22.11.24", TagFor("22.11.24"))
        Assert.AreEqual("v22.11.24", TagFor(" v22.11.24" & vbLf))
        Assert.IsNull(TagFor("abc"))
        Assert.IsNull(TagFor(""))
        Assert.IsNull(TagFor(Nothing))
        Assert.IsNull(TagFor("22.11.24/../x"))
    End Sub

    <TestMethod>
    Public Sub IsNewer_ComparesVersionsNotText()
        Dim current = New Version(22, 11, 24, 0)
        Assert.IsFalse(IsNewer(ParseVersion("22.11.24"), current))
        Assert.IsFalse(IsNewer(ParseVersion("22.11.2"), current))
        Assert.IsFalse(IsNewer(ParseVersion("22.10.30"), current))
        Assert.IsTrue(IsNewer(ParseVersion("22.11.25"), current))
        Assert.IsTrue(IsNewer(ParseVersion("23.1.1"), current))
        Assert.IsFalse(IsNewer(ParseVersion("junk"), current))
    End Sub

    <TestMethod>
    Public Sub ParseSha256Digest_Works()
        Assert.AreEqual(HEX, ParseSha256Digest("sha256:" & HEX.ToUpperInvariant()))
        Assert.IsNull(ParseSha256Digest(Nothing))
        Assert.IsNull(ParseSha256Digest("sha1:abc"))
        Assert.IsNull(ParseSha256Digest("sha256:" & HEX.Substring(1)))
    End Sub

    <TestMethod>
    Public Sub IsTrustedInstallerUrl_OnlyThisRepoAndTag()
        Assert.IsTrue(IsTrustedInstallerUrl(GOOD_URL, TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL.Replace("https:", "http:"), TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL.Replace("github.com", "github.com.evil.example"), TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL.Replace("Tynab", "Someone"), TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL.Replace("v22.12.1", "v22.11.24"), TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL & "?x=1", TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL.Replace(".msi", ".exe"), TAG))
        Assert.IsFalse(IsTrustedInstallerUrl("https://user@github.com/Tynab/touhoku-pca-weight/releases/download/v22.12.1/a.msi", TAG))
        Assert.IsFalse(IsTrustedInstallerUrl("https://github.com/Tynab/touhoku-pca-weight/releases/download/v22.12.1/sub/a.msi", TAG))
        Assert.IsFalse(IsTrustedInstallerUrl(GOOD_URL, "bad tag"))
    End Sub

    <TestMethod>
    Public Sub ParseRelease_PicksTheOneTrustedMsi()
        Dim info = ParseRelease(Release(TAG, Asset(GOOD_URL, "sha256:" & HEX)), TAG)
        Assert.IsNotNull(info)
        Assert.AreEqual(GOOD_URL, info.Url.AbsoluteUri)
        Assert.AreEqual(HEX, info.Sha256)
    End Sub

    <TestMethod>
    Public Sub ParseRelease_NoDigest_GivesNoHash()
        Dim info = ParseRelease(Release(TAG, Asset(GOOD_URL, Nothing)), TAG)
        Assert.IsNotNull(info)
        Assert.IsNull(info.Sha256)
    End Sub

    <TestMethod>
    Public Sub ParseRelease_Rejects()
        ' two installers
        Assert.IsNull(ParseRelease(Release(TAG, Asset(GOOD_URL, "sha256:" & HEX), Asset(GOOD_URL.Replace("Setup", "Setup2"), "sha256:" & HEX)), TAG))
        ' wrong tag
        Assert.IsNull(ParseRelease(Release("v1.0.0", Asset(GOOD_URL, "sha256:" & HEX)), TAG))
        ' other host only
        Assert.IsNull(ParseRelease(Release(TAG, Asset("https://evil.example/Touhoku.Pca.Weight.Setup.msi", "sha256:" & HEX)), TAG))
        ' draft
        Assert.IsNull(ParseRelease(Release(TAG, Asset(GOOD_URL, "sha256:" & HEX)).Replace("""draft"":false", """draft"":true"), TAG))
        ' not JSON
        Assert.IsNull(ParseRelease("<html>rate limited</html>", TAG))
        Assert.IsNull(ParseRelease("", TAG))
        Assert.IsNull(ParseRelease("[1,2]", TAG))
    End Sub

    <TestMethod>
    Public Sub FileMatchesSha256_ChecksTheFile()
        Dim path = IO.Path.GetTempFileName()
        Try
            File.WriteAllText(path, "abc")
            Assert.IsTrue(FileMatchesSha256(path, HEX))
            Assert.IsFalse(FileMatchesSha256(path, New String("0"c, 64)))
            Assert.IsFalse(FileMatchesSha256(path, Nothing))
        Finally
            File.Delete(path)
        End Try
        Assert.IsFalse(FileMatchesSha256(path, HEX))
    End Sub
End Class
