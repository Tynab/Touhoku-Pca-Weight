Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class LicenceTests
    <TestMethod>
    Public Sub Sha256Hex_KnownVector()
        Assert.AreEqual("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", Sha256Hex("abc"))
    End Sub

    <TestMethod>
    Public Sub WrongKeys_AreRejected()
        Assert.IsFalse(IsValidLicenceKey(Nothing))
        Assert.IsFalse(IsValidLicenceKey(""))
        Assert.IsFalse(IsValidLicenceKey("   "))
        Assert.IsFalse(IsValidLicenceKey("wrong"))
        Assert.IsFalse(IsValidLicenceKey(KEY_SHA256))
    End Sub
End Class
