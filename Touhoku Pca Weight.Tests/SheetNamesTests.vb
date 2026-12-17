Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class SheetNamesTests
    Private Shared ReadOnly NoOthers As String() = {}

    <TestMethod>
    Public Sub PlainName_IsKept()
        Assert.AreEqual("山田様邸", SafeSheetName("山田様邸", NoOthers))
    End Sub

    <TestMethod>
    Public Sub BadCharacters_AreReplaced()
        Assert.AreEqual("A_B_C_D_E_F_G_H様邸", SafeSheetName("A/B\C?D*E[F]G:H様邸", NoOthers))
    End Sub

    <TestMethod>
    Public Sub QuotesAndSpacesAtTheEnds_AreTrimmed()
        Assert.AreEqual("山田様邸", SafeSheetName(" '山田様邸' ", NoOthers))
    End Sub

    <TestMethod>
    Public Sub Empty_UsesFallback()
        Assert.AreEqual("Sheet1", SafeSheetName("", NoOthers))
        Assert.AreEqual("Sheet1", SafeSheetName("''", NoOthers))
        Assert.AreEqual("Sheet1", SafeSheetName(Nothing, NoOthers))
    End Sub

    <TestMethod>
    Public Sub LongName_IsCutTo31()
        Dim name = SafeSheetName(New String("あ"c, 40) & "様邸", NoOthers)
        Assert.AreEqual(31, name.Length)
    End Sub

    <TestMethod>
    Public Sub Cut_DoesNotSplitSurrogatePairs()
        Dim name = SafeSheetName(New String("a"c, 30) & "𠮷𠮷", NoOthers)
        Assert.IsTrue(name.Length <= 31)
        Assert.IsFalse(Char.IsHighSurrogate(name(name.Length - 1)))
    End Sub

    <TestMethod>
    Public Sub Duplicate_GetsNumber()
        Assert.AreEqual("山田様邸 (2)", SafeSheetName("山田様邸", {"山田様邸", "Sheet2"}))
        Assert.AreEqual("Abc (3)", SafeSheetName("Abc", {"abc", "ABC (2)"}))
    End Sub

    <TestMethod>
    Public Sub Duplicate_StaysWithin31()
        Dim wanted = New String("x"c, 31)
        Dim name = SafeSheetName(wanted, {wanted})
        Assert.IsTrue(name.Length <= 31)
        Assert.IsTrue(name.EndsWith(" (2)"))
    End Sub
End Class
