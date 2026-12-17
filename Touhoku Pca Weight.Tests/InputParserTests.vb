Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class InputParserTests
    <DataTestMethod>
    <DataRow("12", 12)>
    <DataRow("１２", 12)>
    <DataRow(" 7 ", 7)>
    <DataRow("　７　", 7)>
    <DataRow("1,500", 1500)>
    <DataRow("１，５００", 1500)>
    <DataRow("1、500", 1500)>
    <DataRow("0", 0)>
    <DataRow("", 0)>
    <DataRow("   ", 0)>
    <DataRow("99999", 99999)>
    Public Sub ParseCount_Valid(text As String, expected As Integer)
        Dim n As Integer
        Assert.IsTrue(ParseCount(text, n))
        Assert.AreEqual(expected, n)
    End Sub

    <DataTestMethod>
    <DataRow("-1")>
    <DataRow("1.5")>
    <DataRow("abc")>
    <DataRow("1 2")>
    <DataRow("1,50")>
    <DataRow(",500")>
    <DataRow("100000")>
    <DataRow("99999999999999999999")>
    <DataRow("+3")>
    Public Sub ParseCount_Invalid(text As String)
        Dim n As Integer = 5
        Assert.IsFalse(ParseCount(text, n))
        Assert.AreEqual(0, n)
    End Sub

    <TestMethod>
    Public Sub ParseCount_Nothing_IsZero()
        Dim n As Integer = 5
        Assert.IsTrue(ParseCount(Nothing, n))
        Assert.AreEqual(0, n)
    End Sub

    <DataTestMethod>
    <DataRow("1", True)>
    <DataRow("１", True)>
    <DataRow(" 1 ", True)>
    <DataRow("0", False)>
    <DataRow("０", False)>
    Public Sub ParseYesNo_Valid(text As String, expected As Boolean)
        Dim yes As Boolean
        Assert.IsTrue(ParseYesNo(text, yes))
        Assert.AreEqual(expected, yes)
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("2")>
    <DataRow("y")>
    <DataRow("10")>
    Public Sub ParseYesNo_Invalid(text As String)
        Dim yes As Boolean = True
        Assert.IsFalse(ParseYesNo(text, yes))
        Assert.IsFalse(yes)
    End Sub
End Class
