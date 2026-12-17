Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class WritePlanTests
    Private Shared Function Cells(plan As WritePlan) As String
        Return String.Join(",", plan.Writes.Select(Function(w) w.Cell))
    End Function

    <TestMethod>
    Public Sub SetCount_SkipsZero()
        Dim plan As New WritePlan
        plan.SetCount("BA30", 0)
        plan.SetCount("BA31", 3)
        Assert.AreEqual("BA31", Cells(plan))
        Assert.AreEqual(3.0, CDbl(plan.Writes(0).Value))
        Assert.AreEqual(CellWriteKind.Number, plan.Writes(0).Kind)
    End Sub

    <TestMethod>
    Public Sub SetRebar_WritesInOrder()
        Dim plan As New WritePlan
        plan.SetRebar("40", "D13", "スラブ", "1300", 1.4, 2)
        Assert.AreEqual("S40,X40,AH40,CM40,BA40", Cells(plan))
        Assert.AreEqual(CellWriteKind.Weight, plan.Writes(3).Kind)
        Assert.AreEqual(1.4, CDbl(plan.Writes(3).Value))
        Assert.AreEqual(2.0, CDbl(plan.Writes(4).Value))
    End Sub

    <TestMethod>
    Public Sub SetRebar_ZeroCount_WritesNothing()
        Dim plan As New WritePlan
        plan.SetRebar("40", "D13", "スラブ", "1300", 1.4, 0)
        plan.SetRebar("41", "スラブ", "1300", 1.4, 0)
        plan.SetRebar("42", "1300", 1.4, 0)
        Assert.AreEqual(0, plan.Writes.Count)
    End Sub

    <TestMethod>
    Public Sub Text_NeverNothing()
        Dim plan As New WritePlan
        plan.SetText("BJ14", Nothing)
        plan.Clear("BA150")
        Assert.AreEqual("", plan.Writes(0).Value)
        Assert.AreEqual(CellWriteKind.Clear, plan.Writes(1).Kind)
    End Sub
End Class
