Friend Module Service
    ''' <summary>
    ''' Weight Touhoku Pca.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub WtTouhokuPca(plan As WritePlan)
        ' Fare
        Dim truck2Ton = HdrYNQ(vbTab & vbTab & "運賃 (2トン車): ")
        Fare(plan, truck2Ton)
        ' Lower end
        HdrWrng(vbTab & vbTab & "下端 (D13)" & vbCrLf)
        LwrEnd(plan, truck2Ton)
        ' Edge
        Edge(plan, HdrYNQ(vbTab & vbTab & "端部 (D10): "), truck2Ton)
        ' Deep foundation
        DeepFnd(plan, HdrYNQ(vbTab & vbTab & "深基礎 (D16): "), truck2Ton)
        ' Corner joint
        HdrWrng(vbTab & vbTab & "コーナー" & vbCrLf)
        JtCor(plan)
        ' Dirt floor scissors
        plan.SetCount("BA129", HdrNInp(vbTab & vbTab & "土間用さし: "))
        ' End slab for deep foundation
        EndSlabForDeepFnd(plan, HdrYNQ(vbTab & vbTab & "深基礎用端部スラブ (D10): "))
        ' U type
        UType(plan, HdrYNQ(vbTab & vbTab & "Ｕ型 (D16): "))
        ' Haunch
        Haunch(plan, HdrYNQ(vbTab & vbTab & "ハンチ (H250): "))
        ' Electric water heater
        ElecWtrHtr(plan, HdrNInp(vbTab & vbTab & "電気温水器: "))
        ' Sleeve
        Sleeve(plan, HdrNInp(vbTab & vbTab & "スリーブ: "))
        ' Spare material
        SprMatl(plan, HdrYNQ(vbTab & vbTab & "予備材 (D16): "), truck2Ton)
        ' Slab straight
        SlabStr(plan, HdrYNQ(vbTab & vbTab & "スラブ直 (D13): "), truck2Ton)
        'Slab L type
        SlabLType(plan, HdrYNQ(vbTab & vbTab & "スラブＬ型 (D13): "), truck2Ton)
        ' Slab hook type
        SlabHookType(plan, HdrYNQ(vbTab & vbTab & "スラブフック型 (D13): "), truck2Ton)
        ' Slab reinforcement L type
        SlabReinfLType(plan, HdrYNQ(vbTab & vbTab & "スラブ補強Ｌ型 (D10): "), truck2Ton)
        ' Parts
        HdrWrng(vbTab & vbTab & "副資材リスト" & vbCrLf)
        Parts(plan)
    End Sub
End Module
