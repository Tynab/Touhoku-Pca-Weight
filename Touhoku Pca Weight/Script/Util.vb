Friend Module Util
    ''' <summary>
    ''' 運賃 (2トン車).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Fare(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetNumber("BA150", 1)
        End If
    End Sub

    ''' <summary>
    ''' 下端 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub LwrEnd(plan As WritePlan, truck2Ton As Boolean)
        If Not truck2Ton Then
            plan.SetCount("BA92", DtlNInp(vbTab & "5500: "))
            plan.SetCount("BA93", DtlNInp(vbTab & "5000: "))
        End If
        plan.SetCount("BA94", DtlNInp(vbTab & "4500: "))
        plan.SetCount("BA95", DtlNInp(vbTab & "4000: "))
        plan.SetCount("BA96", DtlNInp(vbTab & "3500: "))
        plan.SetCount("BA97", DtlNInp(vbTab & "3000: "))
        plan.SetCount("BA98", DtlNInp(vbTab & "2500: "))
        plan.SetCount("BA99", DtlNInp(vbTab & "2000: "))
        plan.SetCount("BA100", DtlNInp(vbTab & "1500: "))
        plan.SetCount("BA101", DtlNInp(vbTab & "1000: "))
    End Sub

    ''' <summary>
    ''' 端部 (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub Edge(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA79", DtlNInp(vbTab & "5500: "))
                plan.SetCount("BA80", DtlNInp(vbTab & "5000: "))
            End If
            plan.SetCount("BA81", DtlNInp(vbTab & "4500: "))
            plan.SetCount("BA82", DtlNInp(vbTab & "4000: "))
            plan.SetCount("BA83", DtlNInp(vbTab & "3500: "))
            plan.SetCount("BA84", DtlNInp(vbTab & "3000: "))
            plan.SetCount("BA85", DtlNInp(vbTab & "2500: "))
            plan.SetCount("BA86", DtlNInp(vbTab & "2000: "))
            plan.SetCount("BA87", DtlNInp(vbTab & "1500: "))
            plan.SetCount("BA88", DtlNInp(vbTab & "1000: "))
        End If
    End Sub

    ''' <summary>
    ''' 深基礎 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub DeepFnd(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA102", DtlNInp(vbTab & "5500: "))
                plan.SetCount("BA103", DtlNInp(vbTab & "5000: "))
            End If
            plan.SetCount("BA104", DtlNInp(vbTab & "4500: "))
            plan.SetCount("BA105", DtlNInp(vbTab & "4000: "))
            plan.SetCount("BA106", DtlNInp(vbTab & "3500: "))
            plan.SetCount("BA107", DtlNInp(vbTab & "3000: "))
            plan.SetCount("BA108", DtlNInp(vbTab & "2500: "))
            plan.SetCount("BA109", DtlNInp(vbTab & "2000: "))
            plan.SetCount("BA110", DtlNInp(vbTab & "1500: "))
            plan.SetCount("BA111", DtlNInp(vbTab & "1000: "))
        End If
    End Sub

    ''' <summary>
    ''' コーナー.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub JtCor(plan As WritePlan)
        plan.SetCount("BA114", DtlNInp(vbTab & "D16: "))
        plan.SetCount("BA113", DtlNInp(vbTab & "D13: "))
        plan.SetCount("BA112", DtlNInp(vbTab & "D10: "))
    End Sub

    ''' <summary>
    ''' 深基礎用端部スラブ (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub EndSlabForDeepFnd(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("116", "600×450　　フック付", 0.7, DtlNInp(vbTab & "600×450: "))
            plan.SetCount("BA118", DtlNInp(vbTab & "600×350: "))
            plan.SetRebar("117", "600×250　　フック付", 0.6, DtlNInp(vbTab & "600×250: "))
        End If
    End Sub

    ''' <summary>
    ''' Ｕ型 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub UType(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("119", "D16", "（コノ字型）", "900×280×900", 3.4, DtlNInp(vbTab & "900×280×900: "))
            plan.SetRebar("121", "900×180×900", 3.2, DtlNInp(vbTab & "900×180×900: "))
            plan.SetRebar("120", "D16", "（Ｕノ字型）", "900×80×900", 3.1, DtlNInp(vbTab & "900× 80×900: "))
        End If
    End Sub

    ''' <summary>
    ''' ハンチ (H250).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Haunch(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("123", "900×曲（H250）×900", 3.5, DtlNInp(vbTab & "D16: "))
            plan.SetRebar("122", "D13", "750×曲（H250）×750", 2, DtlNInp(vbTab & "D13: "))
        End If
    End Sub

    ''' <summary>
    ''' 電気温水器.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="value">Value.</param>
    Friend Sub ElecWtrHtr(plan As WritePlan, value As Integer)
        If value > 0 Then
            plan.SetNumber("BA31", value)
        Else
            plan.Clear("BA31")
        End If
    End Sub

    ''' <summary>
    ''' スリーブ.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="value">Value.</param>
    Friend Sub Sleeve(plan As WritePlan, value As Integer)
        If value > 0 Then
            plan.SetNumber("BA30", value)
            plan.SetNumber("BA115", value)
        End If
    End Sub

    ''' <summary>
    ''' 予備材 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SprMatl(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If Not truck2Ton Then
            plan.SetNumber("BA90", 2)
            plan.SetNumber("BA91", 2)
            If chosen Then
                plan.SetNumber("BA89", 2)
            End If
        Else
            plan.SetRebar("90", "4500", 4.5, 3)
            plan.SetRebar("91", "4500", 2.6, 3)
            If chosen Then
                plan.SetRebar("89", "4500", 7.1, 3)
            End If
        End If
    End Sub

    ''' <summary>
    ''' スラブ直 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabStr(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA57", DtlNInp(vbTab & "5500: "))
                plan.SetCount("BA58", DtlNInp(vbTab & "5000: "))
            End If
            plan.SetCount("BA59", DtlNInp(vbTab & "4500: "))
            plan.SetCount("BA60", DtlNInp(vbTab & "4000: "))
            plan.SetCount("BA61", DtlNInp(vbTab & "3500: "))
            plan.SetCount("BA62", DtlNInp(vbTab & "3000: "))
            plan.SetCount("BA63", DtlNInp(vbTab & "2500: "))
            plan.SetCount("BA64", DtlNInp(vbTab & "2000: "))
            plan.SetCount("BA65", DtlNInp(vbTab & "1500: "))
            plan.SetRebar("66", "1300", 1.4, DtlNInp(vbTab & "1300: "))
            plan.SetCount("BA67", DtlNInp(vbTab & "1000: "))
            plan.SetCount("BA68", DtlNInp(vbTab & " 900: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブＬ型 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabLType(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA36", DtlNInp(vbTab & "180×5320: "))
                plan.SetCount("BA37", DtlNInp(vbTab & "180×4820: "))
            End If
            plan.SetCount("BA38", DtlNInp(vbTab & "180×4320: "))
            plan.SetCount("BA39", DtlNInp(vbTab & "180×3820: "))
            plan.SetCount("BA40", DtlNInp(vbTab & "180×3320: "))
            plan.SetCount("BA41", DtlNInp(vbTab & "180×2820: "))
            plan.SetCount("BA42", DtlNInp(vbTab & "180×2320: "))
            plan.SetCount("BA43", DtlNInp(vbTab & "180×1820: "))
            plan.SetCount("BA44", DtlNInp(vbTab & "180×1320: "))
            plan.SetCount("BA45", DtlNInp(vbTab & "180× 820: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブフック型 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabHookType(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA46", DtlNInp(vbTab & "95×5405   : "))
                plan.SetCount("BA47", DtlNInp(vbTab & "95×4905   : "))
            End If
            plan.SetCount("BA48", DtlNInp(vbTab & "95×4405   : "))
            plan.SetCount("BA49", DtlNInp(vbTab & "95×3905   : "))
            plan.SetCount("BA50", DtlNInp(vbTab & "95×3405   : "))
            plan.SetCount("BA51", DtlNInp(vbTab & "95×2905   : "))
            plan.SetCount("BA52", DtlNInp(vbTab & "95×2405   : "))
            plan.SetCount("BA53", DtlNInp(vbTab & "95×1905   : "))
            plan.SetCount("BA54", DtlNInp(vbTab & "95×1405   : "))
            plan.SetCount("BA55", DtlNInp(vbTab & "95× 905   : "))
            plan.SetRebar("56", "490(両フック)", 1.2, DtlNInp(vbTab & "95× 490×95: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブ補強Ｌ型 (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabReinfLType(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA69", DtlNInp(vbTab & "180×5320: "))
                plan.SetCount("BA70", DtlNInp(vbTab & "180×4820: "))
            End If
            plan.SetCount("BA71", DtlNInp(vbTab & "180×4320: "))
            plan.SetCount("BA72", DtlNInp(vbTab & "180×3820: "))
            plan.SetCount("BA73", DtlNInp(vbTab & "180×3320: "))
            plan.SetCount("BA74", DtlNInp(vbTab & "180×2820: "))
            plan.SetCount("BA75", DtlNInp(vbTab & "180×2320: "))
            plan.SetCount("BA76", DtlNInp(vbTab & "180×1820: "))
            plan.SetCount("BA77", DtlNInp(vbTab & "180×1320: "))
            plan.SetCount("BA78", DtlNInp(vbTab & "180× 820: "))
        End If
    End Sub

    ''' <summary>
    ''' 副資材リスト.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub Parts(plan As WritePlan)
        Dim name = $"{DtlSInp(vbTab & "邸名" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": ")}様邸"
        plan.SetText("BJ13", name)
        plan.SheetName = name
        ' Codes keep leading zeros; the delivery date is still read by Excel as a date
        plan.SetText("AD6", DtlSInp(vbTab & "邸名コード" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetGeneral("BO3", DtlSInp(vbTab & "納品日" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetText("BJ14", DtlSInp(vbTab & "住所" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        Dim curingShRingTree = DtlNInpDesc(vbTab & "養生シート輪木 (ｾｯﾄ)", vbTab & vbTab & vbTab & vbTab & "[3.6×5.4]" & vbTab & vbTab)
        If curingShRingTree > 0 Then
            plan.SetNumber("BA143", curingShRingTree)
        Else
            plan.SetNumber("BA143", 1)
            plan.Clear("BF143")
            plan.Clear("CB143")
        End If
        plan.SetCount("BA140", DtlNInpDesc(vbTab & "給水用スリーブホルダー・D10用 (箱)", vbTab & vbTab & "[50ﾊﾟｲ]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA141", DtlNInpDesc(vbTab & "排水用スリーブホルダー・D10用 (箱)", vbTab & vbTab & "[50ﾊﾟｲ 75ﾊﾟｲ]" & vbTab & vbTab))
        plan.SetCount("BA132", DtlNInpDesc(vbTab & "カットスクリュー・Ⅱ (袋)", vbTab & vbTab & vbTab & "[M12ﾖｳ 50ｺｲﾘ]" & vbTab & vbTab))
        plan.SetCount("BA146", DtlNInpDesc(vbTab & "スペーサーブロック (個)", vbTab & vbTab & vbTab & vbTab & "[H60・70・80]" & vbTab & vbTab))
        plan.SetCount("BA133", DtlNInpDesc(vbTab & "PCa基礎梁 敷き鉄板 (枚)", vbTab & vbTab & vbTab & vbTab & "[1.6t×200×300]" & vbTab & vbTab))
        plan.SetCount("BA134", DtlNInpDesc(vbTab & "PCa基礎梁 敷き鉄板 (枚)", vbTab & vbTab & vbTab & vbTab & "[3.2t×200×300]" & vbTab & vbTab))
        plan.SetCount("BA135", DtlNInpDesc(vbTab & "PCa基礎梁 土台用アンカー (本)", vbTab & vbTab & vbTab & "[M12×147]" & vbTab & vbTab))
        plan.SetCount("BA137", DtlNInpDesc(vbTab & "PCa基礎梁 ホールダウンカンカーボルト (本)", vbTab & "[M12×170]" & vbTab & vbTab))
        plan.SetCount("BA142", DtlNInpDesc(vbTab & "PCa基礎梁 BF用柱脚両ネジボルト (本)", vbTab & vbTab & "[M16×70]" & vbTab & vbTab))
        plan.SetCount("BA136", DtlNInpDesc(vbTab & "PCa基礎梁 ホールダウンカンカーボルト (本)", vbTab & "[M12×387]" & vbTab & vbTab))
        plan.SetCount("BA138", DtlNInpDesc(vbTab & "マグネット差筋アンカーD13 (ｾｯﾄ)", vbTab & vbTab & vbTab & "[直]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA139", DtlNInpDesc(vbTab & "マグネット差筋アンカーD13 (ｾｯﾄ)", vbTab & vbTab & vbTab & "[曲]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA145", DtlNInp(vbTab & "カットスクリューⅡ・専用ピット (個)" & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetCount("BA148", DtlNInpDesc(vbTab & "グリッパーM12アンカー用D16 (箱)", vbTab & vbTab & vbTab & "[TG1216D 50ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA144", DtlNInpDesc(vbTab & "結束線メッキ450 (ｹｰｽ)", vbTab & vbTab & vbTab & vbTab & "[20kg]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA149", DtlNInpDesc(vbTab & "Ｕボルト (ｾｯﾄ)", vbTab & vbTab & vbTab & vbTab & vbTab & "[M8]" & vbTab & vbTab & vbTab))
        ' Extend
        plan.SetCount("BA147", DtlNInpDesc(vbTab & "樹脂スペーサー (個)", vbTab & vbTab & vbTab & vbTab & "[70×80 50ｺ/ﾊｺ]" & vbTab & vbTab))
    End Sub
End Module
