Sub handwriting_v2()
    Dim names(10) As String, sizes(10) As Double, sp(10) As Double, pr(10) As Double
    names(0) = "方正静蕾简体": sizes(0) = 15: sp(0) = 0.5: pr(0) = 16
    names(1) = "汉仪井柏然体简": sizes(1) = 15: sp(1) = 0: pr(1) = 16
    names(2) = "文鼎大钢笔行楷": sizes(2) = 15: sp(2) = 0.5: pr(2) = 13
    names(3) = "世界那么大": sizes(3) = 16: sp(3) = -0.5: pr(3) = 10
    names(4) = "美玉体": sizes(4) = 15: sp(4) = 0: pr(4) = 10
    names(5) = "伯乐字库竹笋体": sizes(5) = 15: sp(5) = 0: pr(5) = 8
    names(6) = "华康翩翩体W3P": sizes(6) = 15: sp(6) = 0.5: pr(6) = 7
    names(7) = "伯乐童年体": sizes(7) = 15: sp(7) = 0: pr(7) = 6
    names(8) = "伯乐俏皮体": sizes(8) = 15: sp(8) = 0: pr(8) = 6
    names(9) = "BoLeYaYati": sizes(9) = 16: sp(9) = 0: pr(9) = 4
    names(10) = "汉仪PP体简": sizes(10) = 15: sp(10) = 0.5: pr(10) = 4

    Dim total As Double, i As Long
    total = 0
    For i = 0 To 10: total = total + pr(i): Next i

    VBA.Randomize

    Dim last As Double: last = 0.07
    Dim ch As Range, r As Long, acc As Double, ratio As Double, fs As Double, idx As Long

    Application.ScreenUpdating = False
    For Each ch In ActiveDocument.Characters
        r = Int(VBA.Rnd * total)
        acc = 0: idx = 0
        For i = 0 To 10
            acc = acc + pr(i)
            If r < acc Then idx = i: Exit For
        Next i

        ratio = last + (0.06 * VBA.Rnd - 0.03)
        If ratio > 0.11 Then ratio = 0.11
        If ratio < 0.03 Then ratio = 0.03
        last = ratio
        fs = sizes(idx) * (1 + ratio)

        ch.Font.Name = names(idx)
        ch.Font.Size = fs
        ch.Font.Position = (VBA.Rnd * 2 - 1) * 1.2
        ch.Font.Spacing = sp(idx) + VBA.Rnd * 0.8 - 0.4
        ch.Font.Scaling = 97 + Int(VBA.Rnd * 7)
        ch.Font.Color = RGB(30 + Int(VBA.Rnd * 10), 33 + Int(VBA.Rnd * 10), 50 + Int(VBA.Rnd * 10))
    Next
    Application.ScreenUpdating = True
End Sub
