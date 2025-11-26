Attribute VB_Name = "イミディエイト"
'=== 依存なし・名前検索の診断ツール（これだけで動く） ===
Public Sub Diag_LoadPrev_ByName()
    On Error GoTo ErrH

    Dim ws As Worksheet: Set ws = modSchema.GetEvalDataSheet()
    Debug.Print String(50, "-")
    Debug.Print "[DIAG] sheet =", ws.name

    ' 氏名
    Dim frm As MSForms.Frame
    Set frm = modEvalIOEntry.GetBasicInfoFrame(frmEval)

    Dim pname As String
    pname = GetTextByLabelInFrame(frm, "氏名")
    Debug.Print "[DIAG] name =", """" & pname & """", "len=", Len(pname)
If Trim$(pname) = "" Then Debug.Print "[DIAG][WARN] 氏名が空": Exit Sub


    ' 見出し列の解決（直書き）
    Dim look As Object: Set look = CreateObject("Scripting.Dictionary")
    look.CompareMode = 1

    look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.Name")
    If look("Basic.Name") = 0 Then look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "氏名")
    If look("Basic.Name") = 0 Then look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "Name")

    look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.ID")
    If look("Basic.ID") = 0 Then look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "BasicInfo_ID")
    If look("Basic.ID") = 0 Then look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "ID")

    look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.Age")
    If look("Basic.Age") = 0 Then look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "年齢")
    If look("Basic.Age") = 0 Then look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "Age")

    look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.EvalDate")
    If look("Basic.EvalDate") = 0 Then look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "評価日")
    If look("Basic.EvalDate") = 0 Then look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "EvalDate")

    ' 見出し確認
    DumpLook_Simple look, ws

    ' === ここから依存なしで候補収集 ===
    Dim nameCol As Long: nameCol = NzLng(look("Basic.Name"))
    If nameCol = 0 Then Debug.Print "[DIAG][ERR] 氏名列が見つからない": Exit Sub

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, nameCol).End(xlUp).row
    Dim hits() As Long, hitCnt As Long, r As Long
    Dim nm As String, key As String, keyQ As String

    keyQ = NormName(pname)
    For r = 2 To lastRow
        nm = CStr(ws.Cells(r, nameCol).value)
        key = NormName(nm)
        If key = keyQ Then
            hitCnt = hitCnt + 1
            ReDim Preserve hits(1 To hitCnt)
            hits(hitCnt) = r
        End If
    Next

    Debug.Print "[DIAG] hits =", hitCnt
    If hitCnt = 0 Then
        Debug.Print "[DIAG] 同名候補なし（正規化キー）=", keyQ
        Exit Sub
    End If

    ' 候補の中身を一覧
    Dim i As Long
    For i = 1 To hitCnt
        DumpCandidate_Simple ws, look, hits(i), i
    Next

    Debug.Print "[DIAG] done."
    Exit Sub
ErrH:
    Debug.Print "[DIAG][ERR]", Err.Number, Err.Description
End Sub

'--- 補助（このモジュール内だけで完結） ---
Private Function NzLng(v As Variant) As Long
    If IsNumeric(v) Then NzLng = CLng(v) Else NzLng = 0
End Function

Private Function NormName(ByVal s As String) As String
    s = Replace(s, vbCrLf, "")
    s = Replace(s, " ", "")
    s = Replace(s, "　", "")
    On Error Resume Next
    s = StrConv(s, vbNarrow) ' 全角→半角（可能なら）
    On Error GoTo 0
    NormName = LCase$(s)
End Function

Private Sub DumpLook_Simple(ByVal look As Object, ByVal ws As Worksheet)
    Dim k As Variant, c As Variant
    For Each k In Array("Basic.Name", "Basic.ID", "Basic.Age", "Basic.EvalDate")
        If look.Exists(k) Then
            c = NzLng(look(k))
            If c > 0 Then
                Debug.Print "[LOOK]", k, "Col", c, "hdr=""" & CStr(ws.Cells(1, c).value) & """"
            Else
                Debug.Print "[LOOK][MISS]", k
            End If
        Else
            Debug.Print "[LOOK][NONE]", k
        End If
    Next
End Sub

Private Sub DumpCandidate_Simple(ByVal ws As Worksheet, ByVal look As Object, ByVal rowNum As Long, ByVal idx As Long)
    Dim nm$, pid$, age$, dt$
    If NzLng(look("Basic.Name")) > 0 Then nm = CStr(ws.Cells(rowNum, look("Basic.Name")).value)
    If NzLng(look("Basic.ID")) > 0 Then pid = CStr(ws.Cells(rowNum, look("Basic.ID")).value)
    If NzLng(look("Basic.Age")) > 0 Then age = CStr(ws.Cells(rowNum, look("Basic.Age")).value)
    If NzLng(look("Basic.EvalDate")) > 0 Then dt = CStr(ws.Cells(rowNum, look("Basic.EvalDate")).value)
    Debug.Print "  [" & idx & "] row=" & rowNum & "  name=""" & nm & """  ID=" & pid & "  age=" & age & "  date=" & dt
End Sub
'=== ここまで ===





Public Sub Diag_Verify_NamePick()
    ' 目的の関数がプロジェクト内に「1つだけ」あるか確認
    Dim targets As Variant
    targets = Array("FindRowByNameWithPickLocal", "PickCandidateRowByNameLocal", "NormNameLocal")

    Dim cmp As VBIDE.VBComponent, cm As VBIDE.CodeModule
    Dim fn As Variant, line As Long, hits As Long

    Debug.Print "====== DIAG: function definitions ======"
    For Each fn In targets
        hits = 0
        For Each cmp In VBE.ActiveVBProject.VBComponents
            Set cm = cmp.CodeModule
            line = 1
            Do While cm.Find(CStr(fn) & "(", line, 1, cm.CountOfLines, 999, True, True, False)
                hits = hits + 1
                Debug.Print "DEF", fn, "in", cmp.name, "at line", line
                line = line + 1
            Loop
        Next cmp
        Debug.Print "TOTAL", fn, "=", hits
        If hits <> 1 Then Debug.Print "!! EXPECT 1 definition for", fn
    Next fn

    ' frmEval の cmdLoadPrev_Click が FindRowByNameWithPickLocal を呼んでいるか
    On Error Resume Next
    Set cm = VBE.ActiveVBProject.VBComponents("frmEval").CodeModule
    If cm Is Nothing Then
        Debug.Print "[NG] frmEval module not found"
        Exit Sub
    End If
    On Error GoTo 0

    Dim s As Long, e As Long
    s = 1
    If Not cm.Find("Sub cmdLoadPrev_Click", s, 1, cm.CountOfLines, 999, True, True, False) Then
        Debug.Print "[NG] cmdLoadPrev_Click not found in frmEval"
        Exit Sub
    End If
    e = s + 400: If e > cm.CountOfLines Then e = cm.CountOfLines

    If cm.Find("FindRowByNameWithPickLocal(", s, 1, e, 999, True, True, False) Then
        Debug.Print "[OK] cmdLoadPrev_Click uses FindRowByNameWithPickLocal"
    Else
        Debug.Print "[NG] cmdLoadPrev_Click does NOT call FindRowByNameWithPickLocal"
    End If

    Debug.Print "====== DIAG end ======"
End Sub



Public Sub RunEnsureCols()
    Call modEvalIOEntry.EnsureHeaderCol_BasicInfo(modSchema.GetEvalDataSheet())
End Sub


Public Sub Test_HeaderCheck()
    Dim ws As Worksheet, look As Object
    Set ws = modSchema.GetEvalDataSheet()
    Set look = BuildHeaderLookup(ws)

   Debug.Print "補助具:", modEvalIOEntry.FindColByHeaderExact(ws, "補助具")
Debug.Print "リスク:", modEvalIOEntry.FindColByHeaderExact(ws, "リスク")


End Sub



Public Sub DumpCheckParents()
    Dim c As MSForms.Control, p As Object, pp As Object
    For Each c In frmEval.Controls
        If TypeName(c) = "CheckBox" Then
            Set p = c.parent
            On Error Resume Next
            Set pp = p.parent
            On Error GoTo 0
            Debug.Print c.caption, "|", c.name, "|", _
                        TypeName(p), ":", p.name, "|", _
                        IIf(pp Is Nothing, "", TypeName(pp) & ":" & pp.name)
            Set pp = Nothing
        End If
    Next
End Sub

Sub Diag_ListOnActionBindings()
    Dim ws As Worksheet, shp As Shape
    Dim act As String
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        For Each shp In ws.Shapes
            act = ""
            act = shp.OnAction        ' フォームコントロール等のOnAction
            If Len(act) > 0 Then
                If InStr(1, LCase$(act), "loadevaluation_currentrow") > 0 _
                Or InStr(1, LCase$(act), "saveevaluation_currentrow") > 0 _
                Or InStr(1, LCase$(act), "loadevaluation_lastrow") > 0 Then
                    Debug.Print "[Sheet=" & ws.name & "] [Shape=" & shp.name & "] OnAction → " & act
                End If
            End If
        Next shp
    Next ws
    On Error GoTo 0
End Sub









  ' ROMページ：数値欄=Label+22px、備考=Label+28px を“絶対座標”で揃える（親違いOK）
Public Sub ROM_AlignFix_Set20()
    Const targetSmall As Long = 24
    Const targetNote  As Long = 28

    Dim c As Object, mp As Object, pg As Object, i As Long
    Dim bestGap As Double

    ' --- ROMページ特定 ---
    For Each c In frmEval.Controls
        If TypeName(c) = "MultiPage" Then
            For i = 0 To c.Pages.Count - 1
                If InStr(1, CStr(c.Pages(i).caption), "ROM", vbTextCompare) > 0 _
                Or InStr(1, CStr(c.Pages(i).caption), "主要関節", vbTextCompare) > 0 Then
                    Set mp = c: Set pg = c.Pages(i): Exit For
                End If
            Next
            If Not pg Is Nothing Then Exit For
        End If
    Next
    If pg Is Nothing Then Debug.Print "[ROM_AlignFix_Set20] ROM page not found": Exit Sub

    Dim ctrl As Object, txt As Object, lbl As Object, tmp As Object, tmpZ As Object
    Dim ml As Boolean, isBig As Boolean
    Dim desired As Single, curr As Single
    Dim adjSmall As Long, adjNote As Long, skip As Long

    For Each ctrl In pg.Controls
        If TypeName(ctrl) = "TextBox" Then
            Set txt = ctrl

            ' --- 備考候補の判定 ---
            ml = False: On Error Resume Next: ml = txt.multiline: On Error GoTo 0
            isBig = (ml Or txt.Height >= 80 Or txt.Width >= 400 _
                    Or InStr(1, UCase$(txt.name), "NOTE") > 0 _
                    Or InStr(1, UCase$(txt.tag & ""), "NOTE") > 0)

            ' --- ラベル特定 ---
            Set lbl = Nothing
            If isBig Then
                ' ① 親内の「備考」ラベル
                For Each tmp In txt.parent.Controls
                    If TypeName(tmp) = "Label" Then
                        If InStr(1, CStr(tmp.caption), "備考", vbTextCompare) > 0 Then Set lbl = tmp: Exit For
                    End If
                Next tmp
                ' ② 見つからなければページ全体の「備考」ラベル
                If lbl Is Nothing Then
                    For Each tmpZ In pg.Controls
                        If TypeName(tmpZ) = "Label" Then
                            If InStr(1, CStr(tmpZ.caption), "備考", vbTextCompare) > 0 Then Set lbl = tmpZ: Exit For
                        End If
                    Next tmpZ
                End If
            End If
            ' ③-補：親内で見つからなければ、ページ全体で最近左（<=）ラベルを探す
If lbl Is Nothing Then
    bestGap = 1E+20
    Dim d As Double   ' ← ②で説明する d の宣言。既に上で宣言していれば不要
    For Each tmp In txt.parent.Controls
        If TypeName(tmp) = "Label" Then
            If tmp.left <= txt.left And tmp.Width <= 120 _
               And (LenB(CStr(tmp.caption)) >= 2 Or tmp.Width >= 12) Then

                d = AbsTop(txt) - AbsTop(tmp)  ' 上にある距離だけ採用
                If d >= 0 And d <= 120 Then
                    If d < bestGap Then Set lbl = tmp: bestGap = d
                End If
            End If
        End If
    Next tmp
End If



            ' --- 揃え ---
            If Not lbl Is Nothing Then
              desired = AbsTop(lbl) + IIf(isBig, targetNote, targetSmall)


                curr = AbsTop(txt)
                If Abs(curr - desired) > 0.5 Then
                    txt.Top = txt.Top + (desired - curr)
                    If isBig Then adjNote = adjNote + 1 Else adjSmall = adjSmall + 1
                Else
                    skip = skip + 1
                End If
            Else
                skip = skip + 1
            End If
        End If
    Next ctrl

    

    Debug.Print "[ROM_AlignFix_Set20] AdjustedSmall=" & adjSmall & "  AdjustedNote=" & adjNote & "  Skipped=" & skip
End Sub






' 備考だけを確実に整列：Label(「備考」)の24px下へ
Public Sub ROM_NoteFix_Once()
    Const target As Long = 24
    Dim c As Object, mp As Object, pg As Object, i As Long
    Dim ctrl As Object, lbl As Object, tb As Object
    Dim ml As Boolean, oldTop As Single

    ' ROMページ特定
    For Each c In frmEval.Controls
        If TypeName(c) = "MultiPage" Then
            Set mp = c
            For i = 0 To mp.Pages.Count - 1
                If InStr(1, CStr(mp.Pages(i).caption), "ROM", vbTextCompare) > 0 _
                Or InStr(1, CStr(mp.Pages(i).caption), "主要関節", vbTextCompare) > 0 Then
                    Set pg = mp.Pages(i): Exit For
                End If
            Next
            If Not pg Is Nothing Then Exit For
        End If
    Next
    If pg Is Nothing Then Debug.Print "[NoteFix] ROM page not found": Exit Sub

    ' 「備考」ラベル
    For Each ctrl In pg.Controls
        If TypeName(ctrl) = "Label" Then
            If InStr(1, CStr(ctrl.caption), "備考", vbTextCompare) > 0 Then Set lbl = ctrl: Exit For
        End If
    Next
    If lbl Is Nothing Then Debug.Print "[NoteFix] 備考ラベルなし": Exit Sub

    ' 最大サイズのMultiLineテキスト（備考本体）
    For Each ctrl In pg.Controls
        If TypeName(ctrl) = "TextBox" Then
            ml = False: On Error Resume Next: ml = ctrl.multiline: On Error GoTo 0
            If ml Or ctrl.Height >= 80 Or ctrl.Width >= 400 Then
                If tb Is Nothing Then
                    Set tb = ctrl
                ElseIf ctrl.Height * ctrl.Width > tb.Height * tb.Width Then
                    Set tb = ctrl
                End If
            End If
        End If
    Next
    If tb Is Nothing Then Debug.Print "[NoteFix] 備考テキストなし": Exit Sub

    oldTop = tb.Top
    tb.Top = lbl.Top + target
    Debug.Print "[NoteFix] Top: " & oldTop & " -> " & tb.Top & "  (Label.Top=" & lbl.Top & ", Δ=" & (tb.Top - lbl.Top) & ")"
End Sub



' 親チェーンを最大20段までで打ち切る安全版
Private Function AbsTop(ByVal o As Object) As Single
    On Error Resume Next
    Dim t As Single: t = NzTop(o)
    Dim p As Object: Set p = GetParentSafe(o)
    Dim guard As Long
    Do While Not p Is Nothing And guard < 20
        t = t + NzTop(p)
        Set p = GetParentSafe(p)
        guard = guard + 1
    Loop
    AbsTop = t
End Function

Private Function NzTop(ByVal o As Object) As Single
    On Error Resume Next
    NzTop = o.Top
End Function

Private Function GetParentSafe(ByVal o As Object) As Object
    On Error Resume Next
    Set GetParentSafe = o.parent
End Function







































' ROMページ内の全CheckBoxを「元位置から非累積で12px上」に配置（高さ/フォントは触らない）
Public Sub ROM_CheckBoxes_Up12_OnROM_Recursive_Once_V2()
    Dim mp As Object, pg As Object, i As Long, found As Boolean
    Dim stk As Collection, CONT As Object, c As Object
    Dim j As Long, baseTop As Double, pos As Long
    Dim tagKey As String: tagKey = "CBBase="

    ' ?? ROMページを特定（Captionに ROM / ＲＯＭ / 主要関節 / 関節可動域 を含む）??
    For Each mp In frmEval.Controls
        If TypeName(mp) = "MultiPage" Then
            For i = 0 To mp.Pages.Count - 1
                Set pg = mp.Pages(i)
                If (InStr(1, CStr(pg.caption), "ROM", vbTextCompare) > 0) _
                   Or (InStr(1, CStr(pg.caption), "ＲＯＭ", vbTextCompare) > 0) _
                   Or (InStr(1, CStr(pg.caption), "主要関節", vbTextCompare) > 0) _
                   Or (InStr(1, CStr(pg.caption), "関節可動域", vbTextCompare) > 0) Then
                    found = True: Exit For
                End If
            Next
            If found Then Exit For
        End If
    Next
    If Not found Then MsgBox "ROMページが見つかりません。", vbExclamation: Exit Sub

    ' ?? 入れ子(Frame, Page, MultiPage内のPage)も含めて走査（VBA Collection スタック）??
    Set stk = New Collection
    stk.Add pg

    Do While stk.Count > 0
        Set CONT = stk(stk.Count): stk.Remove stk.Count

        On Error Resume Next
        For Each c In CONT.Controls
            ' 子コンテナはスタックに積む
            Select Case TypeName(c)
                Case "Frame", "Page"
                    stk.Add c
                Case "MultiPage"
                    For j = 0 To c.Pages.Count - 1
                        stk.Add c.Pages(j)
                    Next
            End Select

            ' CheckBoxだけ Top を「元Top?12」に（非累積／高さは触らない）
            If TypeName(c) = "CheckBox" Then
                With c
                    pos = InStr(1, .tag, tagKey, vbTextCompare)
                    If pos > 0 Then
                        baseTop = val(Mid$(.tag, pos + Len(tagKey)))
                    Else
                        baseTop = .Top
                        If Len(.tag) > 0 Then
                            .tag = .tag & "|" & tagKey & CStr(baseTop)
                        Else
                            .tag = tagKey & CStr(baseTop)
                        End If
                    End If
                    .Top = baseTop - 12
                End With
            End If
        Next
        On Error GoTo 0
    Loop
End Sub







' ROMタブの最終検証：TextBox高さ≠20 と、CheckBoxが「元Top?12」からズレている件数を表示
Public Sub ROM_VerifyOnce()
    Dim mp As Object, pg As Object, c As Object, i As Long, found As Boolean
    Dim ngTB As Long, ngCB As Long, base As Double, pos As Long, cap As String

    ' ROMページ特定
    For Each mp In frmEval.Controls
        If TypeName(mp) = "MultiPage" Then
            For i = 0 To mp.Pages.Count - 1
                cap = CStr(mp.Pages(i).caption)
                If InStr(1, cap, "ROM", vbTextCompare) > 0 Or _
                   InStr(1, cap, "ＲＯＭ", vbTextCompare) > 0 Or _
                   InStr(1, cap, "主要関節", vbTextCompare) > 0 Or _
                   InStr(1, cap, "関節可動域", vbTextCompare) > 0 Then
                    Set pg = mp.Pages(i): found = True: Exit For
                End If
            Next
            If found Then Exit For
        End If
    Next
    If Not found Then Debug.Print "[VERIFY] ROM page not found": Exit Sub

    ' 検証
    For Each c In pg.Controls
        If TypeName(c) = "TextBox" Then
            If c.multiline = False And c.Height <> 15 Then ngTB = ngTB + 1
        ElseIf TypeName(c) = "CheckBox" Then
            pos = InStr(1, c.tag, "CBBase=", vbTextCompare)
            If pos > 0 Then
                base = val(Mid$(c.tag, pos + 7))
                If Abs((base - 12) - c.Top) > 0.5 Then ngCB = ngCB + 1
            Else
                ngCB = ngCB + 1  ' 基準未記録もズレ扱い
            End If
        End If
    Next

    Debug.Print "[VERIFY] NG TextBoxes (H<>20) =", ngTB
    Debug.Print "[VERIFY] NG CheckBoxes (Top<>base-12) =", ngCB
End Sub




' ROMページ内の全ての単行TextBoxを高さ20に固定（Frameや入れ子も含めて再帰）
Public Sub ROM_Fix_TextBoxHeight_Recursive_OnROM_Once()
    Const h As Single = 15
    Dim mp As Object, pg As Object, i As Long, found As Boolean

    ' ROMページを特定
    For Each mp In frmEval.Controls
        If TypeName(mp) = "MultiPage" Then
            For i = 0 To mp.Pages.Count - 1
                Set pg = mp.Pages(i)
                If InStr(1, CStr(pg.caption), "ROM", vbTextCompare) > 0 _
                   Or InStr(1, CStr(pg.caption), "ＲＯＭ", vbTextCompare) > 0 _
                   Or InStr(1, CStr(pg.caption), "主要関節", vbTextCompare) > 0 _
                   Or InStr(1, CStr(pg.caption), "関節可動域", vbTextCompare) > 0 Then
                    found = True: Exit For
                End If
            Next
            If found Then Exit For
        End If
    Next
    If Not found Then MsgBox "ROMページが見つかりません。": Exit Sub

    ' 再帰処理開始
    Call FixTextBoxHeightRecursive(pg, h)
End Sub

Private Sub FixTextBoxHeightRecursive(CONT As Object, h As Single)
    Dim c As Control, j As Long
    On Error Resume Next
    For Each c In CONT.Controls
        Select Case TypeName(c)
            Case "Frame", "Page"
                Call FixTextBoxHeightRecursive(c, h)
            Case "MultiPage"
                For j = 0 To c.Pages.Count - 1
                    Call FixTextBoxHeightRecursive(c.Pages(j), h)
                Next
            Case "TextBox"
                If c.multiline = False Then c.Height = h
        End Select
    Next
    On Error GoTo 0
End Sub




'--- 対象ページ（筋力/MMT）の特定 ---
Private Function GetMMTPage() As Object
    Dim c As Object, mp As Object, i As Long
    For Each c In frmEval.Controls
        If TypeName(c) = "MultiPage" Then
            Set mp = c
            For i = 0 To mp.Pages.Count - 1
                Dim cap As String
                cap = mp.Pages(i).caption
                If InStr(cap, "MMT") > 0 Or InStr(cap, "筋力") > 0 Then
                    Set GetMMTPage = mp.Pages(i)
                    Exit Function
                End If
            Next
        End If
    Next
    Set GetMMTPage = Nothing
End Function

'--- 自動生成タグのものだけ削除 ---
Private Sub MMT_ClearGen(pg As Object)
    Dim idx As Long
    For idx = pg.Controls.Count - 1 To 0 Step -1
        If left$(pg.Controls(idx).tag & "", 6) = "MMTGEN" Then
            pg.Controls.Remove pg.Controls(idx).name
        End If
    Next
End Sub

'--- 1ページぶんのレイアウト生成 ---
Private Sub BuildPage(pg As Object, items As Variant)
    Const ROW_H As Single = 24
    Const LBL_W As Single = 130
    Const COL_W As Single = 90
    Const gap As Single = 12

    Dim x0 As Single, y0 As Single
    x0 = 20: y0 = 28

    ' 見出し
    MakeLabel pg, "lblHdr_Muscle", "筋群", x0, y0 - 20, 60, 18
    MakeLabel pg, "lblHdr_R", "右", x0 + LBL_W + gap, y0 - 20, 30, 18
    MakeLabel pg, "lblHdr_L", "左", x0 + LBL_W + gap + COL_W + gap, y0 - 20, 30, 18

    Dim i As Long, y As Single
    y = y0
    For i = LBound(items) To UBound(items)
        Dim key As String: key = CStr(items(i))

        MakeLabel pg, "lbl_" & key, key, x0, y + 3, LBL_W, 18
        MakeCombo pg, "cboR_" & key, x0 + LBL_W + gap, y, COL_W, 18
        MakeCombo pg, "cboL_" & key, x0 + LBL_W + gap + COL_W + gap, y, COL_W, 18

        y = y + ROW_H
    Next i
End Sub

'--- Label 生成 ---
Private Sub MakeLabel(pg As Object, nm As String, cap As String, L As Single, t As Single, w As Single, h As Single)
    Dim o As MSForms.Label
    Set o = pg.Controls.Add("Forms.Label.1", nm, True)
    With o
        .caption = cap
        .left = L: .Top = t: .Width = w: .Height = h
        .tag = "MMTGEN"
    End With
End Sub

'--- ComboBox 生成（MMT 0～5） ---
Private Sub MakeCombo(pg As Object, nm As String, L As Single, t As Single, w As Single, h As Single)
    Dim o As MSForms.ComboBox
    Set o = pg.Controls.Add("Forms.ComboBox.1", nm, True)
    With o
        .left = L: .Top = t: .Width = w: .Height = h
        .Style = fmStyleDropDownList
        .tag = "MMTGEN"
        .BoundColumn = 1
        .List = Split("0,1,2,3,4,5", ",")
    End With
End Sub



'=== MMT 兄弟ページ方式：MMT_上肢 / MMT_下肢 を追加して項目生成 ===
Public Sub MMT_BuildSiblingTabs()
    Dim mp As Object, iMMT As Long
    If Not FindMMT_MultiPage(mp, iMMT) Then
        MsgBox "MMT/筋力 ページが見つかりません。", vbExclamation: Exit Sub
    End If

    Dim pgUpper As Object, pgLower As Object
    Set pgUpper = EnsurePage(mp, "MMT_上肢", iMMT + 1)
    Set pgLower = EnsurePage(mp, "MMT_下肢", iMMT + 2)

    Dim upperItems, lowerItems
    upperItems = Array("肩屈曲", "肩伸展", "肩外転", "肩内旋", "肩外旋", "肘屈曲", "肘伸展", "前腕回内", "前腕回外", "手関節掌屈", "手関節背屈", "指屈曲", "指伸展", "母指対立")
    lowerItems = Array("股屈曲", "股伸展", "股外転", "股内転", "膝屈曲", "膝伸展", "足関節背屈", "足関節底屈", "母趾伸展")

    ClearGenerated pgUpper: ClearGenerated pgLower
    BuildMMTPage pgUpper, upperItems
    BuildMMTPage pgLower, lowerItems

    MsgBox "MMT_上肢／MMT_下肢 を作成しました。", vbInformation
End Sub

'--- MMTページを含む MultiPage とそのインデックスを取得 ---
Private Function FindMMT_MultiPage(ByRef mp As Object, ByRef idx As Long) As Boolean
    Dim c As Object, i As Long
    For Each c In frmEval.Controls
        If TypeName(c) = "MultiPage" Then
            For i = 0 To c.Pages.Count - 1
                Dim cap$: cap = c.Pages(i).caption
                If InStr(cap, "MMT") > 0 Or InStr(cap, "筋力") > 0 Then
                    Set mp = c: idx = i: FindMMT_MultiPage = True: Exit Function
                End If
            Next
        End If
    Next
End Function

'--- 指定位置にページを用意（あれば再利用） ---
Private Function EnsurePage(mp As Object, title As String, atIndex As Long) As Object
    Dim i As Long
    For i = 0 To mp.Pages.Count - 1
        If mp.Pages(i).caption = title Then Set EnsurePage = mp.Pages(i): Exit Function
    Next
    Dim pg As Object
    Set pg = mp.Pages.Add
    pg.caption = title
    If atIndex >= 0 And atIndex < mp.Pages.Count Then mp.Pages(mp.Pages.Count - 1).Index = atIndex
    Set EnsurePage = pg
End Function

'--- 自動生成の掃除 ---
Private Sub ClearGenerated(pg As Object)
    Dim j As Long
    For j = pg.Controls.Count - 1 To 0 Step -1
        If left$(pg.Controls(j).tag & "", 6) = "MMTGEN" Then pg.Controls.Remove pg.Controls(j).name
    Next
End Sub

'--- MMT 1ページ分のUI生成 ---
Private Sub BuildMMTPage(pg As Object, items As Variant)
    Const ROW_H As Single = 24, LBL_W As Single = 130, COL_W As Single = 90, gap As Single = 12
    Dim x0 As Single, y0 As Single: x0 = 20: y0 = 28

    MakeLbl pg, "lblHdrMus", "筋群", x0, y0 - 20, 60, 18
    MakeLbl pg, "lblHdrR", "右", x0 + LBL_W + gap, y0 - 20, 30, 18
    MakeLbl pg, "lblHdrL", "左", x0 + LBL_W + gap + COL_W + gap, y0 - 20, 30, 18

    Dim i As Long, y As Single: y = y0
    For i = LBound(items) To UBound(items)
        Dim key$: key = CStr(items(i))
        MakeLbl pg, "lbl_" & key, key, x0, y + 3, LBL_W, 18
        MakeCbo pg, "cboR_" & key, x0 + LBL_W + gap, y, COL_W, 18
        MakeCbo pg, "cboL_" & key, x0 + LBL_W + gap + COL_W + gap, y, COL_W, 18
        y = y + ROW_H
    Next
End Sub

Private Sub MakeLbl(pg As Object, nm$, cap$, L!, t!, w!, h!)
    Dim o As MSForms.Label
    Set o = pg.Controls.Add("Forms.Label.1", nm, True)
    o.caption = cap: o.left = L: o.Top = t: o.Width = w: o.Height = h: o.tag = "MMTGEN"
End Sub

Private Sub MakeCbo(ByVal pg As Object, ByVal nm As String, _
                    ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim o As MSForms.ComboBox
    Set o = pg.Controls.Add("Forms.ComboBox.1", nm, True)
    With o
        .left = L: .Top = t: .Width = w: .Height = h
        .Style = fmStyleDropDownList
        .BoundColumn = 1
        .List = Split("0,1,2,3,4,5", ",")
        .tag = "MMTGEN"
    End With
End Sub





'=== MMTの子タブ（上肢／下肢）を、MMTページ内のFrameに収容して作成 ===
Public Sub MMT_BuildChildTabs_Frame()
    Dim pg As Object
    Set pg = GetMMTPage()
    If pg Is Nothing Then MsgBox "MMTページが見つかりません。", vbExclamation: Exit Sub

    Dim fra As MSForms.Frame, mp As MSForms.MultiPage
    On Error Resume Next
    Set fra = pg.Controls("fraMMTWrap")
    On Error GoTo 0
    If fra Is Nothing Then
        ' Frameをフォームに追加してから親をMMTページへ
        Set fra = frmEval.Controls.Add("Forms.Frame.1", "fraMMTWrap", True)
        Set fra.parent = pg
        With fra
            .caption = ""
            .left = 12: .Top = 12
            .Width = 820: .Height = 420
            .tag = "MMTGEN"
        End With
    End If

    On Error Resume Next
    Set mp = fra.Controls("mpMMTChild")
    On Error GoTo 0
    If mp Is Nothing Then
        Set mp = fra.Controls.Add("Forms.MultiPage.1", "mpMMTChild", True)
        With mp
            .left = 6: .Top = 6
            .Width = fra.Width - 12
            .Height = fra.Height - 12
            .Style = 0
            .TabsPerRow = 4
            .Pages.Clear
            .Pages.Add.caption = "上肢"
            .Pages.Add.caption = "下肢"
        End With
    End If

    ' 中身を構築
    MMT_ClearGen mp.Pages(0)
    MMT_ClearGen mp.Pages(1)
    BuildPage mp.Pages(0), Array("肩屈曲", "肩伸展", "肩外転", "肩内旋", "肩外旋", "肘屈曲", "肘伸展", "前腕回内", "前腕回外", "手関節掌屈", "手関節背屈", "指屈曲", "指伸展", "母指対立")
    BuildPage mp.Pages(1), Array("股屈曲", "股伸展", "股外転", "股内転", "膝屈曲", "膝伸展", "足関節背屈", "足関節底屈", "母趾伸展")

    MsgBox "MMTページ内に子タブ（上肢／下肢）を作成しました。", vbInformation
End Sub



