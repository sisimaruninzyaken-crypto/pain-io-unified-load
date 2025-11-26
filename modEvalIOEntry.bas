Attribute VB_Name = "modEvalIOEntry"
Option Explicit

Public Const EVAL_SHEET_NAME As String = "EvalData"

' === 補助具/リスク フレーム名（固定用） ===
Private Const FRM_AIDS As String = "Frame33"
Private Const FRM_RISK As String = "Frame34"
Private Const IO_TRACE As Boolean = False



Public Sub LoadEvaluation_CurrentRow()
    MsgBox "この入口は廃止しました。読み込みは「名前→直近候補から選択」に統一しています。", vbInformation
End Sub

' ★ここを退避名にして必ず閉じる
Private Sub LoadEvaluation_fromLastRow_OBSOLETE()
End Sub




Private Sub IO_T(ParamArray a())
    If Not IO_TRACE Then Exit Sub
    Dim i As Long, s As String
    For i = LBound(a) To UBound(a): s = s & IIf(i > 0, " ", "") & CStr(a(i)): Next
    Debug.Print Format(Now, "hh:nn:ss"), s
End Sub

Private Sub IO_SafeRunSave(procName As String, ws As Worksheet, r As Long, owner As Object)
    On Error GoTo EH
    IO_T "[RUN] target", procName

    
    IO_T "[SAVE] call", procName
    Application.Run procName, ws, r, owner
    IO_T "[SAVE] ok", procName
    Exit Sub
EH:
    IO_T "[SAVE] NG", procName, "Err", Err.Number, Err.Description
    Err.Clear
End Sub

Private Sub IO_SafeRunLoad(procName As String, ws As Worksheet, r As Long, owner As Object)
    On Error GoTo EH
    IO_T "[LOAD] call", procName
    Application.Run procName, ws, r, owner
    IO_T "[LOAD] ok", procName
    Exit Sub
EH:
    IO_T "[LOAD] NG", procName, "Err", Err.Number, Err.Description
    Err.Clear
End Sub







Private Sub t(ParamArray a())
    If Not IO_TRACE Then Exit Sub
    Dim i As Long, s As String
    For i = LBound(a) To UBound(a)
        s = s & IIf(i > 0, " ", "") & CStr(a(i))
    Next
    Debug.Print Format(Now, "hh:nn:ss"), s
End Sub




' ★[OBSOLETE] 直接呼ばないこと。保存は cmdSave_Click → SaveEvaluation_Append_From Me に統一。
Public Sub SaveEvaluation_Append()

    EnsureFormLoaded
    Dim ws As Worksheet: Set ws = EnsureEvalSheet(EVAL_SHEET_NAME)
    Dim r As Long: r = NextAppendRow(ws)
    SaveAllSectionsToSheet ws, r, frmEval
    MsgBox "保存しました: " & ws.name & "!" & r, vbInformation
End Sub

' ★[OBSOLETE] 直接呼ばない。読み込みは LoadEvaluation_ByName_From に一本化。
Private Sub LoadEvaluation_LastRow_OBSOLETE(owner As Object)

    MsgBox "この入口は廃止しました。読み込みは『名前→直近候補から選択』に統一しています。", vbInformation
End Sub


Private Sub SaveEvaluation_CurrentRow_OBSOLETE()
    MsgBox "この入口は廃止しました。保存は『追加保存（Append）』に統一しています。", vbInformation
End Sub

' ★[OBSOLETE] 直接呼ばないこと。読み込みは LoadEvaluation_ByName_From 経由に統一。
Private Sub LoadEvaluation_CurrentRow_OBSOLETE()

    EnsureFormLoaded
    Dim ws As Worksheet: Set ws = EnsureEvalSheet(EVAL_SHEET_NAME)
    Dim r As Long: r = ActiveCell.row: If r < 2 Then r = 2
    LoadAllSectionsFromSheet ws, r, frmEval
    MsgBox "読み込みました: " & ws.name & "!" & r, vbInformation
End Sub

'======================== 実体：全部まとめて呼ぶ ========================

' ===== すべて保存 =====
Public Sub SaveAllSectionsToSheet(ws As Worksheet, r As Long, owner As Object)


   ' 保存ハブ：EvalData 1 行分にまとめて書き込む
' 保存順のイメージ：
'   1) 基本情報（Basic）
'   2) 麻痺 / ROM / 姿勢
'   3) MMT / 感覚 / トーン・反射
'   4) 疼痛（Pain IO）
'   5) テスト・評価（10m / TUG / 握力 / 5回立ち / セミタンデム）
'   6) 補助具 / リスク（チェック群）
'   7) ADL（IO_ADL）

   
   

    ' 基本情報（このモジュール内の実装）
    Call SaveBasicInfoToSheet_FromMe(ws, r, owner)



    ' 麻痺 / ROM（既にOK）
    IO_SafeRunSave "SaveParalysisToSheet", ws, r, owner
    IO_SafeRunSave "SaveROMToSheet", ws, r, owner
    IO_SafeRunSave "SavePostureToSheet", ws, r, owner
    


    ' 必要になったら順次ON
    'IO_SafeRunSave "SaveMMTToSheet", ws, r, owner
    IO_SafeRunSave "SaveSensoryToSheet", ws, r, owner
     'Call Mirror_SensoryIO(ws, r)    'Legacy互換：現行仕様では未使用のため停止
    IO_SafeRunSave "modToneReflexIO.SaveToneReflexToSheet", ws, r, owner
  

    Call SavePainToSheet(ws, r, owner)
     Call Save_TestEvalToSheet(ws, r, owner)





    ' --- 補助具/リスクのCSV保存 ---
Dim cA As Long, cR As Long

cA = EnsureHeaderCol(ws, "補助具")
ws.Cells(r, cA).value = SerializeChecks(owner, FRM_AIDS, True)

cR = EnsureHeaderCol(ws, "リスク")
ws.Cells(r, cR).value = SerializeChecks(owner, FRM_RISK, False)

#If APP_DEBUG Then
    Debug.Print "[RowHub] r=" & r & " | ws=" & ThisWorkbook.Worksheets("EvalData").name
#End If

Call Save_ADL_AtRow(ws, r)




End Sub

' ===== すべて読込 =====
Public Sub LoadAllSectionsFromSheet(ws As Worksheet, r As Long, owner As Object)
    Dim nm As String
    Dim rLatest As Long

    ' ★同じ名前なら、その人の「最新行」に読み込み行を差し替える
    nm = Trim$(owner.txtName.Text)
    If Len(nm) > 0 Then
        rLatest = FindLatestRowByName(ws, nm)
        If rLatest > 0 Then r = rLatest
    End If

    '（この下に元からある LoadBasicInfoFromSheet_FromMe 以降が続く）



    'IO_SafeRunLoad "LoadBasicInfoFromSheet_FromMe", ws, r, owner
    Call LoadBasicInfoFromSheet_FromMe(ws, r, owner)
    Call LoadParalysisFromSheet(ws, r, owner)
    Call LoadROMFromSheet(ws, r, owner)
    Call LoadPostureFromSheet(ws, r, owner)
    
    Debug.Print "[TESTEVAL-LOAD] calling Load_TestEvalFromSheet r=" & r
    Call Load_TestEvalFromSheet(ws, r, owner)

    'Call MMT.LoadMMTFromSheet(ws, r, owner)
    Call modToneReflexIO.LoadToneReflexFromSheet(ws, r, owner)


   

    'IO_SafeRunLoad "LoadPainFromSheet",       ws, r, owner
    
    ' 補助具
Dim cA As Long
cA = FindHeaderCol(ws, "補助具")
If cA > 0 Then
    DeserializeChecks owner, "Frame33", CStr(ws.Cells(r, cA).value), True   ' 補助具
End If

' リスク
Dim cR As Long
cR = FindHeaderCol(ws, "リスク")
If cR > 0 Then
    DeserializeChecks owner, "Frame34", CStr(ws.Cells(r, cR).value), False  ' リスク
End If
    
End Sub




' ★[ENTRY] 評価読み込みの正規入口。UIの読み込みは必ずここ経由に統一。
Public Sub LoadEvaluation_ByName_From(owner As Object)
    EnsureFormLoaded
    Dim ws As Worksheet: Set ws = EnsureEvalSheet(EVAL_SHEET_NAME)
    Dim nm As String: nm = Trim$(owner.txtName.Text)
    If Len(nm) = 0 Then
        MsgBox "氏名を入力してください。", vbExclamation
        Exit Sub
    End If

    Dim r As Long: r = FindLatestRowByName(ws, nm)
    If r = 0 Then
        MsgBox "該当データがありません。", vbInformation
        Exit Sub
    End If

    ' ★ここに追加（誤読込ガード）
    Dim cName As Long
    cName = FindColByHeaderExact(ws, "氏名")
    If cName = 0 Then cName = FindColByHeaderExact(ws, "利用者名")
    If cName = 0 Then cName = FindColByHeaderExact(ws, "名前")
    If cName = 0 Then
        MsgBox "氏名列が見つかりません。", vbExclamation
        Exit Sub
    End If
    If StrComp(CStr(ws.Cells(r, cName).value), nm, vbTextCompare) <> 0 Then
        MsgBox "選択行の氏名が入力名と一致しません。読み込みを中止します。", vbExclamation
        Exit Sub
    End If
    ' ★ここまで

    t "[ENTRY] Load by NAME", ws.name, "row", r
    LoadAllSectionsFromSheet ws, r, owner
End Sub


' 下から遡って氏名一致の最新行を返す（見出しは「氏名」「利用者名」「名前」を順に探す）
Private Function FindLatestRowByName(ws As Worksheet, nameText As String) As Long
    Dim c As Long
    c = FindHeaderCol(ws, "氏名")
    If c = 0 Then c = FindHeaderCol(ws, "利用者名")
    If c = 0 Then c = FindHeaderCol(ws, "名前")
    If c = 0 Then Exit Function

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, c).End(xlUp).row
    Dim r As Long
    For r = lastRow To 2 Step -1      ' 1行目は見出し想定
        If ws.Cells(r, c).value = nameText Then
            FindLatestRowByName = r
            Exit Function
        End If
    Next r
End Function







'======================== 補助：フォーム／シート／行 ========================

Private Sub EnsureFormLoaded()
    On Error Resume Next
    Dim t$: t = frmEval.caption            ' 参照できればロード済み
    If Err.Number <> 0 Then Load frmEval
    On Error GoTo 0
    If frmEval.Visible = False Then frmEval.Show vbModeless   ' モデルレスで操作可
End Sub

Private Function EnsureEvalSheet(sheetName As String) As Worksheet
    On Error Resume Next
    Set EnsureEvalSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If EnsureEvalSheet Is Nothing Then
        Set EnsureEvalSheet = ThisWorkbook.Worksheets.Add(After:=Sheets(Sheets.Count))
        On Error Resume Next
        EnsureEvalSheet.name = sheetName   ' 既存名ならExcelが自動リネーム
        On Error GoTo 0
    End If
End Function



Private Function LastDataRow(ws As Worksheet) As Long
    On Error Resume Next
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    LastDataRow = IIf(f Is Nothing, 1, f.row)
End Function

Private Function NextAppendRow(ws As Worksheet) As Long
    Dim lr As Long: lr = LastDataRow(ws)
    NextAppendRow = IIf(lr < 2, 2, lr + 1)
End Function


Public Sub SaveEvaluation_Append_From(owner As Object)
    Dim ws As Worksheet: Set ws = EnsureEvalSheet(EVAL_SHEET_NAME)
    Dim r As Long: r = NextAppendRow(ws)
    'r = WorksheetFunction.Max(ws.Cells(ws.rows.Count, 156).End(xlUp).row, ws.Cells(ws.rows.Count, 157).End(xlUp).row) + 1


    t "[ENTRY] Save to", ws.name, "row", r
    ' ★変更点のみ保存（chkDiffOnly=ONなら前回値を事前コピー）
Dim nm As String: nm = Trim$(owner.txtName.Text)
If Len(nm) = 0 Then MsgBox "氏名を入力してから保存してください。", vbExclamation: Exit Sub

Dim diffOnly As Boolean
On Error Resume Next
diffOnly = CBool(owner.Controls("chkDiffOnly").value)  ' 無ければ False のまま
On Error GoTo 0

If False Then ' diffOnly And Len(nm) > 0 Then
    Dim rOld As Long: rOld = FindLatestRowByName(ws, nm)
    If rOld > 0 Then
        Dim lastCol As Long
        lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).value = _
            ws.Range(ws.Cells(rOld, 1), ws.Cells(rOld, lastCol)).value
    End If
End If

   ' ★氏名セルを必ず現在入力で上書き（前回コピーの取り違い防止）
Dim cName As Long
cName = FindColByHeaderExact(ws, "氏名"): If cName = 0 Then cName = FindColByHeaderExact(ws, "利用者名"): If cName = 0 Then cName = FindColByHeaderExact(ws, "名前")
If cName > 0 Then ws.Cells(r, cName).value = nm

 ws.Cells(r, 1).value = r
  
    SaveAllSectionsToSheet ws, r, owner
    t "[ENTRY] Save done"
End Sub

Private Sub LoadEvaluation_LastRow_From_OBSOLETE(owner As Object)
    MsgBox "この入口は廃止しました。読み込みは『名前→直近候補から選択』に統一しています。", vbInformation
End Sub




' ====== 基本情報の保存/読込（このモジュール内） ======

' 見出しの列を取得（無ければ新規作成）
Private Function EnsureHeaderCol(ws As Worksheet, header As String) As Long
    Dim f As Range
    Set f = ws.rows(1).Find(What:=header, LookAt:=xlWhole)
    If f Is Nothing Then
        EnsureHeaderCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + IIf(ws.Cells(1, 1).value <> "", 1, 0)
        If EnsureHeaderCol = 0 Then EnsureHeaderCol = 1
        ws.Cells(1, EnsureHeaderCol).value = header
    Else
        EnsureHeaderCol = f.Column
    End If
End Function

' 見出しの列を探す（無ければ 0）
Private Function FindHeaderCol(ws As Worksheet, header As String) As Long
    Dim f As Range
    Set f = ws.rows(1).Find(What:=header, LookAt:=xlWhole)
    If f Is Nothing Then FindHeaderCol = 0 Else FindHeaderCol = f.Column
End Function

' 汎用：テキスト値を取得（TextBox/ComboBox/Labelなどに対応）
Private Function GetCtlTextGeneric(owner As Object, ctlName As String) As String
    Dim c As Object
    Set c = FindCtlDeep(owner, ctlName)
    If c Is Nothing Then Exit Function
    
    On Error Resume Next
    GetCtlTextGeneric = CStr(c.value)
End Function

' 汎用：コンボを安全にセット（リストにある時だけ選択）
Private Sub SetComboSafe_Basic(owner As Object, ctlName As String, ByVal v As Variant)
    Dim cb As MSForms.ComboBox
    Dim s As String, i As Long, hit As Long
    s = CStr(v)
    Set cb = FindCtlDeep(owner, ctlName)
    If cb Is Nothing Then Exit Sub
    hit = -1
    For i = 0 To cb.ListCount - 1
        If CStr(cb.List(i)) = s Then hit = i: Exit For
    Next
    If hit >= 0 Then cb.ListIndex = hit Else cb.ListIndex = -1
End Sub
' --- 保存 ---
Public Sub SaveBasicInfoToSheet_FromMe(ws As Worksheet, r As Long, owner As Object)
    
    Debug.Print "[Basic] Enter_SaveBasicInfo | ws=" & ws.name & " | r=" & r

    
    '--- 単一値のマッピング（最後の要素に _ を付けない） ---
    Dim map As Variant
map = Array( _
    Array("評価日", "txtEDate"), _
    Array("年齢", "txtAge"), _
    Array("性別", "cboSex"), _
    Array("氏名", "txtName"), _
    Array("評価者", "txtEvaluator"), _
    Array("発症日", "txtOnset"), _
    Array("患者Needs", "txtNeedsPt"), _
    Array("家族Needs", "txtNeedsFam"), _
    Array("生活状況", "txtLiving"), _
    Array("主診断", "txtDx"), _
    Array("要介護度", "cboCare"), _
    Array("障害高齢者の日常生活自立度", "cboElder"), _
    Array("認知症高齢者の日常生活自立度", "cboDementia") _
    )


    '--- 既存のループ：単一値を書き込み ---
    Dim i As Long, head As String, ctl As String, c As Long, v As String
    For i = LBound(map) To UBound(map)
        head = CStr(map(i)(0)):  ctl = CStr(map(i)(1))
        v = GetCtlTextGeneric(owner, ctl)
        If Len(v) > 0 Then
            c = FindColByHeaderExact(ws, head): If c = 0 Then c = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1: ws.Cells(1, c).value = head
            ws.Cells(r, c).value = v
            Debug.Print "[BASIC][SAVE]", head, "->", v
        End If
    Next i

    '--- ここから追記：チェック群のCSV保存（補助具／リスク）※ループの“後ろ” ---
    Dim s As String
    c = EnsureHeader(ws, "補助具")
s = SerializeChecks(owner, "Frame33", True)
Debug.Print "[BASIC][SAVE] 補助具 ->", s, " @col=", c
ws.Cells(r, c).value = s

   c = EnsureHeader(ws, "リスク")
s = SerializeChecks(owner, "Frame34", False)
Debug.Print "[BASIC][SAVE] リスク ->", s, " @col=", c
ws.Cells(r, c).value = s


    '--- ここから追記：ID 自動採番（空のときのみ付与） ---
    Dim cID As Long: cID = EnsureHeader(ws, "ID")

    If LenB(ws.Cells(r, cID).value) = 0 Then
        ws.Cells(r, cID).value = NextID(ws, cID)
        Debug.Print "[BASIC][SAVE] AutoID ->"; ws.Cells(r, cID).value
    End If
    
    
    
    Debug.Print "[Basic.RowSum] r=" & r & " | Used=" & WorksheetFunction.CountA(ws.rows(r))

    
End Sub




' --- 読込 ---
Public Sub LoadBasicInfoFromSheet_FromMe(ws As Worksheet, r As Long, owner As Object)
    '--- 単一値のマッピング ---
    Dim map As Variant
    map = Array( _
        Array("評価日", "txtEDate"), _
        Array("年齢", "txtAge"), _
        Array("性別", "cboSex"), _
        Array("氏名", "txtName"), _
        Array("評価者", "txtEvaluator"), _
        Array("発症日", "txtOnset"), _
        Array("患者Needs", "txtNeedsPt"), _
        Array("家族Needs", "txtNeedsFam"), _
        Array("生活状況", "txtLiving"), _
        Array("主診断", "txtDx"), _
        Array("要介護度", "cboCare"), _
        Array("障害高齢者の日常生活自立度", "cboElder"), _
        Array("認知症高齢者の日常生活自立度", "cboDementia") _
    )

    '--- 単一値をフォームへ読込 ---
    Dim i As Long, head As String, ctl As String, c As Long, v As Variant
    For i = LBound(map) To UBound(map)
        head = CStr(map(i)(0))
        ctl = CStr(map(i)(1))

        c = FindHeaderCol(ws, head)
        If c > 0 Then
            v = ws.Cells(r, c).value
            If left$(ctl, 3) = "cbo" Then
                SetComboSafely owner, ctl, CStr(v)
            Else
                Dim o As Object: Set o = FindCtlDeep(owner, ctl)
                If Not o Is Nothing Then o.value = v
            End If
            
        End If
    Next i

    '--- チェック群の復元（補助具／リスク） ---
    Dim csv As String

    ' 補助具
c = FindHeaderCol(ws, "補助具")
If c > 0 Then
    csv = CStr(ws.Cells(r, c).value)
    DeserializeChecks owner, "Frame33", csv, True
End If

' リスク
c = FindHeaderCol(ws, "リスク")
If c > 0 Then
    csv = CStr(ws.Cells(r, c).value)
    DeserializeChecks owner, "Frame34", csv, False
End If


If GetBool(owner, "chkLoadParalysis", True) Then Call IO_SafeRunLoad("LoadParalysisFromSheet", ws, r, owner)
If GetBool(owner, "chkLoadROM", True) Then Call IO_SafeRunLoad("LoadROMFromSheet", ws, r, owner)
If GetBool(owner, "chkLoadPosture", True) Then Call IO_SafeRunLoad("LoadPostureFromSheet", ws, r, owner)

Call MMT.LoadMMTFromSheet(ws, r, owner)



End Sub


' EvalDataシート取得
Public Function GetEvalDataSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("EvalData")
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise 5, , "EvalData シートがありません。"
    Set GetEvalDataSheet = ws
End Function

' 見出しから列番号（完全一致）
Public Function FindColByHeaderExact(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, c).value)), headerName, vbTextCompare) = 0 Then
            FindColByHeaderExact = c
            Exit Function
        End If
    Next c
End Function

' ID行を検索（無ければ末尾に作成してIDを入れる）
Public Function GetOrCreateRowByID(ByVal ws As Worksheet, ByVal idVal As String) As Long
    Dim idCol As Long: idCol = FindColByHeaderExact(ws, "Basic.ID")
    If idCol = 0 Then
        ' 旧来の命名ならここで作る
        idCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, idCol).value = "Basic.ID"
    End If
    If Len(idVal) = 0 Then Err.Raise 5, , "IDが空です。"

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, idCol).End(xlUp).row
    Dim r As Long
    For r = 2 To lastRow
        If CStr(ws.Cells(r, idCol).value) = idVal Then
            GetOrCreateRowByID = r
            Exit Function
        End If
    Next r
    ' 無ければ新規行
    r = lastRow + 1
    ws.Cells(r, idCol).value = idVal
    GetOrCreateRowByID = r
End Function





' ラベル「ID」の右にある TextBox から値を取得（コントロール名に依存しない）
Public Function GetID_FromBasicInfo(ByVal owner As Object) As String
    Dim frm As MSForms.Frame
    Set frm = GetBasicInfoFrame(owner)
    If frm Is Nothing Then Exit Function
    GetID_FromBasicInfo = GetTextByLabelInFrame(frm, "ID")
End Function

'================ Basic情報の共通ヘルパ ==================

Public Function GetBasicInfoFrame(ByVal owner As Object) As Object
    Dim f As MSForms.Frame
    Set f = FindFrameByCaptionDeep_(owner, "基本情報")
    If Not f Is Nothing Then
        Set GetBasicInfoFrame = f
    Else
        Set GetBasicInfoFrame = owner   ' フォールバック：直接オーナーを渡せるように
    End If
End Function

Public Function GetTextByLabelInFrame(ByVal frm As Object, ByVal labelCaption As String) As String
    ' null / 非Frame でも安全に抜ける
    If frm Is Nothing Then Exit Function
    On Error Resume Next
    Dim HasControls As Boolean
    HasControls = Not (frm.Controls Is Nothing)
    On Error GoTo 0
    If Not HasControls Then Exit Function

    ' --- 以下は今のロジックそのまま ---
    Dim lb As Object, ctl As Object
    For Each ctl In frm.Controls
        If TypeName(ctl) = "Label" Then
            If InStr(1, CStr(ctl.caption), labelCaption, vbTextCompare) > 0 Then
                Set lb = ctl: Exit For
            End If
        End If
    Next ctl
    If lb Is Nothing Then Exit Function

    Dim best As Object, bestScore As Double
    bestScore = 1E+20
    For Each ctl In frm.Controls
        If TypeName(ctl) = "TextBox" Then
            Dim dy As Double: dy = Abs((ctl.Top + ctl.Height / 2) - (lb.Top + lb.Height / 2))
            If dy <= lb.Height Then
                Dim dx As Double: dx = ctl.left - lb.left
                If dx > -5 Then
                    Dim sc As Double: sc = dy * 10 + Abs(dx)
                    If sc < bestScore Then Set best = ctl: bestScore = sc
                End If
            End If
        End If
    Next ctl
    If Not best Is Nothing Then GetTextByLabelInFrame = CStr(best.Text)
End Function


' Frame を Caption 部分一致で深さ優先探索（UserForm / Frame / MultiPage 対応）
Public Function FindFrameByCaptionDeep_(ByVal owner As Object, ByVal captionLike As String) As MSForms.Frame
    Set FindFrameByCaptionDeep_ = FindFrameByCaptionDeep_Walk(owner, captionLike)
End Function

Private Function FindFrameByCaptionDeep_Walk(ByVal container As Object, ByVal captionLike As String) As MSForms.Frame
    On Error Resume Next

    If TypeName(container) = "MultiPage" Then
        Dim pg As Object
        For Each pg In container.Pages
            Set FindFrameByCaptionDeep_Walk = FindFrameByCaptionDeep_Walk(pg, captionLike)
            If Not FindFrameByCaptionDeep_Walk Is Nothing Then Exit Function
        Next pg
    End If

    Dim tmp As Object: Set tmp = container.Controls
    If Err.Number <> 0 Then Err.Clear: Exit Function

    Dim ctl As Object
    For Each ctl In container.Controls
        Select Case TypeName(ctl)
            Case "Frame"
                If InStr(1, CStr(ctl.caption), captionLike, vbTextCompare) > 0 Then
                    Set FindFrameByCaptionDeep_Walk = ctl: Exit Function
                End If
                Set FindFrameByCaptionDeep_Walk = FindFrameByCaptionDeep_Walk(ctl, captionLike)
                If Not FindFrameByCaptionDeep_Walk Is Nothing Then Exit Function

            Case "MultiPage"
                Set FindFrameByCaptionDeep_Walk = FindFrameByCaptionDeep_Walk(ctl, captionLike)
                If Not FindFrameByCaptionDeep_Walk Is Nothing Then Exit Function

            Case Else
                Err.Clear
                Set tmp = ctl.Controls
                If Err.Number = 0 Then
                    Set FindFrameByCaptionDeep_Walk = FindFrameByCaptionDeep_Walk(ctl, captionLike)
                    If Not FindFrameByCaptionDeep_Walk Is Nothing Then Exit Function
                Else
                    Err.Clear
                End If
        End Select
    Next ctl
End Function
'================ ここまで貼る ==================









' ==== BasicInfo の列名を Basic.* に統一し、不足は作る（安全マージ付き） ====
Public Sub EnsureHeaderCol_BasicInfo(ByVal ws As Worksheet)
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1 ' TextCompare

    ' --- 単項目（主にテキスト/コンボ） ---
    d("BasicInfo_ID") = "Basic.ID":                  d("ID") = "Basic.ID": d("Pid") = "Basic.ID"
    d("BasicInfo_氏名") = "Basic.Name":              d("氏名") = "Basic.Name": d("Name") = "Basic.Name"
    d("BasicInfo_評価日") = "Basic.EvalDate":        d("評価日") = "Basic.EvalDate": d("EvalDate") = "Basic.EvalDate"
    d("BasicInfo_評価者") = "Basic.Evaluator":       d("評価者") = "Basic.Evaluator"
    d("BasicInfo_年齢") = "Basic.Age":               d("年齢") = "Basic.Age": d("Age") = "Basic.Age"
    d("BasicInfo_性別") = "Basic.Sex":               d("性別") = "Basic.Sex": d("Sex") = "Basic.Sex"
    d("BasicInfo_主診断") = "Basic.PrimaryDx":       d("主診断") = "Basic.PrimaryDx": d("主病名") = "Basic.PrimaryDx"
    d("BasicInfo_発症日") = "Basic.OnsetDate":       d("発症日") = "Basic.OnsetDate"
    d("BasicInfo_要介護度") = "Basic.CareLevel":     d("要介護度") = "Basic.CareLevel"
    d("BasicInfo_認知症自立度") = "Basic.DementiaADL"
    d("BasicInfo_認知症高齢者の日常生活自立度") = "Basic.DementiaADL"
    d("認知症高齢者の日常生活自立度") = "Basic.DementiaADL"
    d("BasicInfo_生活状況") = "Basic.LifeStatus":    d("生活状況") = "Basic.LifeStatus"
    d("BasicInfo_患者Needs") = "Basic.Needs.Patient": d("患者Needs") = "Basic.Needs.Patient"
    d("BasicInfo_家族Needs") = "Basic.Needs.Family":  d("家族Needs") = "Basic.Needs.Family"

    ' --- 補助具（チェック）→ Basic.Aids.* へ ---
    AddAlias d, "BasicInfo_補助具_杖", "Basic.Aids.杖"
    AddAlias d, "BasicInfo_補助具_歩行器", "Basic.Aids.歩行器"
    AddAlias d, "BasicInfo_補助具_短下肢装具", "Basic.Aids.短下肢装具"
    AddAlias d, "BasicInfo_補助具_手すり", "Basic.Aids.手すり"
    AddAlias d, "BasicInfo_補助具_シルバーカー", "Basic.Aids.シルバーカー"
    AddAlias d, "BasicInfo_補助具_車いす", "Basic.Aids.車いす": AddAlias d, "BasicInfo_補助具_車椅子", "Basic.Aids.車いす"
    AddAlias d, "BasicInfo_補助具_介助ベルト", "Basic.Aids.介助ベルト"
    AddAlias d, "BasicInfo_補助具_スロープ", "Basic.Aids.スロープ"

    ' --- リスク（チェック）→ Basic.Risk.* へ ---
    AddAlias d, "BasicInfo_リスク_転倒", "Basic.Risk.転倒"
    AddAlias d, "BasicInfo_リスク_窒息", "Basic.Risk.窒息"
    AddAlias d, "BasicInfo_リスク_低栄養", "Basic.Risk.低栄養"
    AddAlias d, "BasicInfo_リスク_せん妄", "Basic.Risk.せん妄"
    AddAlias d, "BasicInfo_リスク_誤嚥", "Basic.Risk.誤嚥"
    AddAlias d, "BasicInfo_リスク_褥瘡", "Basic.Risk.褥瘡"
    AddAlias d, "BasicInfo_リスク_ADL低下", "Basic.Risk.ADL低下"

    ' 1) 既存ヘッダをマージ改名
    ApplyAliasesMerge_Basic ws, d

    ' 2) 最低限必要な列がなければ追加（Save/Loadの対象を漏れなく）
    Dim need As Variant, mustHave As Variant
    mustHave = Array( _
        "Basic.ID", "Basic.Name", "Basic.EvalDate", "Basic.Evaluator", _
        "Basic.Age", "Basic.Sex", "Basic.PrimaryDx", "Basic.OnsetDate", _
        "Basic.CareLevel", "Basic.DementiaADL", "Basic.LifeStatus", _
        "Basic.Needs.Patient", "Basic.Needs.Family" _
    )
    For Each need In mustHave
        EnsureHeaderExists ws, CStr(need)
    Next need
End Sub

' === ヘルパー ===
Private Sub AddAlias(ByVal d As Object, ByVal src As String, ByVal dst As String)
    d(src) = dst
End Sub

' エイリアス改名（衝突時はマージして旧列を削除）
Private Sub ApplyAliasesMerge_Basic(ByVal ws As Worksheet, ByVal d As Object)
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim j As Long
    For j = lastCol To 1 Step -1
        Dim h As String: h = Trim$(CStr(ws.Cells(1, j).value))
        If Len(h) = 0 Then GoTo NextJ
        If d.Exists(h) Then
            Dim dst As String: dst = CStr(d(h))
            Dim dstCol As Long: dstCol = modSchema.FindColByHeaderExact(ws, dst)
            If dstCol > 0 And dstCol <> j Then
                ' マージ（空欄だけ埋める）
                Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, j).End(xlUp).row
                Dim r As Long
                For r = 2 To lastRow
                    If Len(ws.Cells(r, dstCol).value) = 0 And Len(ws.Cells(r, j).value) > 0 Then
                        ws.Cells(r, dstCol).value = ws.Cells(r, j).value
                    End If
                Next r
                ws.Columns(j).Delete
            Else
                ws.Cells(1, j).value = dst
            End If
        End If
NextJ:
    Next j
End Sub

Private Sub EnsureHeaderExists(ByVal ws As Worksheet, ByVal hdr As String)
    If modSchema.FindColByHeaderExact(ws, hdr) = 0 Then
        Dim lc As Long: lc = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        ws.Cells(1, lc + 1).value = hdr
    End If
End Sub










' EvalDataのID行を見つける（無ければ作る）
' 既存スキーマのどちらにも対応：Basic.ID / BasicInfo_ID
Public Function GetOrCreateRowByID_Basic(ByVal ws As Worksheet, ByVal idVal As String) As Long
    If Len(idVal) = 0 Then Err.Raise 5, , "IDが空です。"

    Dim idCol As Long
    idCol = FindColByHeaderExact(ws, "Basic.ID")
    If idCol = 0 Then idCol = FindColByHeaderExact(ws, "BasicInfo_ID")
    If idCol = 0 Then
        ' 無ければ Basic.ID を作る（既存に合わせてOK・後でスキーマ統一可）
        idCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, idCol).value = "Basic.ID"
    End If

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, idCol).End(xlUp).row
    Dim r As Long
    For r = 2 To lastRow
        If CStr(ws.Cells(r, idCol).value) = idVal Then GetOrCreateRowByID_Basic = r: Exit Function
    Next r

    r = lastRow + 1
    ws.Cells(r, idCol).value = idVal
    GetOrCreateRowByID_Basic = r
End Function











'--- コンボボックスに安全に値を反映（一覧に無い値なら未選択にする） ---
Private Sub SetComboSafely(owner As Object, ctlName As String, ByVal v As Variant)
    Dim cb As Object  ' MSForms.ComboBox を late binding で扱う
    Dim i As Long, hit As Long
    Dim s As String

    On Error Resume Next
    Set cb = FindCtlDeep(owner, ctlName)
    On Error GoTo 0
    If cb Is Nothing Then Exit Sub

    s = CStr(v)
    hit = -1
    For i = 0 To cb.ListCount - 1
        If CStr(cb.List(i)) = s Then
            hit = i
            Exit For
        End If
    Next

    If hit >= 0 Then
        cb.ListIndex = hit               ' 一致が見つかったら選択
    Else
        cb.ListIndex = -1                ' 見つからなければ未選択に（DropDownListでも安全）
        ' ※DropDownListの場合、cb.Text には入れません
    End If
End Sub




Sub Dump_Basic_ByID()
    Dim ws As Worksheet: Set ws = modSchema.GetEvalDataSheet()
    Dim idVal As String: idVal = GetID_FromBasicInfo(frmEval)
    Dim idCol As Long: idCol = modSchema.FindColByHeaderExact(ws, "Basic.ID")
    If idCol = 0 Then Debug.Print "Basic.ID 列なし": Exit Sub
    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, idCol).End(xlUp).row
    Dim r As Long, hit As Long
    For r = 2 To lastRow
        If CStr(ws.Cells(r, idCol).value) = idVal Then hit = r: Exit For
    Next r
    If hit = 0 Then Debug.Print "ID行なし": Exit Sub

    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long, h As String, v As String
    Debug.Print "---- Basic.* values row=" & hit & " ----"
    For c = 1 To lastCol
        h = CStr(ws.Cells(1, c).value)
        If left$(h, 6) = "Basic." Then
            v = CStr(ws.Cells(hit, c).value)
            If Len(v) > 0 Then Debug.Print h & " = " & v
        End If
    Next c
    Debug.Print "-------------------------------"
End Sub






Private Function FindControlDeep(ByVal parent As Object, ByVal targetName As String) As Object
    Dim c As Object, hit As Object

    ' 1) 自分自身が一致なら即返す
    On Error Resume Next
    If Not parent Is Nothing Then
        If parent.name = targetName Then Set FindControlDeep = parent: Exit Function
    End If
    On Error GoTo 0

    ' 2) MultiPage は Pages を走査
    If TypeName(parent) = "MultiPage" Then
        Dim pg As Object
        For Each pg In parent.Pages
            Set hit = FindControlDeep(pg, targetName)
            If Not hit Is Nothing Then Set FindControlDeep = hit: Exit Function
        Next pg
        Exit Function
    End If

    ' 3) 直下に同名があれば取得（存在しない型でも例外にしない）
    On Error Resume Next
    Set hit = parent.Controls(targetName)
    On Error GoTo 0
    If Not hit Is Nothing Then Set FindControlDeep = hit: Exit Function

    ' 4) 子コントロールを再帰走査（Controls を持たない型はスキップ）
    On Error Resume Next
    For Each c In parent.Controls
        Err.Clear
        Set hit = FindControlDeep(c, targetName)
        If Not hit Is Nothing Then Set FindControlDeep = hit: Exit Function
    Next c
    On Error GoTo 0
End Function


' 代表キャプションから親フレームを推定
Private Function FindGroupByAnyCaption(frm As Object, captions As Variant) As Object
    Dim CONT As Object, c As Object, cap As Variant
    For Each CONT In frm.Controls
        On Error Resume Next
        ' コンテナ（Frame/Pageなど）だけ調べる
        If Not CONT.Controls Is Nothing Then
            For Each c In CONT.Controls
                If TypeName(c) = "CheckBox" Then
                    For Each cap In captions
                        If Trim$(c.caption) = CStr(cap) Then
                            Set FindGroupByAnyCaption = CONT
                            Exit Function
                        End If
                    Next
                End If
            Next
        End If
    Next
End Function

' 名前→無ければ代表キャプションで補助具/リスクのフレームを取得
Private Function ResolveGroup(frm As Object, targetName As String, isAids As Boolean) As Object
    ' 1) 名前で探す（自前のFindControlDeepを使う）
    Set ResolveGroup = frm.Controls(targetName)
    If Not ResolveGroup Is Nothing Then Exit Function

    ' 2) キャプションから推定
    Dim seeds As Variant
    If isAids Then
        seeds = Array("杖", "歩行器", "シルバーカー", "車いす", "介助ベルト", "スロープ", "経下肢装具", "手すり")
    Else
        seeds = Array("転倒", "誤嚥", "褥瘡", "失禁", "低栄養", "せん妄", "徘徊", "ADL低下")
    End If
    Set ResolveGroup = FindGroupByAnyCaption(frm, seeds)
End Function

' CSV化（Captionをキー）：targetNameが無くても代表キャプションで検出
Public Function SerializeChecks(frm As Object, targetName As String, Optional isAids As Boolean = True) As String
    Dim grp As Object: Set grp = ResolveGroup(frm, targetName, isAids)
    If grp Is Nothing Then Exit Function

    Dim s As String, c As Object
    For Each c In grp.Controls
        If TypeName(c) = "CheckBox" Then
            If c.value = True Then
                If LenB(s) > 0 Then s = s & ","
                s = s & Trim$(c.caption)
            End If
        End If
    Next
    SerializeChecks = s
End Function

' CSV → チェック復元
Public Sub DeserializeChecks(frm As Object, targetName As String, ByVal csv As String, Optional isAids As Boolean = True)
    Dim grp As Object: Set grp = ResolveGroup(frm, targetName, isAids)
    If grp Is Nothing Then Exit Sub

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim p As Variant
    If Len(Trim$(csv)) > 0 Then
        For Each p In Split(csv, ",")
            dict(Trim$(CStr(p))) = True
        Next
    End If

    Dim c As Object
    For Each c In grp.Controls
        If TypeName(c) = "CheckBox" Then
            c.value = dict.Exists(Trim$(c.caption))
        End If
    Next
End Sub

' IDの最大値+1
Public Function NextID(ws As Worksheet, ByVal cID As Long) As Long
    Dim last As Long: last = ws.Cells(ws.rows.Count, cID).End(xlUp).row
    If last < 2 Then NextID = 1: Exit Function
    On Error Resume Next
    NextID = WorksheetFunction.Max(ws.Range(ws.Cells(2, cID), ws.Cells(last, cID))) + 1
    If Err.Number <> 0 Then NextID = 1: Err.Clear
    On Error GoTo 0
End Function


Private Function GetBool(owner As Object, ctlName As String, Optional defaultValue As Boolean = True) As Boolean
    On Error Resume Next
    GetBool = CBool(owner.Controls(ctlName).value)
    If Err.Number <> 0 Then GetBool = defaultValue
    On Error GoTo 0
End Function




'=== Compat: SENSE_IO を IO_Sensory にミラー（行 r のみ） ===
Private Sub Mirror_SensoryIO(ws As Worksheet, ByVal r As Long)
    Dim cSrc As Variant, cDst As Long
    cSrc = Application.Match("SENSE_IO", ws.rows(1), 0)
    If IsError(cSrc) Then Exit Sub

    ' 宛先ヘッダ IO_Sensory を確保
    Dim m As Variant, lastCol As Long
    m = Application.Match("IO_Sensory", ws.rows(1), 0)
    If IsError(m) Then
        lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If lastCol < 1 Then lastCol = 1
        ws.Cells(1, lastCol + 1).value = "IO_Sensory"
        cDst = lastCol + 1
    Else
        cDst = CLng(m)
    End If

    ws.Cells(r, cDst).Value2 = CStr(ws.Cells(r, CLng(cSrc)).value)
End Sub





Public Sub Debug_IO_Sensory_ADL_Snapshot(ByVal ws As Worksheet, ByVal r As Long)
#If APP_DEBUG Then
    Dim s As String

    s = ReadStr_Compat("IO_Sensory", r, ws)
    Debug.Print "[SENSE][IO]", _
                "row=" & r, _
                "| len=" & Len(s), _
                "| head=" & left$(s, 200)

    s = ReadStr_Compat("IO_ADL", r, ws)
    Debug.Print "[ADL][IO]", _
                "row=" & r, _
                "| len=" & Len(s), _
                "| head=" & left$(s, 200)
#End If
End Sub



Public Sub Debug_Sensory_ADL_Raw(ByVal ws As Worksheet, ByVal r As Long)
    Dim cSense As Variant, cADL As Variant, cIOSense As Variant
    Dim lastCol As Long

    cSense = Application.Match("SENSE_IO", ws.rows(1), 0)
    cADL = Application.Match("IO_ADL", ws.rows(1), 0)
    cIOSense = Application.Match("IO_Sensory", ws.rows(1), 0)

    Debug.Print "=== [RAW SENSE/ADL] row=" & r & " ==="

    If Not IsError(cSense) Then
        Debug.Print "SENSE_IO(col" & cSense & ") =", ws.Cells(r, cSense).Text
    Else
        Debug.Print "SENSE_IO: <no header>"
    End If

    If Not IsError(cADL) Then
        Debug.Print "IO_ADL(col" & cADL & ") =", ws.Cells(r, cADL).Text
    Else
        Debug.Print "IO_ADL: <no header>"
    End If

    If Not IsError(cIOSense) Then
        Debug.Print "IO_Sensory(col" & cIOSense & ") =", ws.Cells(r, cIOSense).Text
    Else
        Debug.Print "IO_Sensory: <no header>"
    End If

    ' 近傍確認（構造見る用）
    Debug.Print "SENSE近傍(146-155)=", Join(Application.Transpose(Application.Transpose(ws.Range(ws.Cells(r, 146), ws.Cells(r, 155)).value)), " | ")
    Debug.Print "ADL近傍  (156-165)=", Join(Application.Transpose(Application.Transpose(ws.Range(ws.Cells(r, 156), ws.Cells(r, 165)).value)), " | ")

    Debug.Print "=== [/RAW SENSE/ADL] ==="
End Sub



Public Sub Test_APP_DEBUG()
#If APP_DEBUG Then
    Debug.Print "APP_DEBUG = TRUE"
#Else
    Debug.Print "APP_DEBUG = FALSE (or not defined)"
#End If
End Sub



Public Sub Debug_Cols_146_165_Headers(ByVal ws As Worksheet)
    Dim c As Long
    Debug.Print "=== [HEADERS 146-165] ==="
    For c = 146 To 165
        Debug.Print c, ws.Cells(1, c).value
    Next c
    Debug.Print "=== [/HEADERS] ==="
End Sub



Public Sub Debug_Find_IO_Sense_ADL_Sample(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim r As Long
    Dim sSense As String
    Dim sADL As String

    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row

    For r = 2 To lastRow
        sSense = Trim$(ws.Cells(r, 152).value) 'SENSE_IO
        sADL = Trim$(ws.Cells(r, 159).value)   'IO_ADL

        If Len(sSense) > 0 Or Len(sADL) > 0 Then
            Debug.Print "=== [Found IO Sample] row=" & r & " ==="
            Debug.Print "SENSE_IO:", left$(sSense, 200)
            Debug.Print "IO_ADL:", left$(sADL, 200)
            Exit For
        End If
    Next r

    If r > lastRow Then
        Debug.Print "=== [No SENSE_IO / IO_ADL found] ==="
    End If
End Sub



Public Sub Debug_ListROMHeaders()
    Dim ws As Worksheet
    Dim c As Long
    Dim firstCol As Long, lastCol As Long

    Set ws = ThisWorkbook.Worksheets("EvalData")

    ' ROM系が並んでいる想定レンジだけを見る（必要なら後で微調整）
    firstCol = 150
    lastCol = 260

    Debug.Print "=== [ROM_* HEADERS 150-260] ==="
    For c = firstCol To lastCol
        If LCase$(left$(CStr(ws.Cells(1, c).value), 4)) = "rom_" Then
            Debug.Print c, ws.Cells(1, c).value
        End If
    Next c
    Debug.Print "=== [/ROM_* HEADERS] ==="
End Sub



Public Sub Debug_ROMRow_Values(ByVal r As Long)
    Dim ws As Worksheet
    Dim lastCol As Long
    Dim c As Long
    Dim h As String, v As String
    Dim hit As Long

    Set ws = ThisWorkbook.Worksheets("EvalData")
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Debug.Print "=== [ROM VALUES row=" & r & "] ==="
    For c = 1 To lastCol
        h = CStr(ws.Cells(1, c).value)
        If LCase$(left$(h, 4)) = "rom_" Then
            v = CStr(ws.Cells(r, c).value)
            If Len(v) > 0 Then
                Debug.Print c, h, v
                hit = hit + 1
                If hit >= 40 Then Exit For   ' ログ暴発防止
            End If
        End If
    Next c

    If hit = 0 Then
        Debug.Print "(no ROM_* values found)"
    End If
    Debug.Print "=== [/ROM VALUES] ==="
End Sub



Public Sub Debug_Find_IO_ROM_Header()
    Dim ws As Worksheet
    Dim lastCol As Long
    Dim c As Long
    Dim h As String

    Set ws = ThisWorkbook.Worksheets("EvalData")
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Debug.Print "=== [FIND IO_ROM HEADER] ==="
    For c = 1 To lastCol
        h = CStr(ws.Cells(1, c).value)
        If InStr(1, h, "IO_ROM", vbTextCompare) > 0 Then
            Debug.Print c, "[" & h & "]"
        End If
    Next c
    Debug.Print "=== [/FIND IO_ROM HEADER] ==="
End Sub



Public Sub Debug_Find_ROM_SampleRow()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long, c As Long
    Dim h As String, v As String

    Set ws = ThisWorkbook.Worksheets("EvalData")
    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).row

    Debug.Print "=== [ROM SAMPLE ROW SEARCH] ==="
    For r = 2 To lastRow
        For c = 158 To 260
            h = CStr(ws.Cells(1, c).value)
            If LCase$(left$(h, 4)) = "rom_" Then
                v = CStr(ws.Cells(r, c).value)
                If Len(v) > 0 Then
                    Debug.Print "row=" & r & ", col=" & c & ", header=" & h
                    Debug.Print "=== [/ROM SAMPLE ROW SEARCH] ==="
                    Exit Sub
                End If
            End If
        Next c
    Next r

    Debug.Print "(no ROM_* values found in 158-260)"
    Debug.Print "=== [/ROM SAMPLE ROW SEARCH] ==="
End Sub



Public Sub Cleanup_ExtraROMColumns()
    Dim ws As Worksheet
    Dim lastCol As Long, c As Long
    Dim h As String

    Set ws = ThisWorkbook.Worksheets("EvalData")
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    ' 本来使うROMブロックより右側だけをゴミ候補とする（とりあえず300列以降）
    For c = lastCol To 261 Step -1
        h = CStr(ws.Cells(1, c).value)
        If LCase$(left$(h, 4)) = "rom_" Then
            Debug.Print "[CLEANUP] delete col " & c & " (" & h & ")"
            ws.Columns(c).Delete
        End If
    Next c
End Sub




Public Function Build_TestEval_IO(owner As Object) As String
    Dim s As String
    Dim v10 As String
    Dim vTUG As String
    Dim v5x As String
    Dim vSemi As String
    Dim vGripR As String
    Dim vGripL As String

    With owner
        v10 = Trim$(.txtTenMWalk.value)
        vTUG = Trim$(.txtTUG.value)
        v5x = Trim$(.txtFiveSts.value)   ' ※コントロール名が違う場合はここだけ調整
        vSemi = Trim$(.txtSemi.value)
        vGripR = Trim$(.txtGripR.value)
        vGripL = Trim$(.txtGripL.value)
    End With

    s = "Test_10MWalk_sec=" & v10
    s = s & "|Test_TUG_sec=" & vTUG
    s = s & "|Test_Grip_R_kg=" & vGripR
    s = s & "|Test_Grip_L_kg=" & vGripL
    s = s & "|Test_5xSitStand_sec=" & v5x
    s = s & "|Test_SemiTandem_sec=" & vSemi

    Build_TestEval_IO = s
End Function





Public Sub Save_TestEvalToSheet(ByVal ws As Worksheet, ByVal r As Long, ByVal owner As Object)
    Dim c As Long
    Dim s As String

    If ws Is Nothing Then Exit Sub
    If r < 2 Then r = 2

    ' IO_TestEval 用の列を確保
    c = EnsureHeader(ws, "IO_TestEval")

    ' フォーム上の値から IO 文字列を生成（今は空のままでもOK）
    s = Build_TestEval_IO(owner)

        ' 指定行に上書き保存
    ws.Cells(r, c).Value2 = CStr(s)
#If APP_DEBUG Then
    Debug.Print "[TestEval.Save@Row] Row=" & r & " Col=" & c & " | Len=" & Len(s)
#End If
End Sub




Public Sub Load_TestEvalFromSheet(ws As Worksheet, ByVal r As Long, ByVal owner As Object)
      Dim s As String
    s = ReadStr_Compat("IO_TestEval", r, ws)
#If APP_DEBUG Then
    Debug.Print "[TESTEVAL.s] "; s
#End If
    If Len(s) > 0 Then s = Replace(s, "=", ": ")

    
    owner.txtTenMWalk.value = IO_GetVal(s, "Test_10MWalk_sec")
    owner.txtTUG.value = IO_GetVal(s, "Test_TUG_sec")
    owner.txtFiveSts.value = IO_GetVal(s, "Test_5xSitStand_sec")
    owner.txtGripR.value = IO_GetVal(s, "Test_Grip_R_kg")
    owner.txtGripL.value = IO_GetVal(s, "Test_Grip_L_kg")
    owner.txtSemi.value = IO_GetVal(s, "Test_SemiTandem_sec")

    ' TODO: ここから下は後で実装（今は触らない）
    ' IO_TestEval を分解して
    ' owner（frmEval）の txtTenMWalk / txtTUG / txtFiveSts /
    ' txtGripR / txtGripL / txtSemi に流し込む
    
    Debug.Print "[TESTEVAL.ctrl]", owner.txtTenMWalk.value, owner.txtTUG.value, owner.txtFiveSts.value, owner.txtGripR.value, owner.txtGripL.value, owner.txtSemi.value
End Sub

