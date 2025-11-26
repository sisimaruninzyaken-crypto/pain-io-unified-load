VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmEval 
   Caption         =   "評価フォーム"
   ClientHeight    =   8568.001
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   17124
   OleObjectBlob   =   "frmEval.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmEval"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'=== frmEval ヘッダ：共通で使う変数 ===
Private mp As MSForms.MultiPage            ' ルート MultiPage
Private mpWalk As MSForms.MultiPage        ' 歩行評価タブ内のサブ MultiPage  ← これが今回の追加
Private hostBasic As MSForms.Frame, hostPost As MSForms.Frame, hostMove As MSForms.Frame
Private hostTests As MSForms.Frame, hostWalk As MSForms.Frame, hostCog As MSForms.Frame
Private WithEvents btnLoadPrevCtl As MSForms.CommandButton
Attribute btnLoadPrevCtl.VB_VarHelpID = -1
Private WithEvents btnSaveCtl     As MSForms.CommandButton
Attribute btnSaveCtl.VB_VarHelpID = -1
Private WithEvents btnCloseCtl    As MSForms.CommandButton
Attribute btnCloseCtl.VB_VarHelpID = -1
Private Const ADL_TOP_OFFSET As Long = -30
Private ImeHooks As Collection
Private MPHs As Collection
Private builtPosture As Boolean
Private Const CAP_POSTURE_PAGE As String = "身体機能＋起居動作"
Private Const POSTURE_TAG_PREFIX As String = "POSTURE|"
Private Const POSTURE_COLS As Long = 2
Private mStyleDone As Boolean
Private mMPHooks  As Collection
Private mTxtHooks As Collection
Private mHooked As Boolean
Private mLayoutDone As Boolean
Private mPainBuilt As Boolean
Private mPainLayoutDone As Boolean

' 既存の「シートへ保存」「前回の値を読み込む」にフックする
Private WithEvents btnHdrSave     As MSForms.CommandButton
Attribute btnHdrSave.VB_VarHelpID = -1
Private WithEvents btnHdrLoadPrev As MSForms.CommandButton
Attribute btnHdrLoadPrev.VB_VarHelpID = -1



Private fBasicRef As MSForms.Frame
Private nextTop As Single
' BIコンボのイベントフックを保持
Private BIHooks As Collection


' レイアウト用
Private FWIDTH As Single, COL_LX As Single, COL_RX As Single, LBLW As Single, pad As Single, rowH As Single

' === ウィンドウ制約（スクロール無し用の最小サイズ）===
Private Const MIN_W As Long = 720
Private Const MIN_H As Long = 520


Private WithEvents mVAS As MSForms.ScrollBar
Attribute mVAS.VB_VarHelpID = -1
Private WithEvents mBtnPainSum As MSForms.CommandButton
Attribute mBtnPainSum.VB_VarHelpID = -1
Private mPainTidyBusy As Boolean
#Const APP_DEBUG = 1





'--- 列解決の安全ラッパ（あれば ResolveColumnLocal、なければ見出し名で探す）---
Private Function RCol(ws As Worksheet, look As Object, ParamArray headers()) As Long
    Dim c As Long, i As Long
    On Error Resume Next
    c = ResolveColumnLocal(look, CStr(headers(LBound(headers))))  ' 存在しない環境でもOK
    On Error GoTo 0
    If c > 0 Then
        RCol = c
        Exit Function
    End If
    For i = LBound(headers) To UBound(headers)
        c = modEvalIOEntry.FindColByHeaderExact(ws, CStr(headers(i)))

        If c > 0 Then RCol = c: Exit Function
    Next i
End Function



' 既存コードで参照されるが未定義だったものを最小限だけ用意
Private Sub SetupLayout()
    ' ※数値は一般的な既定サイズ。UI見た目は変えない範囲で安全な値。
    FWIDTH = 800
    LBLW = 70
    COL_LX = 12
    COL_RX = 380
    pad = 6
    rowH = 24
End Sub

' 既存コードで Call されるが中身が不要な互換ダミー（No-op）
Private Sub BuildBliadlControls(ByVal mp As MSForms.MultiPage)
    ' no-op（互換用）
End Sub
Private Sub BuildBIPage(ByVal mpADL As MSForms.MultiPage)
    ' no-op（互換用）
End Sub
Private Sub BuildIADLPage(ByVal mpADL As MSForms.MultiPage)
    ' no-op（互換用）
End Sub

' 既存の保存処理で参照されるラッパー（見た目と挙動は変えない）
Private Function CtrlText(ByVal ctrlName As String) As String
    On Error Resume Next
    CtrlText = Trim$(Me.Controls(ctrlName).Text & "")
End Function
Private Sub SetCtrlText(ByVal ctrlName As String, ByVal v As String)
    On Error Resume Next
    Me.Controls(ctrlName).Text = v
End Sub

'=== ここから 画面作成ヘルパーの最小実装 =========================
Private Function CreateFrameP(parent As MSForms.Frame, title As String, _
                              Optional minHeight As Single = 120) As MSForms.Frame
    Dim f As MSForms.Frame
    Set f = parent.Controls.Add("Forms.Frame.1")
    With f
        .caption = title
        .left = 6
        .Top = nextTop
        .Width = parent.InsideWidth - 12
        .Height = minHeight
        .ScrollBars = fmScrollBarsNone
    End With
    nextTop = f.Top + f.Height + 6
    Set CreateFrameP = f
End Function

Private Sub ResizeFrameToContent(f As MSForms.Frame, contentBottom As Single)
    If contentBottom + 22 > f.Height Then f.Height = contentBottom + 22
    nextTop = f.Top + f.Height + 6
End Sub

Private Sub NL(ByRef y As Single, Optional ByVal rows As Long = 1)
    y = y + rows * 26
End Sub



' 既存呼び出し互換：caption → x → y → [w] → [name]
Function CreateLabel( _
    parent As MSForms.Frame, _
    ByVal caption As String, _
    ByVal X As Single, _
    ByVal y As Single, _
    Optional ByVal w As Single = 160, _
    Optional ByVal nm As String = "" _
) As MSForms.Label

    Dim lb As MSForms.Label
    If nm <> "" Then
        Set lb = parent.Controls.Add("Forms.Label.1", nm)
    Else
        Set lb = parent.Controls.Add("Forms.Label.1")
    End If

    With lb
        .caption = caption
        .left = X
        .Top = y
        .AutoSize = False
        .Width = w
    End With

    Set CreateLabel = lb
End Function



Function CreateLabelXY( _
    parent As MSForms.Frame, _
    ByVal X As Single, _
    ByVal y As Single, _
    Optional ByVal caption As String = "", _
    Optional ByVal nm As String = "", _
    Optional ByVal w As Single = 160 _
) As MSForms.Label
    Set CreateLabelXY = CreateLabel(parent, caption, X, y, w, nm)
End Function




Private Function CreateTextBox(parent As MSForms.Frame, X As Single, y As Single, _
                               w As Single, h As Single, multiline As Boolean, _
                               Optional name As String = "", Optional tag As String = "") As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = parent.Controls.Add("Forms.TextBox.1", IIf(name = "", vbNullString, name))
    With tb
        .left = X
        .Top = y
        .Width = w
        .Height = IIf(h > 0, h, 20)
        .multiline = multiline
        .EnterKeyBehavior = multiline
        .tag = tag
    End With
    Set CreateTextBox = tb
End Function

Private Function CreateCombo(parent As MSForms.Frame, X As Single, y As Single, _
                             w As Single, Optional name As String = "", Optional tag As String = "") As MSForms.ComboBox
    Dim cb As MSForms.ComboBox
    Set cb = parent.Controls.Add("Forms.ComboBox.1", IIf(name = "", vbNullString, name))
    With cb
        .left = X
        .Top = y
        .Width = w
        .Style = fmStyleDropDownList
        .tag = tag
    End With
    Set CreateCombo = cb
End Function

Private Function CreateCheck(parent As MSForms.Frame, caption As String, _
                             X As Single, y As Single, Optional name As String = "", _
                             Optional tag As String = "") As MSForms.CheckBox
    Dim ck As MSForms.CheckBox
    Set ck = parent.Controls.Add("Forms.CheckBox.1", IIf(name = "", vbNullString, name))
    With ck
        .caption = caption
        .left = X
        .Top = y
        .tag = tag
    End With
    Set CreateCheck = ck
End Function

Private Function MakeList(csv As String) As Variant
    MakeList = Split(csv, ",")
End Function

Private Sub PositionTopRightButtons(f As MSForms.Frame)
    On Error Resume Next
    If Not btnLoadPrevCtl Is Nothing Then
        btnLoadPrevCtl.Top = 8
        btnLoadPrevCtl.left = f.Width - btnLoadPrevCtl.Width - 140
    End If
    If Not btnSaveCtl Is Nothing Then
        btnSaveCtl.Top = 8
        btnSaveCtl.left = f.Width - btnSaveCtl.Width - 12
    End If
End Sub

'=== チェックボックスを並べる汎用フレーム ===
Private Function BuildCheckFrame(parent As MSForms.Frame, _
    title As String, X As Single, y As Single, w As Single, _
    items As Variant, Optional groupTag As String = "") As MSForms.Frame

    Dim f As MSForms.Frame
    Set f = parent.Controls.Add("Forms.Frame.1")
    With f
        .caption = title
        .left = X
        .Top = y
        .Width = w
        .Height = 60                ' 仮高さ。下で中身に合わせて伸ばす
        .ScrollBars = fmScrollBarsNone
    End With

    ' チェックを2列で配置（長くなりすぎない程度）
    Dim i As Long, col As Long, row As Long
    Dim colW As Single: colW = (w - 24) / 2
    Dim rowH As Single: rowH = 20
    Dim maxRow As Long: maxRow = 0

    For i = LBound(items) To UBound(items)
        col = (i - LBound(items)) Mod 2
        row = (i - LBound(items)) \ 2
        Dim ck As MSForms.CheckBox
        Set ck = f.Controls.Add("Forms.CheckBox.1", "ck_" & CStr(i))
        With ck
            .caption = CStr(items(i))
            .left = 12 + col * colW
            .Top = 18 + row * rowH
            .tag = IIf(Len(groupTag) = 0, "", groupTag)
        End With
        If row > maxRow Then maxRow = row
    Next i

    ' 中身の高さに合わせてフレームを伸ばす
    f.Height = 18 + (maxRow + 1) * rowH + 12

    Set BuildCheckFrame = f
End Function

'=== 関節拘縮：左右チェックを1行生成するヘルパー ======================
Private Sub CreateContractureRLRow(parent As MSForms.Frame, _
                                   ByRef y As Single, _
                                   ByVal partCaption As String, _
                                   ByVal baseTag As String)
    ' ガイド：先頭で見出しを作ったレイアウトに合わせる
    '   部位: COL_LX
    '   右  : COL_LX + 90 + 20
    '   左  : （右の列）+ 60

    ' 見出し（部位名）
    Call CreateLabel(parent, partCaption, COL_LX, y)

    ' 右チェック
    Call CreateCheck(parent, "右", COL_LX + 90 + 20, y, , baseTag & ".右")

    ' 左チェック
    Call CreateCheck(parent, "左", COL_LX + 90 + 20 + 60, y, , baseTag & ".左")

    ' 次の行へ
    NL y
End Sub




'=== RLAチェック群を作る最小実装 ======================================
Private Sub Build_RLA_ChecksPart(f As MSForms.Frame, ByVal kind As String)
    Dim phases As Variant
    If LCase$(kind) = "stance" Then
        phases = Array("IC", "LR", "MSt", "TSt")        ' 立脚期
    Else
        phases = Array("PSw", "ISw", "MSw", "TSw")      ' 遊脚期
    End If

    Dim i As Long, y As Single
    y = 22

    For i = LBound(phases) To UBound(phases)
        Dim key As String: key = CStr(phases(i))

        ' 左端：フェーズ名ラベル
        Call CreateLabel(f, RLAPhaseCaption(key), 12, y, 90)

        ' 簡易チェック（4つ）※名前は "RLA_<key>_<番号>" とする
        Call AddRLAChk(f, key, "可動域不足", 120, y)
        Call AddRLAChk(f, key, "筋力低下", 300, y)
        y = y + 22
        Call AddRLAChk(f, key, "疼痛/不安定", 120, y)
        Call AddRLAChk(f, key, "協調不良", 300, y)

        ' 右端：レベル選択（OptionButton, GroupName=key）
        Call AddRLAOpt(f, key, "軽度", f.Width - 180, y - 22)
        Call AddRLAOpt(f, key, "中等度", f.Width - 120, y - 22)
        Call AddRLAOpt(f, key, "高度", f.Width - 60, y - 22)

        y = y + 30
    Next

    ' フレームの高さは呼び出し元で ResizeFrameToContent しているためここでは触らない
End Sub

' フェーズ名（見出し用）
Private Function RLAPhaseCaption(ByVal key As String) As String
    Select Case key
        Case "IC":  RLAPhaseCaption = "IC"
        Case "LR":  RLAPhaseCaption = "LR"
        Case "MSt": RLAPhaseCaption = "MSt"
        Case "TSt": RLAPhaseCaption = "TSt"
        Case "PSw": RLAPhaseCaption = "PSw"
        Case "ISw": RLAPhaseCaption = "ISw"
        Case "MSw": RLAPhaseCaption = "MSw"
        Case "TSw": RLAPhaseCaption = "TSw"
        Case Else:  RLAPhaseCaption = key
    End Select
End Function

' チェックボックス追加（名前は RLA_<key>_n）
Private Sub AddRLAChk(f As MSForms.Frame, ByVal key As String, ByVal caption As String, _
                      ByVal X As Single, ByVal y As Single)
    Dim ck As MSForms.CheckBox
    Set ck = f.Controls.Add("Forms.CheckBox.1", "RLA_" & key & "_" & Replace(caption, "/", "_"))
    With ck
        .caption = caption
        .left = X
        .Top = y
    End With
End Sub

' レベル用オプションボタン（GroupName=key）
Private Sub AddRLAOpt(f As MSForms.Frame, ByVal key As String, ByVal caption As String, _
                      ByVal X As Single, ByVal y As Single)
    Dim ob As MSForms.OptionButton
    Set ob = f.Controls.Add("Forms.OptionButton.1")
    With ob
        .caption = caption
        .groupName = key
        .left = X
        .Top = y
    End With
End Sub

' 呼び出し元で参照しているための互換ダミー（既定選択は特に設定しない）
Private Sub InitRLAdefaults()
    ' no-op
End Sub
'======================================================================

'=== ここから：ヘッダ検索系の互換ラッパー =========================
' Local実装を既に入れている前提（BuildHeaderLookupLocal / ResolveColumnLocal / EnsureHeaderColumnLocal）
' 呼び出し元とシグネチャを合わせるための薄いラッパーだけ用意

' 1) BuildHeaderLookup の別名ラッパー
Private Function BuildHeaderLookup(ByVal ws As Worksheet) As Object
    Set BuildHeaderLookup = BuildHeaderLookupLocal(ws)
End Function

' 2) ResolveColumn の別名ラッパー
Private Function ResolveColumn(ByVal look As Object, ByVal key As String) As Long
    ResolveColumn = ResolveColumnLocal(look, key)
End Function

' 3) ResolveColOrCreate
'    第1優先キーが無ければエイリアスを順に探し、それでも無ければ第1優先キーで列を新規作成
Private Function ResolveColOrCreate(ByVal ws As Worksheet, ByVal look As Object, _
                                    ByVal primaryKey As String, ParamArray aliases() As Variant) As Long
    Dim col As Long, i As Long
    col = ResolveColumnLocal(look, primaryKey)
    If col = 0 Then
        For i = LBound(aliases) To UBound(aliases)
            col = ResolveColumnLocal(look, CStr(aliases(i)))
            If col <> 0 Then Exit For
        Next
    End If
    If col = 0 Then
        col = EnsureHeaderColumnLocal(ws, look, primaryKey)
    End If
    ResolveColOrCreate = col
End Function

'=== ComboBox に配列を確実に流し込む最小ヘルパー ===
Private Sub SetComboItems(ByRef cbo As MSForms.ComboBox, ByVal items As Variant)
    Dim k As Long
    cbo.Clear
    If IsArray(items) Then
        For k = LBound(items) To UBound(items)
            cbo.AddItem CStr(items(k))
        Next
    End If
    On Error Resume Next
    cbo.ListIndex = -1
End Sub



'=== レイアウト自動フィット（安全ガード付き） ===
Private Sub FitLayout()
    On Error Resume Next

    ' ルートの有効寸法（下限でクランプ）
    Dim iw As Single, iH As Single
    iw = Me.InsideWidth - 12
    iH = Me.InsideHeight - 60
    If iw < 240 Then iw = 240          ' 幅の下限
    If iH < 180 Then iH = 180          ' 高さの下限（←ココが 0 以下になると 380）

    ' ルート MultiPage
    If Not mp Is Nothing Then
        mp.left = 6: mp.Top = 6
        mp.Width = iw
        mp.Height = iH
    End If

    ' 各ホストフレームも同様にクランプ
    Dim hosts As Variant, h As MSForms.Frame, i As Long
    hosts = Array(hostBasic, hostPost, hostMove, hostTests, hostWalk, hostCog)
    For i = LBound(hosts) To UBound(hosts)
        Set h = hosts(i)
        If Not h Is Nothing Then
            h.left = 0: h.Top = 0
            h.Width = iw - 12: If h.Width < 120 Then h.Width = 120
            h.Height = iH - 12: If h.Height < 100 Then h.Height = 100
            h.ScrollBars = fmScrollBarsNone
        End If
    Next i

    ' 「閉じる」ボタン
    If Not btnCloseCtl Is Nothing Then
        btnCloseCtl.left = Me.InsideWidth - btnCloseCtl.Width - 10
        btnCloseCtl.Top = 6 + iH + 8
    End If

    Me.ScrollBars = fmScrollBarsNone
    Me.ScrollHeight = Me.InsideHeight
End Sub


'=== 互換ダミー：タブ順リセット（何もしない） =================
Private Sub ResetTabOrder()
End Sub
'============================================================

'=== 氏名で候補行を集めて Variant 配列にして返す =====================
Private Function CollectCandidatesByNameLocal(ByVal ws As Worksheet, _
                                              ByVal look As Object, _
                                              ByVal pname As String) As Variant
    Dim nameCol As Long
    nameCol = ResolveColumnLocal(look, "Basic.Name")
    If nameCol = 0 Then nameCol = ResolveColumnLocal(look, "氏名")
    If nameCol = 0 Then nameCol = ResolveColumnLocal(look, "Name")
    If nameCol = 0 Then Exit Function

    Dim key As String: key = NormName(pname)

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, nameCol).End(xlUp).row
    Dim tmp As New Collection
    Dim r As Long, nm As String
    For r = 2 To lastRow
        nm = CStr(ws.Cells(r, nameCol).value)
        If NormName(nm) = key Then tmp.Add r
    Next

    If tmp.Count = 0 Then Exit Function

    Dim a() As Long: ReDim a(1 To tmp.Count)
    For r = 1 To tmp.Count
        a(r) = CLng(tmp(r))
    Next
    CollectCandidatesByNameLocal = a
End Function





' ※既に同名の関数があればそちらを使ってください
Private Function NormName(ByVal s As String) As String
    s = Replace(s, vbCrLf, "")
    s = Replace(s, " ", "")
    s = Replace(s, "　", "")
    On Error Resume Next
    s = StrConv(s, vbNarrow)    ' 全角→半角（環境により失敗してもOK）
    On Error GoTo 0
    NormName = LCase$(s)
End Function





'=== 文字列の正規化：半角/全角・余分スペース・大小を吸収して照合用キーにする ===
Private Function KeyNormalize(ByVal v As Variant) As String
    Dim s As String: s = CStr(v)

    ' 改行や全角スペースを通常スペースに
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, ChrW(&H3000), " ") ' 全角スペース→半角

    ' 連続スペース圧縮＆前後トリム
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    s = Trim$(s)

    ' 全角→半角（ASCII/数字/カタカナなど対象）
    On Error Resume Next
    s = StrConv(s, vbNarrow)
    On Error GoTo 0

    ' よくあるハイフン類の統一（??－‐→-）
    s = Replace(s, "－", "-")
    s = Replace(s, "?", "-")
    s = Replace(s, "?", "-")
    s = Replace(s, "‐", "-")

    ' 大文字化（英字ゆらぎ対策）
    s = UCase$(s)

    ' 照合時はスペース無視
    s = Replace(s, " ", "")

    KeyNormalize = s
End Function

'=== 入力モード：日本語/半角の自動切替 ===============================

' 画面全体のコントロールに IME モードを適用（再帰）
Private Sub SetupInputModesJP()
    ApplyInputModeJP Me

    If FnHasControl("txtAge") Then
    Debug.Print "[IME] txtAge =", Me.Controls("txtAge").IMEMode
Else
    Debug.Print "[IME] txtAge = (not found)"
End If

If FnHasControl("txtEDate") Then
    Debug.Print "[IME] txtEDate =", Me.Controls("txtEDate").IMEMode
Else
    Debug.Print "[IME] txtEDate = (not found)"
End If

If FnHasControl("txtPost_Note") Then
    Debug.Print "[IME] txtPost_Note =", Me.Controls("txtPost_Note").IMEMode
Else
    Debug.Print "[IME] txtPost_Note = (not found)"
End If

End Sub

'=== ヘルパー：コントロール存在チェック（衝突回避の別名） ===
Private Function FnHasControl(nm As String) As Boolean
    Dim o As Object
    On Error Resume Next
    Set o = Me.Controls(nm)
    FnHasControl = (Err.Number = 0) And Not o Is Nothing
    Err.Clear
    On Error GoTo 0
End Function







'=== IME切替：コンテナを再帰的に処理（MultiPage対応版） ==============
Private Sub ApplyInputModeJP(container As Object)
    Dim typ As String
    On Error Resume Next
    typ = TypeName(container)
    On Error GoTo 0

    ' MultiPage そのものが渡ってきた場合は Pages を回す
    If typ = "MultiPage" Then
        Dim pg As MSForms.Page
        For Each pg In container.Pages
            ApplyInputModeJP pg
        Next
        Exit Sub
    End If

    ' Controls を持たないものは終了（Frame/Page 以外の安全対策）
    If Not HasControls(container) Then Exit Sub

    Dim c As MSForms.Control
    For Each c In container.Controls
        Select Case TypeName(c)
            Case "TextBox", "ComboBox"
                On Error Resume Next
                If ShouldBeNumericField(c) Then
                    c.IMEMode = fmIMEModeDisable     ' 半角英数
                Else
                    c.IMEMode = fmIMEModeHiragana     ' ひらがな
                End If
                On Error GoTo 0

            Case "Frame", "Page"
                ApplyInputModeJP c                   ' 子へ再帰

            Case "MultiPage"
                ' 子に MultiPage がぶら下がっている場合は Pages を回す
                Dim p As MSForms.Page
                For Each p In c.Pages
                    ApplyInputModeJP p
                Next
        End Select
    Next c
End Sub


' このフォームで「数字欄」と見なす判定
Private Function ShouldBeNumericField(c As MSForms.Control) As Boolean
    Dim nm As String: nm = LCase$(c.name & "")
    Dim tg As String: tg = LCase$(c.tag & "")

    ' 名前で判定（必要ならここに追記）
    If nm = "txtage" Or nm = "txtedate" Or nm = "txtonset" _
       Or nm = "txttenmwalk" Or nm = "txttug" Or nm = "txtfivests" _
       Or nm = "txtsemi" Or nm = "txtgripr" Or nm = "txtgripl" _
       Or nm = "txtbi" Or nm = "txtpid" Then
        ShouldBeNumericField = True: Exit Function
    End If

    ' Tagで判定（既存のTagを活用）
    If InStr(tg, "evaldate") > 0 Or InStr(tg, "onsetdate") > 0 Then ShouldBeNumericField = True: Exit Function
    If left$(tg, 5) = "test." Or left$(tg, 5) = "grip." Then ShouldBeNumericField = True: Exit Function
    If Right$(tg, 4) = ".age" Or tg = "bi.total" Then ShouldBeNumericField = True: Exit Function
End Function

' （任意）保存前に数字欄を半角に統一しておく
Private Sub NormalizeNumericInputsToHalfwidth()
    Dim c As MSForms.Control
    For Each c In Me.Controls
        Call NormalizeNumericInContainer(c)
    Next
End Sub

'=== 数値欄の半角統一：MultiPage対応版 ================================
Private Sub NormalizeNumericInContainer(container As Object)
    Dim typ As String
    On Error Resume Next
    typ = TypeName(container)
    On Error GoTo 0

    If typ = "MultiPage" Then
        Dim pg As MSForms.Page
        For Each pg In container.Pages
            NormalizeNumericInContainer pg
        Next
        Exit Sub
    End If

    If Not HasControls(container) Then Exit Sub

    Dim c As MSForms.Control
    For Each c In container.Controls
        Select Case TypeName(c)
            Case "TextBox", "ComboBox"
                If ShouldBeNumericField(c) Then
                    On Error Resume Next
                    c.Text = StrConv(c.Text, vbNarrow) ' 全角→半角
                    On Error GoTo 0
                End If

            Case "Frame", "Page"
                NormalizeNumericInContainer c

            Case "MultiPage"
                Dim p As MSForms.Page
                For Each p In c.Pages
                    NormalizeNumericInContainer p
                Next
        End Select
    Next c
End Sub


Private Function HasControls(o As Object) As Boolean
    On Error Resume Next
    Dim t As Long: t = o.Controls.Count
    HasControls = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function
'====================================================================

'=== ComboBox に配列を確実に流し込む最小ヘルパー ===
Private Sub FillComboItems(ByRef cbo As MSForms.ComboBox, ByVal items As Variant)
    Dim k As Long
    cbo.Clear
    If IsArray(items) Then
        For k = LBound(items) To UBound(items)
            cbo.AddItem CStr(items(k))
        Next
    End If
    ' 既定選択なし
    On Error Resume Next
    cbo.ListIndex = -1
End Sub



'=== BI/IADL を強制再構築（必ず中身を表示） ===============================
Private Function EnsureBI_IADL() As MSForms.MultiPage
    On Error Resume Next

    Trace "EnsureBI_IADL start", "BI/IADL"   ' ←①ここ




    
    Dim mpADL As MSForms.MultiPage
    Dim nextTop As Single
    

 

 ' 1) ルート MultiPage と「日常生活動作」ページを特定
    Dim mp As MSForms.MultiPage: Set mp = FindMainMultiPage()
    If mp Is Nothing Then Exit Function

    Dim pgMove As MSForms.Page: Set pgMove = FindPageByCaption(mp, "日常生活動作")
    If pgMove Is Nothing Then
        If mp.Pages.Count >= 3 Then
            Set pgMove = mp.Pages(2) ' フォールバック
        Else
            Exit Function
        End If
    End If

    ' 2) ページ内のホスト Frame を取得（無ければ作成）
    Dim host As MSForms.Frame, c As Control
    For Each c In pgMove.Controls
        If TypeName(c) = "Frame" Then Set host = c: Exit For
    Next
    If host Is Nothing Then
        Set host = pgMove.Controls.Add("Forms.Frame.1", "frMoveHost")
        host.left = 6: host.Top = 6
        host.Width = pgMove.InsideWidth - 12
        host.Height = pgMove.InsideHeight - 12
    End If

    ' 3) host 内の MultiPage だけを全消去（ほかは触らない）
    Dim i As Long
    For i = host.Controls.Count - 1 To 0 Step -1
        If TypeName(host.Controls(i)) = "MultiPage" Then
            host.Controls.Remove host.Controls(i).name
        End If
    Next

    ' 4) mpADL を作成＆3枚保証（0:BI / 1:IADL / 2:起居動作）
    Set mpADL = host.Controls.Add("Forms.MultiPage.1", "mpADL")
    Trace "mpADL ready; pages=" & mpADL.Pages.Count, "BI/IADL"

    With mpADL
        .left = 12
        .Top = pad
        .Width = host.InsideWidth - 24
        .Height = 300
        .Style = fmTabStyleTabs
        AttachMPHook mpADL
    End With
    Do While mpADL.Pages.Count < 3: mpADL.Pages.Add: Loop
    mpADL.Pages(0).caption = "バーサルインデックス"
    mpADL.Pages(1).caption = "IADL"
    mpADL.Pages(2).caption = "起居動作"
    
    
Trace "EnsureBI_IADL end; pages=" & mpADL.Pages.Count, "BI/IADL"
Set EnsureBI_IADL = mpADL

    ' 5) 起居動作タブのUI
    mp.value = 0
    BuildKyoOnADL mpADL.Pages(2)


    '======================== BI（10項目） ========================
    Dim pBI As MSForms.Page: Set pBI = mpADL.Pages(0)
    ' 一旦クリアしてから作成（空／重複どちらにも対応）
    Dim iCtl As Long
    For iCtl = pBI.Controls.Count - 1 To 0 Step -1
        pBI.Controls.Remove pBI.Controls(iCtl).name
    Next

    Dim biItems As Variant, biChoices As Variant
    biItems = Array("摂食", "車いす-ベッド移乗", "整容", "トイレ動作", "入浴", _
                    "歩行/車いす移動", "階段昇降", "更衣", "排便コントロール", "排尿コントロール")
    biChoices = Array("自立", "見守り（監視下）", "一部介助", "全介助")

    Dim yBI As Single, idx As Long
    yBI = 18

    Dim lblBI As MSForms.Label, txtBI As MSForms.TextBox
    Set lblBI = pBI.Controls.Add("Forms.Label.1", "lblBIHeader")
    With lblBI
        .caption = "バーサルインデックス（点）"
        .left = 12: .Top = yBI: .Width = 160
    End With
    Set txtBI = pBI.Controls.Add("Forms.TextBox.1", "txtBITotal")
    With txtBI
        .tag = "BI.Total"
        .left = lblBI.left + lblBI.Width + 8
        .Top = yBI - 3
        .Width = 60
    End With
    yBI = yBI + rowH

    For idx = LBound(biItems) To UBound(biItems)
        Dim lb As MSForms.Label, cb As MSForms.ComboBox
        Set lb = pBI.Controls.Add("Forms.Label.1", "lblBI_" & CStr(idx))
        With lb: .caption = CStr(biItems(idx)): .left = 12: .Top = yBI: .Width = 160: End With

        Set cb = pBI.Controls.Add("Forms.ComboBox.1", "cmbBI_" & CStr(idx))
        AttachBIHook cb
        With cb
            .tag = "BI." & CStr(biItems(idx))
            .left = 190
            .Top = yBI - 3
            .Width = 200
            .Style = fmStyleDropDownList
        End With
       AddItemsToCombo cb, biChoices
        yBI = yBI + rowH
    Next idx

    pBI.ScrollBars = fmScrollBarsNone
    pBI.ScrollHeight = yBI + 8

    '======================== IADL（9項目） ========================
    Dim pIADL As MSForms.Page: Set pIADL = mpADL.Pages(1)
    For iCtl = pIADL.Controls.Count - 1 To 0 Step -1
        pIADL.Controls.Remove pIADL.Controls(iCtl).name
    Next

    Dim iadlItems As Variant, iadlChoices As Variant
    iadlItems = Array("調理", "洗濯", "掃除", "買い物", "金銭管理", "服薬管理", _
                      "趣味・余暇活動", "社会参加（外出・地域活動）", "コミュニケーション（電話・会話）")
    iadlChoices = Array("自立", "見守り（監視下）", "一部介助", "全介助")

    Dim iadlCount As Long, iadlCols As Long, iadlRows As Long
    iadlCount = UBound(iadlItems) - LBound(iadlItems) + 1
    iadlCols = 2
    iadlRows = (iadlCount + iadlCols - 1) \ iadlCols

    Dim colWIADL As Single: colWIADL = (mpADL.Width - 60) / iadlCols
    Dim j As Long, rowI As Long, colI As Long
    Dim xIADL As Single, yIADL As Single

    For j = LBound(iadlItems) To UBound(iadlItems)
        colI = (j - LBound(iadlItems)) \ iadlRows
        rowI = (j - LBound(iadlItems)) Mod iadlRows
        xIADL = 12 + colI * colWIADL
        yIADL = 18 + rowI * rowH

        Dim lb2 As MSForms.Label, cb2 As MSForms.ComboBox
        Set lb2 = pIADL.Controls.Add("Forms.Label.1", "lblIADL_" & CStr(j))
        With lb2: .caption = CStr(iadlItems(j)): .left = xIADL: .Top = yIADL: .Width = 120: End With

        Set cb2 = pIADL.Controls.Add("Forms.ComboBox.1", "cmbIADL_" & CStr(j))
        With cb2
            .tag = "IADL." & CStr(iadlItems(j))
            .left = xIADL + 120
            .Top = yIADL - 3
            .Width = colWIADL - 150
            .Style = fmStyleDropDownList
        End With
        AddItemsToCombo cb2, iadlChoices
    Next j

    Dim gridBottom As Single: gridBottom = 18 + iadlRows * rowH
    Dim lblINote As MSForms.Label, txtINote As MSForms.TextBox
    Set lblINote = pIADL.Controls.Add("Forms.Label.1", "lblIADLNote")
    With lblINote: .caption = "備考": .left = 12: .Top = gridBottom + 12: .Width = 40: End With
    Set txtINote = pIADL.Controls.Add("Forms.TextBox.1", "txtIADLNote")
    With txtINote
        .tag = "IADL.備考"
        .left = 60
        .Top = lblINote.Top - 3
        .Width = mpADL.Width - 84
        .Height = 60
        .multiline = True
        .EnterKeyBehavior = True
    End With

    '---- 高さ更新 ----
    Dim bottomI As Single: bottomI = txtINote.Top + txtINote.Height + 18
    pIADL.ScrollBars = fmScrollBarsNone
    pIADL.ScrollHeight = bottomI

    If mpADL.Height < bottomI + 42 Then mpADL.Height = bottomI + 42
    
    
nextTop = mpADL.Top + mpADL.Height + 10
    hostMove.ScrollHeight = nextTop + 10
    Set EnsureBI_IADL = mpADL
End Function
'=================================================================

'=== BIコンボにイベントフックを張る ===
Private Sub AttachBIHook(ByRef cb As MSForms.ComboBox)
    If BIHooks Is Nothing Then Set BIHooks = New Collection
    Dim h As CboBIHook
    Set h = New CboBIHook
    h.Init Me, cb
    BIHooks.Add h
End Sub

'=== BI：項目×選択肢 → 点数（Barthel標準に沿う） ==================
Private Function BIItemScore(ByVal itemName As String, ByVal level As String) As Long
    Select Case itemName
        Case "摂食"                         ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "車いす-ベッド移乗"            ' 15 / 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 15
                Case "見守り（監視下）":       BIItemScore = 10
                Case "一部介助":               BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "整容"                         ' 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "トイレ動作"                   ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "入浴"                         ' 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "歩行/車いす移動"              ' 15 / 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 15
                Case "見守り（監視下）":       BIItemScore = 10
                Case "一部介助":               BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "階段昇降"                     ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "更衣"                         ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "排便コントロール"             ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case "排尿コントロール"             ' 10 / 5 / 0
            Select Case level
                Case "自立":                   BIItemScore = 10
                Case "見守り（監視下）", "一部介助": BIItemScore = 5
                Case Else:                     BIItemScore = 0
            End Select

        Case Else
            BIItemScore = 0
    End Select
End Function
'================================================================

'=== BI合計を再計算して合計欄へ反映（完全版） ===
Public Sub RecalcBI()
    On Error Resume Next

    ' mpADL を見つける
    Dim mpA As MSForms.MultiPage, c As Control
    For Each c In hostMove.Controls
        If TypeName(c) = "MultiPage" Then
            If c.name = "mpADL" Then Set mpA = c: Exit For
        End If
    Next c
    If mpA Is Nothing Then Exit Sub

    Dim pBI As MSForms.Page: Set pBI = mpA.Pages(0)
    Dim total As Long, i As Long
    total = 0

    ' BIコンボ（Tag = "BI.<項目名>"）を総当たり
    For i = 0 To pBI.Controls.Count - 1
        If TypeName(pBI.Controls(i)) = "ComboBox" Then
            Dim cb As MSForms.ComboBox
            Set cb = pBI.Controls(i)
            If Len(cb.tag) > 3 And left$(cb.tag, 3) = "BI." Then
                Dim item As String, v As String
                item = Mid$(cb.tag, 4)
                v = CStr(cb.value)
                total = total + BIItemScore(item, v)
            End If
        End If
    Next i

    ' 合計欄に入れる（txtBITotal が無ければ txtBI も試す）
    Dim txt As MSForms.TextBox
    Set txt = Nothing
    Set txt = pBI.Controls("txtBITotal")
    If txt Is Nothing Then Set txt = pBI.Controls("txtBI")
    If Not txt Is Nothing Then txt.value = CStr(total)
End Sub

'=== 任意のTextBoxにIMEひらがなフックを張る ===
Private Sub AttachImeHiragana(tb As MSForms.TextBox)
    If ImeHooks Is Nothing Then Set ImeHooks = New Collection
    Dim h As TxtImeHook
    Set h = New TxtImeHook
    h.Init tb
    ImeHooks.Add h
    ' 念のため直ちに反映
    On Error Resume Next
    tb.IMEMode = fmIMEModeHiragana
End Sub

'=== MultiPage にフックを張る ===
Private Sub AttachMPHook(mp As MSForms.MultiPage)
    If MPHs Is Nothing Then Set MPHs = New Collection
    Dim h As MPHook
    Set h = New MPHook
    h.Init Me, mp
    MPHs.Add h
End Sub

'=== IADL備考にIMEひらがなを再適用（都度呼ぶ） ===
Public Sub ApplyImeToIADLNote()
    On Error Resume Next
    Dim mpA As MSForms.MultiPage, c As Control
    For Each c In hostMove.Controls
        If TypeName(c) = "MultiPage" Then
            If c.name = "mpADL" Then Set mpA = c: Exit For
        End If
    Next c
    If mpA Is Nothing Then Exit Sub

    Dim tb As MSForms.TextBox
    Set tb = mpA.Pages(1).Controls("txtIADLNote") ' Page(1) = IADL
    If Not tb Is Nothing Then tb.IMEMode = fmIMEModeHiragana
End Sub

'=== どこかに残っている mpADL を全部消す ===
Private Sub RemoveAllMpADL()
    Dim i As Long, c As Control
    ' フォーム直下
    For i = Me.Controls.Count - 1 To 0 Step -1
        If TypeName(Me.Controls(i)) = "MultiPage" Then
            If Me.Controls(i).name = "mpADL" Then
                Me.Controls.Remove Me.Controls(i).name
            End If
        End If
    Next i

    ' ルート MultiPage（mp）の各ページ内
    Dim mp As MSForms.MultiPage, p As MSForms.Page
    For Each c In Me.Controls
        If TypeName(c) = "MultiPage" Then Set mp = c: Exit For
    Next c
    If Not mp Is Nothing Then
        For i = 0 To mp.Pages.Count - 1
            For Each c In mp.Pages(i).Controls
                If TypeName(c) = "MultiPage" Then
                    If c.name = "mpADL" Then mp.Pages(i).Controls.Remove c.name
                End If
            Next c
        Next i
    End If
End Sub


'=== ADLタブ内の3枚目「起居動作」ページを組み立てる ======================
Private Sub BuildKyoOnADL(pg As MSForms.Page)

    Dim fr As MSForms.Frame
    ' 既存があれば再利用、無ければ作成（FindOrAddFrameは既存ヘルパー）
    Set fr = FindOrAddFrame(pg, "frKyo")
    fr.caption = "起居動作"
    ClearChildren fr
    
     ' ★追加：位置とサイズ（ページいっぱいに広げる）
    With fr
        .left = 12
        .Top = 12
        .Width = pg.parent.Width - 24   ' ← MultiPageの幅に追従
    End With
    

    Dim y As Single: y = 22
    Dim lb As MSForms.Label, cb As MSForms.ComboBox, txt As MSForms.TextBox
    Dim choices As Variant

    ' 候補：既存の PostureChoices() があれば利用、無ければデフォルト
    On Error Resume Next
    choices = PostureChoices()
    If Err.Number <> 0 Then
        choices = Array("自立", "見守り（監視下）", "一部介助", "全介助")
        Err.Clear
    End If
    On Error GoTo 0
    
    
' 寝返り
Set lb = CreateLabel(fr, "寝返り", COL_LX, y)
Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbKyo_Roll", True)
With cb: .left = COL_LX + LBLW + 60: .Top = y - 3: .Width = 120: End With
AddItemsToCombo cb, choices
y = y + rowH

' 起き上がり
Set lb = CreateLabel(fr, "起き上がり", COL_LX, y)
Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbKyo_SitUp", True)
With cb: .left = COL_LX + LBLW + 60: .Top = y - 3: .Width = 120: End With
AddItemsToCombo cb, choices
y = y + rowH

' 座位保持
Set lb = CreateLabel(fr, "座位保持", COL_LX, y)
Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbKyo_SitHold", True)
With cb: .left = COL_LX + LBLW + 60: .Top = y - 3: .Width = 120: End With
AddItemsToCombo cb, choices
y = y + rowH

    
  ' 右列：立ち上がり / 立位保持（左列と同じ行Y=22,46／オフセット+60／幅120で揃える）
CreateLabel fr, "立ち上がり", COL_RX, 22
Dim cboUp As MSForms.ComboBox
Set cboUp = CreateCombo(fr, COL_RX + LBLW + 60, 22, 120, , "POSTURE|立ち上がり")
cboUp.List = MakeList("自立,見守り（監視下）,一部介助,全介助")

CreateLabel fr, "立位保持", COL_RX, 46
Dim cboStand As MSForms.ComboBox
Set cboStand = CreateCombo(fr, COL_RX + LBLW + 60, 46, 120, , "POSTURE|立位保持")
cboStand.List = MakeList("自立,見守り（監視下）,一部介助,全介助")

    ' 備考
    Set lb = CreateLabel(fr, "備考", COL_LX, y)
    Set txt = fr.Controls.Add("Forms.TextBox.1", "txtKyoNote")
    With txt
        .left = COL_LX + 40
        .Top = y - 3
        .Width = fr.InsideWidth - (COL_LX + 40) - 12
        .Height = 120
        .multiline = True
        .EnterKeyBehavior = True
    End With
    y = y + txt.Height + 12

    fr.Height = y + 12
End Sub

'ADL-起居動作用：コンボに候補をセット
Private Sub AddItemsToCombo(cb As MSForms.ComboBox, items As Variant)
    Dim k As Long
    On Error Resume Next
    cb.Clear
    cb.Style = fmStyleDropDownList
    For k = LBound(items) To UBound(items)
        cb.AddItem CStr(items(k))
    Next k
End Sub











'======================================================================
' 起居動作（「身体機能＋起居動作」ページ）? 安定テンプレ（備考あり）
' ・途中にタブを挿入しても壊れない：Caption検索
' ・生成（Build）と整列（Layout）を分離：拡張時の事故を最小化
' ・保存/読込は Tag="POSTURE|…" で既存ロジックにそのまま乗る
'======================================================================



'―― フォーム内の MultiPage を自動検出（名前に依存しない）
Private Function FindMainMultiPage() As MSForms.MultiPage
    Dim c As MSForms.Control
    For Each c In Me.Controls
        If TypeOf c Is MSForms.MultiPage Then
            Set FindMainMultiPage = c
            Exit Function
        End If
    Next
End Function

'―― Caption に指定文字列を含むページを返す（無ければ Nothing）
Private Function FindPageByCaption(mp As MSForms.MultiPage, cap As String) As MSForms.Page
    Dim pg As MSForms.Page
    For Each pg In mp.Pages
        If InStr(pg.caption, cap) > 0 Then
            Set FindPageByCaption = pg
            Exit Function
        End If
    Next
End Function

'―― Page 内で Frame を取得（無ければ作成）
Private Function FindOrAddFrame(pg As MSForms.Page, nm As String) As MSForms.Frame
    Dim c As MSForms.Control
    For Each c In pg.Controls
        If TypeOf c Is MSForms.Frame Then
            If StrComp(c.name, nm, vbTextCompare) = 0 Then
                Set FindOrAddFrame = c
                Exit Function
            End If
        End If
    Next
    Set FindOrAddFrame = pg.Controls.Add("Forms.Frame.1", nm, True)
End Function

'―― 子コントロール全削除（生成前に一度だけ）
Private Sub ClearChildren(fr As MSForms.Frame)
    Dim i As Long
    For i = fr.Controls.Count - 1 To 0 Step -1
        fr.Controls.Remove fr.Controls(i).name
    Next
End Sub


Private Function PostureItems() As Variant
    PostureItems = Array("寝返り", "起き上がり", "座位保持", "立ち上がり", "立位保持")
End Function



Private Function PostureChoices() As Variant
    PostureChoices = Array("自立", "見守り（監視下）", "一部介助", "全介助")
End Function
'======================================================================

'―― 初回だけ“生成”する（Activate から呼ばれる）
Private Sub BuildPostureUI()

Debug.Print "BuildPostureUI CALLED", Join(PostureItems, " / ")

    Dim mp As MSForms.MultiPage: Set mp = FindMainMultiPage()
    If mp Is Nothing Then Exit Sub

    ' 該当ページを Caption で取得（無ければ作る）
    Dim pg As MSForms.Page
    Set pg = FindPageByCaption(mp, CAP_POSTURE_PAGE)
    If pg Is Nothing Then
        Set pg = mp.Pages.Add
        pg.caption = CAP_POSTURE_PAGE
    End If
    mp.value = pg.Index   ' このタブを前面へ

    ' フレーム取得
    Dim fr As MSForms.Frame: Set fr = FindOrAddFrame(pg, "frPosture")

    ' 既存をクリア → 行生成
    ClearChildren fr
    CreatePostureRows fr    ' ラベル/コンボ/備考を作る（座標は Layout で調整）

    ' 生成直後に一度レイアウト
    LayoutPosture
End Sub

'―― ラベル＆コンボ行＋備考欄を作る（位置はここでは決めない）
Private Sub CreatePostureRows(fr As MSForms.Frame)
    Dim items As Variant:   items = PostureItems()
    Dim choices As Variant: choices = PostureChoices()

    Dim i As Long
    For i = LBound(items) To UBound(items)
        ' ラベル
        Dim lb As MSForms.Label
        Set lb = fr.Controls.Add("Forms.Label.1", "lblPost_" & CStr(i), True)
        lb.caption = CStr(items(i))

        ' コンボ（保存/読込に使う Tag を付与）
        Dim cb As MSForms.ComboBox
        Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbPost_" & CStr(i), True)
        cb.Style = fmStyleDropDownList
        cb.tag = POSTURE_TAG_PREFIX & CStr(items(i))

        ' 選択肢の設定：共通関数があれば優先、無ければフォールバック
        On Error Resume Next
        SetComboItems cb, choices
        If Err.Number <> 0 Then
            Dim k As Long: Err.Clear
            For k = LBound(choices) To UBound(choices)
                cb.AddItem CStr(choices(k))
            Next
        End If
        On Error GoTo 0
    Next i

    '―― 備考ラベル＋テキストボックス（5行相当）
    Dim lbNote As MSForms.Label
    Set lbNote = fr.Controls.Add("Forms.Label.1", "lblPost_Note", True)
    lbNote.caption = "備考"

    Dim txtNote As MSForms.TextBox
    Set txtNote = fr.Controls.Add("Forms.TextBox.1", "txtPost_Note", True)
    With txtNote
        .multiline = True
        .EnterKeyBehavior = True
        .ScrollBars = fmScrollBarsVertical
        .IMEMode = fmIMEModeHiragana   ' ← 日本語入力（全角）を明示
        .tag = POSTURE_TAG_PREFIX & "備考"
    End With
End Sub

'―― 位置・サイズ調整（Resize 毎に呼ぶ／再生成しない）
Private Sub LayoutPosture()
    Dim mp As MSForms.MultiPage: Set mp = FindMainMultiPage()
    If mp Is Nothing Then Exit Sub

    Dim pg As MSForms.Page: Set pg = FindPageByCaption(mp, CAP_POSTURE_PAGE)
    If pg Is Nothing Then Exit Sub

    Dim fr As MSForms.Frame: Set fr = FindOrAddFrame(pg, "frPosture")

    ' フレームの基準寸法（MultiPage が 0 の場合は Form からフォールバック）
    fr.Visible = True
    fr.left = 6: fr.Top = 6
    fr.Width = Application.Max(120, IIf(mp.Width > 0, mp.Width, Me.InsideWidth) - 12)
    fr.Height = Application.Max(120, IIf(mp.Height > 0, mp.Height, Me.InsideHeight) - 30)
    fr.ZOrder 0

    ' レイアウト（2列）
    Dim items As Variant: items = PostureItems()
    Dim cols As Long: cols = POSTURE_COLS
    Dim colW As Single: colW = Application.Max(120, (fr.Width - 24) / cols)
    Dim rows As Long: rows = (UBound(items) - LBound(items) + 1 + cols - 1) \ cols

    Dim startY As Single: startY = 12
    Dim rowH As Single:   rowH = 28
    Dim labelW As Single: labelW = Application.Max(60, colW - 110)

    Dim i As Long, c As Long, r As Long, X As Single, y As Single
    For i = LBound(items) To UBound(items)
        c = (i - LBound(items)) \ rows
        r = (i - LBound(items)) Mod rows
        X = 12 + c * colW
        y = startY + r * rowH

        With fr.Controls("lblPost_" & CStr(i))
            .left = X
            .Top = y + 3
            .Width = labelW
            .Visible = True
        End With
        With fr.Controls("cmbPost_" & CStr(i))
            .left = X + labelW + 6
            .Top = y
            .Width = 100
            .Visible = True
        End With
    Next i

    '―― 備考の位置とサイズ（5行分 ≒ 約90px）
    Dim noteTop As Single: noteTop = startY + rows * rowH + 10
    With fr.Controls("lblPost_Note")
        .left = 12
        .Top = noteTop + 2
        .Width = 40
        .Visible = True
    End With
    With fr.Controls("txtPost_Note")
        .left = 12 + 40 + 6
        .Top = noteTop
        .Width = fr.Width - 24 - 46
        .Height = 90          ' ← だいたい5行相当
        .Visible = True
    End With

    ' スクロール（備考の下端までをカバー）
    fr.ScrollBars = fmScrollBarsNone
    fr.ScrollHeight = noteTop + 90 + 12
    If fr.Height < fr.ScrollHeight Then fr.ScrollBars = fmScrollBarsVertical
    
    Call UserForm_Resize
    
    Debug.Print "[init] call phys root"
Call modPhysEval.EnsurePhysicalFunctionTabs_Under(Me, mp)
    

End Sub



'======================================================================
Public Sub RegisterMPHook(h As MPHook)
    mMPHooks.Add h
End Sub

Public Sub RegisterTxtHook(h As TxtImeHook)
    mTxtHooks.Add h
End Sub





'====================
' ヘルパー関数
'====================

Private Function RequiredOk() As Boolean
    On Error Resume Next
    RequiredOk = (Len(Trim$(Me.Controls("txtPID").Text)) > 0) _
        And (Len(Trim$(Me.Controls("txtName").Text)) > 0) _
        And IsNumeric(Me.Controls("txtAge").Text) _
        And (val(Me.Controls("txtAge").Text) >= 0)
End Function

Private Sub RefreshSaveEnabled()
    If Not btnSaveCtl Is Nothing Then btnSaveCtl.Enabled = RequiredOk()
End Sub

Private Sub txtPID_Change():  RefreshSaveEnabled: End Sub
Private Sub txtName_Change(): RefreshSaveEnabled: End Sub
Private Sub txtAge_Change():  RefreshSaveEnabled: End Sub

Private Sub UserForm_Resize()

    Static inResize As Boolean
    If inResize Then Exit Sub
    inResize = True

    On Error Resume Next

    ' ★ 最小サイズを強制
    If Me.Width < MIN_W Then Me.Width = MIN_W
    If Me.Height < MIN_H Then Me.Height = MIN_H

    ' 実効サイズ
    Dim iw As Long: iw = Me.InsideWidth
    Dim iH As Long: iH = Me.InsideHeight

    ' 下段ボタン帯（スクロール無しで閉じる常時可視）
    Const margin As Long = 6
    Const gap As Long = 8
    Const CLOSE_H As Long = 28
    Const CLOSE_W As Long = 84
    Const BOTTOM_PAD As Long = 10

    Dim bottomBandTop As Long
    bottomBandTop = iH - (BOTTOM_PAD + CLOSE_H)

    ' MultiPage：全幅・全高（下段帯ぶん差し引き）
    If Not mp Is Nothing Then
        mp.left = (iw - mp.Width) \ 2
        mp.Top = margin
        mp.Width = iw - 40
        mp.Height = bottomBandTop - margin - gap
        If mp.Height < 100 Then mp.Height = 100
    End If

    ' 「閉じる」：右下固定
    If Not btnCloseCtl Is Nothing Then
        btnCloseCtl.Width = CLOSE_W
        btnCloseCtl.Height = CLOSE_H
        btnCloseCtl.left = iw - margin - btnCloseCtl.Width
        btnCloseCtl.Top = bottomBandTop
        btnCloseCtl.ZOrder 0
    End If

    On Error GoTo 0
    inResize = False
End Sub



'========================
' スクロール無しのホストフレーム
'========================
Private Function CreateScrollHost(pg As MSForms.Page) As MSForms.Frame
    Dim host As MSForms.Frame: Set host = pg.Controls.Add("Forms.Frame.1")
    With host
        .caption = "": .left = 0: .Top = 0
        .Width = mp.Width - 12
        .Height = mp.Height - 12
        .ScrollBars = fmScrollBarsNone
        .ScrollWidth = .Width
    End With
    Set CreateScrollHost = host
End Function

'========================
' シート（EvalData） ※frmEvalローカル版
'========================
Private Function EnsureEvalData() As Worksheet
    Const sh As String = "EvalData"
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sh)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
                 After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = sh
    End If

    Set EnsureEvalData = ws
End Function

Private Sub EnsureJapaneseHeaderRow(ws As Worksheet)
    If Application.WorksheetFunction.CountA(ws.rows(2)) = 0 Then
        Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        Dim c As Long
        For c = 1 To lastCol
            Select Case CStr(ws.Cells(1, c).value)
                Case "PatientID":        ws.Cells(2, c).value = "ID"
                Case "EvalDate":         ws.Cells(2, c).value = "評価日"
                Case "Basic.Name":       ws.Cells(2, c).value = "氏名"
                Case "Basic.Age":        ws.Cells(2, c).value = "年齢"
                Case "Basic.Gender":     ws.Cells(2, c).value = "性別"
                Case "Basic.PrimaryDx":  ws.Cells(2, c).value = "主診断"
                Case "Basic.OnsetDate":  ws.Cells(2, c).value = "発症日"
                Case "Basic.Living":     ws.Cells(2, c).value = "生活状況"
                Case "Basic.CareLevel":  ws.Cells(2, c).value = "要介護度"
                ' 必要に応じて追加
            End Select
        Next
    End If
End Sub

'========================
' 直近行探索（PID）
'========================
Private Function FindLastRowByPID(ByVal pid As String, ByVal ws As Worksheet) As Long
    Dim colPID As Variant, colDate As Variant, colTS As Variant
    colPID = Application.Match("PatientID", ws.rows(1), 0)
    colDate = Application.Match("EvalDate", ws.rows(1), 0)
    colTS = Application.Match("Timestamp", ws.rows(1), 0)

    If IsError(colPID) Or IsError(colDate) Then Exit Function

    Dim last As Long: last = ws.Cells(ws.rows.Count, 1).End(xlUp).row

    Dim bestRow As Long
    Dim bestD As Date, bestHasTs As Boolean, bestTs As Date

    Dim r As Long
    For r = 2 To last
        If CStr(ws.Cells(r, CLng(colPID)).value) = pid Then
            If IsDate(ws.Cells(r, CLng(colDate)).value) Then
                Dim d As Date: d = CDate(ws.Cells(r, CLng(colDate)).value)

                Dim hasTs As Boolean, t As Date
                hasTs = (Not IsError(colTS)) And IsDate(ws.Cells(r, CLng(colTS)).value)
                If hasTs Then t = CDate(ws.Cells(r, CLng(colTS)).value)

                If bestRow = 0 Then
                    bestRow = r: bestD = d: bestHasTs = hasTs: If hasTs Then bestTs = t
                ElseIf d > bestD Then
                    bestRow = r: bestD = d: bestHasTs = hasTs: If hasTs Then bestTs = t
                ElseIf d = bestD Then
                    If hasTs And Not bestHasTs Then
                        bestRow = r: bestHasTs = True: bestTs = t
                    ElseIf hasTs And bestHasTs Then
                        If t > bestTs Then
                            bestRow = r: bestTs = t
                        ElseIf t = bestTs Then
                            If r > bestRow Then bestRow = r
                        End If
                    ElseIf (Not hasTs) And (Not bestHasTs) Then
                        If r > bestRow Then bestRow = r
                    End If
                End If
            End If
        End If
    Next

    FindLastRowByPID = bestRow
End Function

'========================
' RLA レベル取得
'========================
Private Function GetRLAGroupLevel(ByVal grp As String) As String
    Dim c As MSForms.Control, p As MSForms.Page, fr As MSForms.Control, ob As MSForms.Control
    For Each c In hostWalk.Controls
        If TypeName(c) = "MultiPage" Then
            For Each p In c.Pages
                For Each fr In p.Controls
                    If TypeName(fr) = "Frame" Then
                        For Each ob In fr.Controls
                            If TypeName(ob) = "OptionButton" Then
                                If ob.groupName = grp And ob.value Then GetRLAGroupLevel = ob.caption: Exit Function
                            End If
                        Next
                    End If
                Next
            Next
        End If
    Next
End Function

'========================
' 収集
'========================
Private Function CollectFormData() As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim c As MSForms.Control, oc As MSForms.Control, ic As MSForms.Control

    Dim j As Long
    For Each c In Me.Controls
        Select Case TypeName(c)
            Case "MultiPage"
                For j = 0 To c.Pages.Count - 1
                    Dim p As MSForms.Page: Set p = c.Pages(j)
                    Dim co As MSForms.Control
                    For Each co In p.Controls
                        CollectOne d, co
                        If TypeName(co) = "Frame" Then
                            For Each ic In co.Controls: CollectOne d, ic: Next
                        ElseIf TypeName(co) = "MultiPage" Then
                            Dim p2 As MSForms.Page, fr As MSForms.Control, it As MSForms.Control
                            For Each p2 In co.Pages
                                For Each fr In p2.Controls
                                    CollectOne d, fr
                                    If TypeName(fr) = "Frame" Then
                                        For Each it In fr.Controls: CollectOne d, it: Next
                                    End If
                                Next
                            Next
                        End If
                    Next
                Next
            Case Else
                CollectOne d, c
        End Select
    Next

    d("Basic.Assistive") = AggregateChecks("AssistiveGroup")
    d("Basic.Risks") = AggregateChecks("RiskGroup")

    Dim frames As Collection: Set frames = FindAllFramesByCaptionPart("RLA歩行周期")
    Dim KEYS As Variant: KEYS = Array("IC", "LR", "MSt", "TSt", "PSw", "ISw", "MSw", "TSw")
    Dim f As MSForms.Frame, k As Variant, s As String
    For Each k In KEYS
        s = ""
        For Each f In frames
            Dim part As String: part = BuildRLAString(f, CStr(k))
            If Len(part) > 0 Then s = part
        Next
        d("RLA." & CStr(k)) = s
        d("RLA." & CStr(k) & ".Level") = GetRLAGroupLevel(CStr(k))
    Next

    Set CollectFormData = d
End Function

Private Sub CollectOne(ByRef d As Object, ByVal ctl As MSForms.Control)
    If Len(ctl.tag & "") = 0 Then Exit Sub
    Select Case TypeName(ctl)
        Case "TextBox", "ComboBox": d(ctl.tag) = ctl.Text
        Case "CheckBox"
            If ctl.tag <> "AssistiveGroup" And ctl.tag <> "RiskGroup" Then
                d(ctl.tag) = IIf(ctl.value, "有", "無")
            End If
    End Select
End Sub

Private Function AggregateChecks(ByVal groupTag As String) As String
    Dim picks As String, c As MSForms.Control, p As MSForms.Page, fr As MSForms.Control, cc As MSForms.Control
    For Each c In Me.Controls
        If TypeName(c) = "MultiPage" Then
            For Each p In c.Pages
                For Each fr In p.Controls
                    If TypeName(fr) = "Frame" Then
                        For Each cc In fr.Controls
                            If TypeName(cc) = "CheckBox" Then
                                If cc.tag = groupTag And cc.value Then picks = IIf(Len(picks) = 0, cc.caption, picks & "/" & cc.caption)
                            End If
                        Next
                    End If
                Next
            Next
        End If
    Next
    AggregateChecks = picks
End Function

Private Function BuildRLAString(ByVal f As MSForms.Frame, ByVal key As String) As String
    Dim c As MSForms.Control, acc As String
    For Each c In f.Controls
        If TypeName(c) = "CheckBox" Then
            If left$(c.name, 4) = "RLA_" And Mid$(c.name, 5, Len(key)) = key Then
                If c.value Then acc = IIf(Len(acc) = 0, c.caption, acc & "/" & c.caption)
            End If
        End If
    Next
    BuildRLAString = acc
End Function

Private Function FindAllFramesByCaptionPart(ByVal part As String) As Collection
    Dim col As New Collection
    Dim c As MSForms.Control, p As MSForms.Page, oc As MSForms.Control
    For Each c In Me.Controls
        If TypeName(c) = "MultiPage" Then
            For Each p In c.Pages
                For Each oc In p.Controls
                    If TypeName(oc) = "Frame" Then
                        If InStr(1, oc.caption, part, vbTextCompare) > 0 Then col.Add oc
                    ElseIf TypeName(oc) = "MultiPage" Then
                        Dim p2 As MSForms.Page, oc2 As MSForms.Control
                        For Each p2 In oc.Pages
                            For Each oc2 In p2.Controls
                                If TypeName(oc2) = "Frame" Then
                                    If InStr(1, oc2.caption, part, vbTextCompare) > 0 Then col.Add oc2
                                End If
                            Next
                        Next
                    End If
                Next
            Next
        End If
    Next
    Set FindAllFramesByCaptionPart = col
End Function

'========================
' 入力チェック
'========================
Private Function CheckRange(frm As Object, ByVal nm As String, ByVal lo As Double, ByVal hi As Double, ByVal message As String, ByRef sb As String) As Boolean
    If Not FnHasControl(nm) Then CheckRange = True: Exit Function
    Dim t As String: t = Trim$(frm.Controls(nm).Text & "")
    If t = "" Then CheckRange = True: Exit Function
    If Not IsNumeric(t) Then sb = sb & "・" & message & vbCrLf: CheckRange = False: Exit Function
    Dim v As Double: v = CDbl(t)
    If v < lo Or v > hi Then sb = sb & "・" & message & vbCrLf: CheckRange = False: Exit Function
    CheckRange = True
End Function

Private Function ValidateForm(ByRef errmsg As String) As Boolean
    Dim ok As Boolean: ok = True
    Dim sb As String: sb = ""

    If FnHasControl("txtName") Then If Trim$(Me.Controls("txtName").Text) = "" Then ok = False: sb = sb & "・氏名を入力してください。" & vbCrLf
    If FnHasControl("txtAge") Then
        If Trim$(Me.Controls("txtAge").Text) = "" Or Not IsNumeric(Me.Controls("txtAge").Text) Then
            ok = False: sb = sb & "・年齢を数値で入力してください。" & vbCrLf
        ElseIf val(Me.Controls("txtAge").Text) < 0 Or val(Me.Controls("txtAge").Text) > 120 Then
            ok = False: sb = sb & "・年齢は0～120で入力してください。" & vbCrLf
        End If
    End If

    ' 評価日チェック
    If FnHasControl("txtEDate") Then
        If Not IsDate(Me.Controls("txtEDate").Text) Then
            ok = False: sb = sb & "・評価日を正しい日付（yyyy/mm/dd 等）で入力してください。" & vbCrLf
        End If
    End If

    ok = ok And CheckRange(Me, "txtTenMWalk", 0, 300, "10m歩行（秒）は0～300で入力してください。", sb)
    ok = ok And CheckRange(Me, "txtTUG", 0, 300, "TUG（秒）は0～300で入力してください。", sb)
    ok = ok And CheckRange(Me, "txtFiveSTS", 0, 300, "5回立ち上がり（秒）は0～300で入力してください。", sb)
    ok = ok And CheckRange(Me, "txtSemi", 0, 300, "セミタンデム（秒）は0～300で入力してください。", sb)
    ok = ok And CheckRange(Me, "txtGripR", 0, 120, "握力 右（kg）は0～120で入力してください。", sb)
    ok = ok And CheckRange(Me, "txtGripL", 0, 120, "握力 左（kg）は0～120で入力してください。", sb)

    errmsg = IIf(ok, "", sb)
    ValidateForm = ok
End Function

'=== frmEval：保存ボタン（依存なし・単独で動く版） ====================
'=== 統一保存入口：必ず EvalData へ追記 ===
'Private Sub btnSaveCtl_Click()
   
    'SaveEvaluation_Append_From Me
    

'End Sub

Private Sub cmdSave_Click()
   
    SaveEvaluation_Append_From Me
End Sub


'=== frmEval：前回読込ボタン 完全貼り替え ============================
Private Sub btnLoadPrevCtl_Click()




   
Dim pname As String
On Error Resume Next
pname = Trim$(Me.Controls("txtName").Text)
On Error GoTo 0
If Len(pname) = 0 Then
    MsgBox "氏名を入力してください。", vbExclamation
    Exit Sub
End If

Dim ws As Worksheet: Set ws = EnsureEvalData()
Dim look As Object: Set look = BuildHeaderLookup(ws)



look("IO_Sensory") = HeaderCol_Compat("IO_Sensory", ws)
look("IO_ADL") = HeaderCol_Compat("IO_ADL", ws)
look("IO_MMT") = HeaderCol_Compat("IO_MMT", ws)
look("IO_Tone") = HeaderCol_Compat("IO_Tone", ws)

' ROMは複数列のため次手で別処理


Dim r As Long
r = PickRecentRowByID(ws.Cells(ActiveCell.row, HeaderCol("ID", ws)).value, 5, ws)





Debug.Print "[Compat] IO_Sensory col=" & HeaderCol_Compat("IO_Sensory", ws) & " len=" & Len(ReadStr_Compat("IO_Sensory", r, ws))
Debug.Print "[Compat] IO_ADL     col=" & HeaderCol_Compat("IO_ADL", ws) & " len=" & Len(ReadStr_Compat("IO_ADL", r, ws))
Debug.Print "[Compat] row=" & r


If r <= 0 Then Exit Sub

Application.Run "LoadSensoryFromSheet", ThisWorkbook.Worksheets("EvalData"), r, Me
Application.Run "LoadMMTFromSheet", ThisWorkbook.Worksheets("EvalData"), r, Me
Application.Run "LoadLatestPainNow"
Application.Run "Load_ADL_Latest"


Call modEvalIOEntry.LoadAllSectionsFromSheet(ws, r, Me)

' [Pain-Load] manual wrapper entrypoint (DO NOT REMOVE)
Call LoadLatestPainNow

Me.Repaint



    Exit Sub




End Sub


' 下から遡って氏名一致の「最新?最大5件」を集め、
' 件数=1ならそれを返し、2以上なら番号選択のInputBoxを出す
Private Function FindRowByNameWithPickLocal(ws As Worksheet, nameText As String, Optional maxCount As Long = 5) As Long
    Dim colName As Long, colDate As Long
    colName = modEvalIOEntry.FindColByHeaderExact(ws, "氏名")
    If colName = 0 Then colName = modEvalIOEntry.FindColByHeaderExact(ws, "利用者名")
    If colName = 0 Then colName = modEvalIOEntry.FindColByHeaderExact(ws, "名前")
    If colName = 0 Then Exit Function

    colDate = modEvalIOEntry.FindColByHeaderExact(ws, "評価日")
    If colDate = 0 Then colDate = modEvalIOEntry.FindColByHeaderExact(ws, "記録日")
    If colDate = 0 Then colDate = modEvalIOEntry.FindColByHeaderExact(ws, "更新日")
    If colDate = 0 Then colDate = modEvalIOEntry.FindColByHeaderExact(ws, "作成日")

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, colName).End(xlUp).row
    Dim rows() As Long, cnt As Long, r As Long
    ReDim rows(1 To maxCount)

    For r = lastRow To 2 Step -1
        If ws.Cells(r, colName).value = nameText Then
            cnt = cnt + 1
            rows(cnt) = r
            If cnt = maxCount Then Exit For
        End If
    Next r

    If cnt = 0 Then Exit Function
    If cnt = 1 Then
        FindRowByNameWithPickLocal = rows(1)
        Exit Function
    End If

    Dim disp As String, i As Long, d As Variant
    For i = 1 To cnt
        If colDate > 0 Then
            d = ws.Cells(rows(i), colDate).value
            If IsDate(d) Then
                disp = disp & i & ") " & Format$(d, "yyyy-mm-dd") & "   Row:" & rows(i) & vbCrLf
            Else
                disp = disp & i & ") （日付なし）  Row:" & rows(i) & vbCrLf
            End If
        Else
            disp = disp & i & ") Row:" & rows(i) & vbCrLf
        End If
    Next i

    Dim idx As Variant
    idx = Application.InputBox( _
            Prompt:="同姓同名の直近" & cnt & "件（最新→古い）:" & vbCrLf & disp & vbCrLf & _
                    "番号を入力（1-" & cnt & "、キャンセル=中止）", _
            Type:=1)
    If idx = False Then Exit Function
    If idx >= 1 And idx <= cnt Then
        FindRowByNameWithPickLocal = rows(CLng(idx))
    End If
End Function



'=== 候補一覧を表示して番号入力で1つ選んでもらう ======================
Public Function PickCandidateRowByNameLocal(ByVal ws As Worksheet, _
                                             ByVal look As Object, _
                                             ByVal candidates As Variant, _
                                             ByVal pname As String) As Long
    
    Debug.Print "[ENTER] PickCandidateRowByNameLocal", Timer

    
    If IsEmpty(candidates) Then Exit Function
    If Not IsArray(candidates) Then Exit Function

    Dim pidCol As Long, ageCol As Long, dtCol As Long
    pidCol = RCol(ws, look, "Basic.ID", "ID", "個人ID")
ageCol = RCol(ws, look, "Basic.Age", "年齢")
dtCol = RCol(ws, look, "Basic.EvalDate", "評価日", "記録日", "更新日", "作成日")

    If dtCol = 0 Then dtCol = ResolveColumnLocal(look, "評価日")
    If dtCol = 0 Then dtCol = ResolveColumnLocal(look, "EvalDate")

    Dim lb As Long, ub As Long, cnt As Long
    lb = LBound(candidates): ub = UBound(candidates): cnt = ub - lb + 1
    Debug.Print "[CANDS] name=", pname, " cnt=", cnt, " range=", lb & "-" & ub



    Dim i As Long, r As Long, msg As String, disp As Long
    msg = "同姓同名が見つかりました。読み込むデータを選択してください（番号を入力）。" & vbCrLf & vbCrLf
    For i = lb To ub
        r = candidates(i)
        disp = i - lb + 1
        msg = msg & CStr(disp) & ") "
        If dtCol > 0 Then
            If IsDate(ws.Cells(r, dtCol).value) Then
                msg = msg & Format$(CDate(ws.Cells(r, dtCol).value), "yyyy/mm/dd")
            Else
                msg = msg & CStr(ws.Cells(r, dtCol).value)
            End If
        Else
            msg = msg & "(評価日なし)"
        End If
        If ageCol > 0 Then msg = msg & " | 年齢:" & Trim$(CStr(ws.Cells(r, ageCol).value))
        If pidCol > 0 Then msg = msg & " | ID:" & Trim$(CStr(ws.Cells(r, pidCol).value))
        msg = msg & vbCrLf
    Next i

   ' 入力取得（数値のみ）
Dim sel As Variant
sel = Application.InputBox(msg, "候補選択 - " & pname, Type:=1)

' Cancel / エラー / 非数値 / 空 を弾く（短絡で判定）
If VarType(sel) = vbBoolean Then Exit Function   ' Cancel
If IsError(sel) Then Exit Function               ' まれに CVErr
If Not IsNumeric(sel) Then Exit Function
If Len(CStr(sel)) = 0 Then Exit Function


    Dim n As Long: n = CLng(sel)
    If n < 1 Or n > cnt Then Exit Function

    PickCandidateRowByNameLocal = candidates(lb + n - 1)
End Function


Private Function NzTxt(tb As MSForms.TextBox) As String
    On Error Resume Next
    NzTxt = ""
    If Not tb Is Nothing Then NzTxt = Trim$(tb.Text)
End Function

Private Sub SetComboByValue(ByVal cbo As MSForms.ComboBox, ByVal v As String)
    Dim i As Long, idx As Long: idx = -1
    For i = 0 To cbo.ListCount - 1
        If CStr(cbo.List(i)) = CStr(v) Then idx = i: Exit For
    Next
    If idx >= 0 Then
        cbo.ListIndex = idx
    Else
        If Len(v) > 0 Then cbo.AddItem CStr(v)
        If cbo.ListCount > 0 Then cbo.ListIndex = cbo.ListCount - 1
    End If
End Sub



'=== ここから補助関数群（frmEval ローカル） ============================
Private Function FxGetText(ByVal ctrlName As String) As String
    On Error Resume Next
    FxGetText = Trim$(Me.Controls(ctrlName).Text)
End Function

Private Sub FxSetText(ByVal ctrlName As String, ByVal value As String)
    On Error Resume Next
    Me.Controls(ctrlName).Text = value
End Sub

Private Function GetOrCreateEvalSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("EvalData")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=Sheets(Sheets.Count))
        ws.name = "EvalData"
    End If
    Set GetOrCreateEvalSheet = ws
End Function

Private Function BuildHeaderLookupLocal(ByVal ws As Worksheet) As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 'TextCompare

    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long, k1 As String, k2 As String
    For c = 1 To IIf(lastCol > 0, lastCol, 1)
        k1 = NormalizeKeyLocal(CStr(ws.Cells(1, c).value))
        k2 = NormalizeKeyLocal(CStr(ws.Cells(2, c).value))
        If Len(k1) > 0 Then If Not dict.Exists(k1) Then dict.Add k1, c
        If Len(k2) > 0 Then If Not dict.Exists(k2) Then dict.Add k2, c
    Next
    Set BuildHeaderLookupLocal = dict
End Function

Private Function ResolveColumnLocal(ByVal look As Object, ByVal key As String) As Long
    Dim k As String: k = NormalizeKeyLocal(key)
    If Len(k) = 0 Then Exit Function
    If look.Exists(k) Then ResolveColumnLocal = CLng(look(k))
End Function

Private Function EnsureHeaderColumnLocal(ByVal ws As Worksheet, ByVal look As Object, ByVal key As String) As Long
    Dim col As Long: col = ResolveColumnLocal(look, key)
    If col > 0 Then EnsureHeaderColumnLocal = col: Exit Function

    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol = 1 And Len(CStr(ws.Cells(1, 1).value)) = 0 Then lastCol = 0

    col = lastCol + 1
    ws.Cells(1, col).value = key
    ws.Cells(2, col).value = key
    look(NormalizeKeyLocal(key)) = col
    EnsureHeaderColumnLocal = col
End Function

Private Sub WriteCellByKey(ByVal ws As Worksheet, ByVal look As Object, ByVal row As Long, _
                           ByVal key As String, ByVal val As Variant, ByVal createIfMissing As Boolean)
    Dim col As Long: col = ResolveColumnLocal(look, key)
    If col = 0 And createIfMissing Then
        col = EnsureHeaderColumnLocal(ws, look, key)
    End If
    If col > 0 Then ws.Cells(row, col).value = val
End Sub

Private Function FindLastRowByPIDLocal(ByVal ws As Worksheet, ByVal look As Object, ByVal pid As String) As Long
    Dim idCol As Long: idCol = EnsureHeaderColumnLocal(ws, look, "PatientID")
    Dim tsCol As Long: tsCol = EnsureHeaderColumnLocal(ws, look, "Timestamp")
    Dim dtCol As Long: dtCol = EnsureHeaderColumnLocal(ws, look, "Basic.EvalDate")

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, idCol).End(xlUp).row
    Dim r As Long, pick As Long, best As Date, curTs As Date, curDt As Date

    For r = 3 To lastRow
        If CStr(ws.Cells(r, idCol).value) = pid Then
            curTs = 0: curDt = 0
            On Error Resume Next
            curTs = CDate(ws.Cells(r, tsCol).value)
            curDt = CDate(ws.Cells(r, dtCol).value)
            On Error GoTo 0
            If curTs > 0 Then
                If curTs > best Then best = curTs: pick = r
            ElseIf curDt > 0 Then
                If curDt > best Then best = curDt: pick = r
            End If
        End If
    Next
    FindLastRowByPIDLocal = pick
End Function

'=== 氏名で最新行を探す（ID版の完全互換ロジック） =====================
Private Function FindLastRowByNameLocal(ByVal ws As Worksheet, _
                                        ByVal look As Object, _
                                        ByVal pname As String) As Long
    ' 見出しの列位置（無ければ作成して揃える：ID版と同じ方針）
    Dim nameCol As Long: nameCol = ResolveColOrCreate(ws, look, "Basic.Name", "氏名", "Name")
    Dim tsCol As Long:   tsCol = ResolveColOrCreate(ws, look, "Timestamp")
    Dim dtCol As Long:   dtCol = ResolveColOrCreate(ws, look, "Basic.EvalDate", "評価日", "EvalDate")

    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.Count, nameCol).End(xlUp).row
    Dim r As Long, pick As Long, best As Date, curTs As Date, curDt As Date

    For r = 3 To lastRow
        If KeyNormalize(ws.Cells(r, nameCol).value) = KeyNormalize(pname) Then

            curTs = 0: curDt = 0
            On Error Resume Next
            curTs = CDate(ws.Cells(r, tsCol).value)
            curDt = CDate(ws.Cells(r, dtCol).value)
            On Error GoTo 0
            If curTs > 0 Then
                If curTs > best Then best = curTs: pick = r
            ElseIf curDt > 0 Then
                If curDt > best Then best = curDt: pick = r
            End If
        End If
    Next
    FindLastRowByNameLocal = pick
End Function
'====================================================================


Private Function NextDataRowLocal(ByVal ws As Worksheet) As Long
    Dim r As Long: r = ws.Cells(ws.rows.Count, 1).End(xlUp).row
    If r < 3 Then r = 2
    NextDataRowLocal = r + 1
End Function

Private Function GeneratePIDLocal() As String
    GeneratePIDLocal = "PID-" & Format(Now, "yyyymmdd-hhnnss")
End Function

Private Function NormalizeKeyLocal(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, "　", " ")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    NormalizeKeyLocal = LCase$(s)
End Function
'=== 補助関数群 ここまで ===============================================

Private Sub btnCloseCtl_Click()
    Unload Me
End Sub


Private Sub SetImeRecursive(container As Object)
    Dim ctl As Control
    For Each ctl In container.Controls
        If TypeName(ctl) = "TextBox" Then ctl.IMEMode = fmIMEModeHiragana

        Select Case TypeName(ctl)
            Case "Frame", "UserForm"
                SetImeRecursive ctl

            Case "MultiPage"
                Dim p As MSForms.Page
                For Each p In ctl.Pages          ' ★ Pages を列挙するのが重要
                    SetImeRecursive p
                Next
        End Select
    Next
End Sub

Private Sub FixRestNRS_Once()
    Dim L As Control, c As Control
    On Error Resume Next
    Set c = Me.Controls("cmbNRS_Move")                  ' 動作時NRSのコンボ
    If c Is Nothing Then Exit Sub

    ' 近い高さにあるラベルを探す（見つからなければ新規に作る）
    For Each L In Me.Controls
        If TypeName(L) = "Label" Then
            If L.caption = "安静時NRS" Or (Abs(L.Top - c.Top) <= 20 And L.left < c.left) Then
                Exit For
            End If
        End If
    Next
    If L Is Nothing Then
        Set L = c.parent.Controls.Add("Forms.Label.1", "lblNRS_Rest", True)
    End If

    ' 表示・位置・サイズを確定
    L.caption = "安静時NRS"
    L.Visible = True
    L.WordWrap = False
    L.Width = 72
    L.Top = c.Top
    L.left = c.left - (L.Width + 6)
    L.ZOrder 0
End Sub










Private Sub UserForm_Layout()
    On Error Resume Next
    LayoutPosture
End Sub


'=== 追加：MultiPageの既定ページを掃除（"Page*" を全部削除） ===
Private Sub CleanDefaultPages(mp As MSForms.MultiPage)
    On Error Resume Next
    Dim i As Long
    ' キャプションが "Page" で始まるページを後ろから削除
    For i = mp.Pages.Count - 1 To 0 Step -1
        If left$(mp.Pages(i).caption, 4) = "Page" Then
            mp.Pages.Remove i
        End If
    Next
End Sub


' 指定キャプションのボタンを再帰で探す
Private Function FindButtonByCaption(container As Object, ByVal cap As String) As MSForms.CommandButton
    Dim c As Object, hit As MSForms.CommandButton
    For Each c In container.Controls
        If TypeName(c) = "CommandButton" Then
            If CStr(c.caption) = cap Then
                Set FindButtonByCaption = c
                Exit Function
            End If
        End If
        If TypeOf c Is MSForms.Frame Or TypeOf c Is MSForms.MultiPage Or TypeName(c) = "Page" Then
            Set hit = FindButtonByCaption(c, cap)
            If Not hit Is Nothing Then Set FindButtonByCaption = hit: Exit Function
        End If
    Next
End Function

Private Sub HookHeaderButtons()
    On Error Resume Next
    Set btnHdrSave = Nothing
    Set btnHdrLoadPrev = Nothing

    ' まずキャプション部分一致で
    '=== まずキャプション一致（定数で厳密に） ===
Const CAP_SAVE As String = "シートへ保存"          ' ← cap=[ ] の中身だけ
Const CAP_LOAD As String = "前回の値を読み込む"    ' ← cap=[ ] の中身だけ

Debug.Print "[TEST] 保存like:", TypeName(FindButtonByCaptionLike(Me, "保存"))
Debug.Print "[TEST] 読み込like:", TypeName(FindButtonByCaptionLike(Me, "読み込"))


Set btnHdrSave = FindButtonByCaptionLike(Me, CAP_SAVE)
Set btnHdrLoadPrev = FindButtonByCaptionLike(Me, CAP_LOAD)


    If btnHdrLoadPrev Is Nothing Then Set btnHdrLoadPrev = FindButtonByCaptionLike(Me, "読")

    ' 見つからなければ最上段の右側２つを採用
    If (btnHdrSave Is Nothing) Or (btnHdrLoadPrev Is Nothing) Then
        FindHeaderButtonsByPosition Me, btnHdrSave, btnHdrLoadPrev
    End If

    Debug.Print "[HOOK] save=", IIf(btnHdrSave Is Nothing, "NG", "OK"), _
                "    load=", IIf(btnHdrLoadPrev Is Nothing, "NG", "OK")
End Sub





'=== ボタンをキャプション部分一致で探す（Frame/MultiPage/Page を再帰）===
Public Function FindButtonByCaptionLike(container As Object, _
                                        ByVal needle As String) As Object
    On Error GoTo SafeExit

    Dim c  As Object
    Dim pg As MSForms.Page
    Dim hit As Object

    ' MultiPage は Pages 経由で潜る（ここが重要）
    If TypeName(container) = "MultiPage" Then
        For Each pg In container.Pages
            Set hit = FindButtonByCaptionLike(pg, needle)
            If Not hit Is Nothing Then
                Set FindButtonByCaptionLike = hit
                Exit Function
            End If
        Next
        Exit Function
    End If

    ' それ以外は Controls を走査
    For Each c In container.Controls
        If TypeName(c) = "CommandButton" Then
            If InStr(Replace$(c.caption, vbCrLf, ""), needle) > 0 Then
                Set FindButtonByCaptionLike = c
                Exit Function
            End If
        ElseIf TypeName(c) = "Frame" Or TypeName(c) = "Page" Then
            Set hit = FindButtonByCaptionLike(c, needle)
            If Not hit Is Nothing Then
                Set FindButtonByCaptionLike = hit
                Exit Function
            End If
        End If
    Next

SafeExit:
End Function


'=== 位置でヘッダ行のボタンを拾う（最上段の右側 2 個を採用）===
Private Sub GatherButtons(container As Object, ByRef arr As Collection)
    Dim c  As Object
    Dim pg As MSForms.Page

    ' MultiPage は Pages を再帰
    If TypeName(container) = "MultiPage" Then
        For Each pg In container.Pages
            GatherButtons pg, arr
        Next
        Exit Sub
    End If

    ' それ以外は Controls
    For Each c In container.Controls
        If TypeName(c) = "CommandButton" Then arr.Add c
        If TypeName(c) = "Frame" Or TypeName(c) = "Page" Then
            GatherButtons c, arr
        End If
    Next
End Sub


Private Sub FindHeaderButtonsByPosition(container As Object, _
        ByRef bSave As MSForms.CommandButton, ByRef bLoad As MSForms.CommandButton)
    Dim arr As New Collection, i As Long
    GatherButtons container, arr
    If arr.Count = 0 Then Exit Sub

    Dim minTop As Single: minTop = 1E+20
    For i = 1 To arr.Count
        If arr(i).Top < minTop Then minTop = arr(i).Top
    Next

    Dim cand As New Collection
    For i = 1 To arr.Count
        If arr(i).Top <= minTop + 10 Then cand.Add arr(i)   '最上段±10px
    Next
    ' キーワードで優先判定
    For i = 1 To cand.Count
        Dim cap As String: cap = Replace(CStr(cand(i).caption), vbCrLf, "")
        If InStr(cap, "保存") > 0 Then Set bSave = cand(i)
        If InStr(cap, "読") > 0 Or InStr(cap, "込") > 0 Then Set bLoad = cand(i)
    Next
    ' まだ空いていたら右側２つを割り当て
    Dim right1 As MSForms.CommandButton, right2 As MSForms.CommandButton
    For i = 1 To cand.Count
        If right1 Is Nothing Or cand(i).left > right1.left Then
            Set right2 = right1
            Set right1 = cand(i)
        ElseIf right2 Is Nothing Or cand(i).left > right2.left Then
            Set right2 = cand(i)
        End If
    Next
    If bSave Is Nothing Then Set bSave = right1
    If bLoad Is Nothing Then Set bLoad = right2
End Sub



'=== 一覧を出す入口（公開） ===
Public Sub Debug_ListButtons()
    DumpButtonsProc Me
End Sub

'=== ボタン列挙（MultiPage対応版） ===
Private Sub DumpButtonsProc(container As Object)
    Dim c As Control
    Dim pg As MSForms.Page

    If TypeName(container) = "MultiPage" Then
        'MultiPage は Pages 配下を回す
        For Each pg In container.Pages
            For Each c In pg.Controls
                If TypeName(c) = "CommandButton" Then
                    Debug.Print "Type=CommandButton, cap=[" & c.caption & _
                                "], Top=" & c.Top & ", Left=" & c.left
                End If
                If TypeName(c) = "Frame" Or TypeName(c) = "MultiPage" Then
                    DumpButtonsProc c
                End If
            Next
        Next
    Else
        '通常のコンテナ（UserForm / Frame / Page など）
        For Each c In container.Controls
            If TypeName(c) = "CommandButton" Then
                Debug.Print "Type=CommandButton, cap=[" & c.caption & _
                            "], Top=" & c.Top & ", Left=" & c.left
            End If
            If TypeName(c) = "Frame" Or TypeName(c) = "MultiPage" Then
                DumpButtonsProc c
            End If
        Next
    End If
End Sub



' ========= ここから貼る（cmdLoadPrev_Click 全体）=========
Private Sub cmdLoadPrev_Click()
Debug.Print "[ENTER] cmdLoadPrev_Click", Timer


    Dim ws As Worksheet: Set ws = modSchema.GetEvalDataSheet()

    ' 1) 氏名をフォームから取得（ラベル拾い）
    Dim frm As MSForms.Frame
    Dim pname As String
    Set frm = modEvalIOEntry.GetBasicInfoFrame(Me)
    pname = GetTextByLabelInFrame(frm, "氏名")
    If Trim$(pname) = "" Then
        MsgBox "氏名が空です。読み込めません。", vbExclamation
        Exit Sub
    End If

    ' 2) 参照列を準備（存在すれば使う。なければスキップでOK）
    Dim look As Object: Set look = CreateObject("Scripting.Dictionary")
    look.CompareMode = 1
   ' --- 見出しの列位置を look に直書きで入れる（未定義関数は使わない） ---
look.RemoveAll
look.CompareMode = 1  ' vbTextCompare

' 氏名
look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.Name")
If look("Basic.Name") = 0 Then look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "氏名")
If look("Basic.Name") = 0 Then look("Basic.Name") = modEvalIOEntry.FindColByHeaderExact(ws, "Name")

' ID（候補表示用に使うだけ）
look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.ID")
If look("Basic.ID") = 0 Then look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "BasicInfo_ID")
If look("Basic.ID") = 0 Then look("Basic.ID") = modEvalIOEntry.FindColByHeaderExact(ws, "ID")

' 年齢（候補表示用）
look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.Age")
If look("Basic.Age") = 0 Then look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "年齢")
If look("Basic.Age") = 0 Then look("Basic.Age") = modEvalIOEntry.FindColByHeaderExact(ws, "Age")

' 評価日（候補表示用）
look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "Basic.EvalDate")
If look("Basic.EvalDate") = 0 Then look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "評価日")
If look("Basic.EvalDate") = 0 Then look("Basic.EvalDate") = modEvalIOEntry.FindColByHeaderExact(ws, "EvalDate")


    ' 3) 名前で探索（複数なら候補番号を選ばせる）
  ' ③ 名前で行番号を特定
Dim r As Long
r = FindRowByNameWithPickLocal(ws, pname)


If r <= 0 Then
    MsgBox "前回の値が見つかりません。", vbInformation
    Exit Sub
End If

' ★氏名一致ガード（選択行が入力名と一致しなければ中止）
Dim cName As Long
cName = modEvalIOEntry.FindColByHeaderExact(ws, "氏名")
If cName = 0 Then cName = modEvalIOEntry.FindColByHeaderExact(ws, "利用者名")
If cName = 0 Then cName = modEvalIOEntry.FindColByHeaderExact(ws, "名前")
If cName = 0 Then
    MsgBox "氏名列が見つかりません。", vbExclamation
    Exit Sub
End If
If StrComp(CStr(ws.Cells(r, cName).value), pname, vbTextCompare) <> 0 Then
    MsgBox "選択行の氏名が「" & pname & "」と一致しません。読み込みを中止します。", vbExclamation
    Exit Sub
End If


' 見つかったら黙って読み込み
Call modEvalIOEntry.LoadAllSectionsFromSheet(ws, r, Me)



End Sub





' 保存ボタンクリック → 追記保存
'Private Sub btnHdrSave_Click()
    'Debug.Print "[HOOK] btnHdrSave_Click"
    'SaveEvaluation_Append_From Me
'End Sub






'==== UserForm コードモジュール（fraDynPainBox が載っているフォーム）====

Private Sub UserForm_Initialize()
Call LegacyInit: Debug.Print "[PostInit] CtlCount=" & Me.Controls.Count

Call AddPainQualUI
Call AddPainFactorsUI
Call AddVASUI: Call WireVAS
Call AddPainCourseUI
Call AddPainSiteUI
Call ArrangePainLayout
Call RemoveLegacyPainUI



  If Not mPainLayoutDone Then
        TidyPainBoxes
        mPainLayoutDone = True
    End If
    
    TidyPainBoxes        ' ← 右列(誘因・軽減因子)の恒久配置
    TidyPainCourse       ' ← ★追加：経過・時間の変化の恒久配置
    Me.WidenAndTidyPainCourse
 
   
    
#If APP_DEBUG Then
    Debug.Print "[Init] frmEval"
#End If
    Me.TidyPainUI_Once

If Not mPainTidyBusy Then
    TidyPainUI_Once
    DoEvents
    ClearPainUI Me   ' ← 起動時は空で開始（読み込みは手動で）
End If


End Sub



   
   
   
   
   
   Private Sub FillNRS(ByVal cmb As MSForms.ComboBox)
    Dim i As Long
    cmb.Clear
    For i = 0 To 10
        cmb.AddItem CStr(i)
    Next
    cmb.ListIndex = 0
    cmb.Style = fmStyleDropDownList
    cmb.MatchRequired = True
End Sub
'=== frmEval のコードモジュールに貼る（ここまで） ===





Private Sub LegacyInit()
    Set mMPHooks = New Collection
    Set mTxtHooks = New Collection

SetupLayout

    Me.caption = "評価フォーム"
Me.ScrollBars = fmScrollBarsNone

' 画面サイズに合わせて上限をかける（最小変更）
Const MARGIN_W As Single = 80
Const MARGIN_H As Single = 140

Dim initW As Single, initH As Single
initW = Application.UsableWidth - 80
initH = Application.UsableHeight - 140
If initW < FWIDTH + 60 Then initW = FWIDTH + 60
If initW > 1200 Then initW = 1200
If initH < 640 Then initH = 640
If initH > 820 Then initH = 820
Me.Width = initW
Me.Height = initH
Me.StartUpPosition = 1      ' CenterOwner（任意：中央に出したい場合）



    ' ルート MultiPage
    Set mp = Me.Controls.Add("Forms.MultiPage.1")
    With mp
        .left = 6: .Top = 6
        .Width = Me.InsideWidth - 12
        .Height = Me.InsideHeight - 60
        .Style = fmTabStyleTabs
    End With
    ' 安全策：最低2ページを保証（環境差対策）
    If mp.Pages.Count = 0 Then mp.Pages.Add: mp.Pages.Add

    ' 先頭2枚は既存
mp.Pages(0).caption = "基本情報"
mp.Pages(1).caption = "姿勢評価"

' ←ここで「身体機能評価」を先に追加
Dim pgPhys  As MSForms.Page: Set pgPhys = mp.Pages.Add: pgPhys.caption = "身体機能評価"

' 残りの親タブ
Dim pgMove  As MSForms.Page: Set pgMove = mp.Pages.Add: pgMove.caption = "日常生活動作"
Dim pgTests As MSForms.Page: Set pgTests = mp.Pages.Add: pgTests.caption = "テスト・評価"
Dim pgWalk  As MSForms.Page: Set pgWalk = mp.Pages.Add: pgWalk.caption = "歩行評価"
Dim pgCog   As MSForms.Page: Set pgCog = mp.Pages.Add: pgCog.caption = "認知・精神"

' --- ホスト変数の宣言（ここを追加）---
' --- ホスト変数の宣言 ---
Dim hostBasic As MSForms.Frame
Dim hostPost  As MSForms.Frame   ' ← 旧 hostBody を使っていたら置換
Dim hostPhys  As MSForms.Frame
Dim hostMove  As MSForms.Frame
Dim hostTests As MSForms.Frame
Dim hostWalk  As MSForms.Frame
Dim hostCog   As MSForms.Frame


' --- ここから既存のホスト生成 ---
Set hostBasic = CreateScrollHost(mp.Pages(0))
Set hostPost = CreateScrollHost(mp.Pages(1))
Set hostPhys = CreateScrollHost(pgPhys)
Set hostMove = CreateScrollHost(pgMove)
Set hostTests = CreateScrollHost(pgTests)
Set hostWalk = CreateScrollHost(pgWalk)
Set hostCog = CreateScrollHost(pgCog)



    
 Call modPhysEval.EnsurePhysicalFunctionTabs_Under(Me, mp)
    
    
    
    
' --- 迷子の mpADL を全消去（保険） ---
Trace "RemoveAllMpADL()", "Initialize"
RemoveAllMpADL
Trace "RemoveAllMpADL() done", "Initialize"


' --- mpADL の器を用意（ページ0と1を作る） ---
Trace "EnsureBI_IADL() call", "Initialize"
Dim mpADL As MSForms.MultiPage
Set mpADL = EnsureBI_IADL()
Trace "EnsureBI_IADL() returned; pages=" & mpADL.Pages.Count, "Initialize"


' --- 起居動作ページのUIを作る ---
Trace "BuildKyoOnADL Page(2) start", "Initialize"
BuildKyoOnADL mpADL.Pages(2)
Trace "BuildKyoOnADL Page(2) end", "Initialize"



' 初期表示はBIでOKなら 0 のまま
mpADL.value = 0


' （任意）IADL備考のIME再設定
ApplyImeToIADLNote

' --- 下に続く nextTop の更新など ---
Trace "update nextTop start", "Initialize"

nextTop = mpADL.Top + mpADL.Height + 10
hostMove.ScrollHeight = nextTop + 10

Trace "update nextTop done; mpADL.Top=" & mpADL.Top & _
      ", mpADL.Height=" & mpADL.Height & _
      ", nextTop=" & nextTop, "Initialize"


Dim y As Single, cboTmp As MSForms.ComboBox



    '================ テスト・評価 ================
    Trace "TESTS start", "Init"
    
    nextTop = pad
    Dim fTests As MSForms.Frame: Set fTests = CreateFrameP(hostTests, "テスト・評価（秒=小数2桁・握力=小数1桁・0以上）", 150)
    y = 22
    CreateLabel fTests, "10m歩行（秒）", COL_LX, y: CreateTextBox fTests, COL_LX + LBLW + 20, y, 80, 0, False, "txtTenMWalk", "Test.10m": NL y
    CreateLabel fTests, "TUG（秒）", COL_LX, y: CreateTextBox fTests, COL_LX + LBLW + 20, y, 80, 0, False, "txtTUG", "Test.TUG"
    CreateLabel fTests, "5回立ち上がり（秒）", COL_RX, 22: CreateTextBox fTests, COL_RX + LBLW + 60, 22, 80, 0, False, "txtFiveSTS", "Test.5xSTS"
    CreateLabel fTests, "セミタンデム（秒）", COL_RX, 46: CreateTextBox fTests, COL_RX + LBLW + 60, 46, 80, 0, False, "txtSemi", "Test.Semi"
    CreateLabel fTests, "握力 右（kg）", COL_LX, 94: CreateTextBox fTests, COL_LX + LBLW + 20, 94, 80, 0, False, "txtGripR", "Grip.R"
    CreateLabel fTests, "握力 左（kg）", COL_RX, 94: CreateTextBox fTests, COL_RX + LBLW + 40, 94, 80, 0, False, "txtGripL", "Grip.L"
    ResizeFrameToContent fTests, 120

    Trace "TESTS end", "Init"

    
    '================ 歩行評価（自立度 / RLA） ================
Trace "WALK start", "Init"

Set mpWalk = hostWalk.Controls.Add("Forms.MultiPage.1")

' 変数宣言は With の外でOK
Dim w As Single, h As Single

With mpWalk
    .left = 0
    .Top = 0

    ' 内寸ベースで算出し、下限を付けてクランプ
    w = hostWalk.InsideWidth - 12:  If w < 200 Then w = 200
    h = hostWalk.InsideHeight - 12: If h < 150 Then h = 150

    .Width = w
    .Height = h
    .Style = fmTabStyleTabs
End With

' ページ(0),(1)を触る前に2枚保証
Do While mpWalk.Pages.Count < 2
    mpWalk.Pages.Add
Loop
mpWalk.Pages(0).caption = "自立度"
mpWalk.Pages(1).caption = "RLA"


    Dim hostWalkGait As MSForms.Frame
    Set hostWalkGait = mpWalk.Pages(0).Controls.Add("Forms.Frame.1")
    With hostWalkGait
    .caption = ""
    .left = 0: .Top = 0
    .Width = mpWalk.Width - 12
    Dim tGait As Single: tGait = mpWalk.Height - 30
    If tGait < 120 Then tGait = 120     ' ← ここを t → tGait に
    .Height = tGait                      ' ← ここも t → tGait に
    .ScrollBars = fmScrollBarsNone
End With


    nextTop = pad
    Dim fGait As MSForms.Frame: Set fGait = CreateFrameP(hostWalkGait, "歩行評価（自立度）", 90)
    y = 22
    Dim rowH As Single: rowH = 28
    
    CreateLabel fGait, "歩行自立度", COL_LX, y
    Dim cboGait As MSForms.ComboBox: Set cboGait = CreateCombo(fGait, COL_LX + LBLW, y, 500, , "Gait.自立度")
    cboGait.List = MakeList("完全自立,修正自立（補助具使用）,監視・見守り,軽介助（25%未満）,中等度介助（25-50%）,重介助（50%以上）,全介助")
    ResizeFrameToContent fGait, y + rowH

    Dim hostWalkRLA As MSForms.Frame
    Set hostWalkRLA = mpWalk.Pages(1).Controls.Add("Forms.Frame.1")
    With hostWalkRLA: .caption = "": .left = 0: .Top = 0: .Width = mpWalk.Width - 12: .Height = mpWalk.Height - 30: .ScrollBars = fmScrollBarsNone: End With

    Dim mpRLA As MSForms.MultiPage
    Set mpRLA = hostWalkRLA.Controls.Add("Forms.MultiPage.1")
    With mpRLA
        .left = 0: .Top = 0
        .Width = hostWalkRLA.Width - 6
        .Height = hostWalkRLA.Height - 6
        .Style = fmTabStyleTabs
    End With
    mpRLA.Pages(0).caption = "立脚期（IC-TSt）"
    mpRLA.Pages(1).caption = "遊脚期（PSw-TSw）"

    Dim hostRLAStance As MSForms.Frame
    Set hostRLAStance = mpRLA.Pages(0).Controls.Add("Forms.Frame.1")
With hostRLAStance
    .caption = ""
    .left = 0: .Top = 0
    .Width = mpRLA.Width - 12
    Dim tStance As Single: tStance = mpRLA.Height - 30
    If tStance < 120 Then tStance = 120
    .Height = tStance
    .ScrollBars = fmScrollBarsNone
End With

    nextTop = pad
    Dim fRLA1 As MSForms.Frame: Set fRLA1 = CreateFrameP(hostRLAStance, "RLA歩行周期（IC / LR / MSt / TSt）", 280)
    Build_RLA_ChecksPart fRLA1, "stance": ResizeFrameToContent fRLA1, 260

    Dim hostRLASwing As MSForms.Frame
    Set hostRLASwing = mpRLA.Pages(1).Controls.Add("Forms.Frame.1")
With hostRLASwing
    .caption = ""
    .left = 0: .Top = 0
    .Width = mpRLA.Width - 12
    Dim tSwing As Single: tSwing = mpRLA.Height - 30
    If tSwing < 120 Then tSwing = 120
    .Height = tSwing
    .ScrollBars = fmScrollBarsNone
End With


    nextTop = pad
    Dim fRLA2 As MSForms.Frame: Set fRLA2 = CreateFrameP(hostRLASwing, "RLA歩行周期（PSw / ISw / MSw / TSw）", 280)
    Build_RLA_ChecksPart fRLA2, "swing": ResizeFrameToContent fRLA2, 260

    
    
    Trace "WALK end", "Init"



    '================ 認知・精神 ================
   Trace "COG start", "Init"
    
    nextTop = pad
    Dim fCog As MSForms.Frame: Set fCog = CreateFrameP(hostCog, "認知機能・精神面", 110)
    y = 22
    CreateLabel fCog, "認知機能レベル", COL_LX, y
    Dim cboCog As MSForms.ComboBox: Set cboCog = CreateCombo(fCog, COL_LX + LBLW, y, 160, , "Cognition.Level")
    cboCog.List = MakeList("正常,軽度低下,中等度低下,高度低下")
    CreateLabel fCog, "精神面", COL_RX, y
    Dim cboPsy As MSForms.ComboBox: Set cboPsy = CreateCombo(fCog, COL_RX + LBLW, y, 160, , "Psych.Status")
    cboPsy.List = MakeList("安定,不安傾向,抑うつ傾向,その他")
    CreateLabel fCog, "備考", COL_LX, y + 28
    CreateTextBox fCog, COL_LX + LBLW, y + 26, 610, 50, True, , "Cognition.備考"
    ResizeFrameToContent fCog, y + 26 + 50
    
    Trace "COG end", "Init"




    '--- 下部の「閉じる」 ---
    Trace "CLOSE start", "Init"

Set btnCloseCtl = Me.Controls.Add("Forms.CommandButton.1")
With btnCloseCtl
    .caption = "閉じる"
    .Width = 60
    .Height = 26
    .left = Me.InsideWidth - .Width - 20
    .Top = nextTop + 20
    .name = "btnCloseCtl"
End With
Me.ScrollBars = fmScrollBarsVertical
Me.ScrollHeight = nextTop + 120

Trace "CLOSE end", "Init"



RecalcBI



    
    

    '================ 基本情報：全面レイアウト ================
    nextTop = pad
  Dim fBasic As MSForms.Frame: Set fBasic = CreateFrameP(hostBasic, "基本情報", 360)
    Set fBasicRef = fBasic
    y = 22

    ' --- 最上段：ユーティリティ行 ---
    Dim chkDelta As MSForms.CheckBox
    Set chkDelta = CreateCheck(fBasic, "変更点のみ保存（空欄は前回値を引継ぎ）", COL_LX, 6, "chkDeltaOnly", "Delta.Only")
    chkDelta.AutoSize = True: chkDelta.WordWrap = False

    Set btnLoadPrevCtl = fBasic.Controls.Add("Forms.CommandButton.1")
    With btnLoadPrevCtl
        .caption = "前回の値を読み込む": .Accelerator = "L"
        .Width = 180: .Height = 24: .name = "btnLoadPrevCtl"
    End With
    Set btnSaveCtl = fBasic.Controls.Add("Forms.CommandButton.1")
    With btnSaveCtl
        .caption = "シートへ保存": .Accelerator = "S"
        .Width = 120: .Height = 24: .name = "btnSaveCtl"
    End With
    PositionTopRightButtons fBasic
    NL y, 1

    ' 行1：ID / 評価日 / 評価者（小さめ）
    CreateLabel fBasic, "ID", COL_LX, y
    CreateTextBox fBasic, COL_LX + LBLW, y, 120, 0, False, "txtPID", "PatientID"
    CreateLabel fBasic, "評価日", COL_RX, y
    Dim tbED As MSForms.TextBox: Set tbED = CreateTextBox(fBasic, COL_RX + LBLW, y, 120, 0, False, "txtEDate", "EvalDate")
    tbED.Text = Format(Date, "yyyy/mm/dd")
    CreateLabel fBasic, "評価者", COL_RX + LBLW + 130, y
    Dim tbEva As MSForms.TextBox: Set tbEva = CreateTextBox(fBasic, COL_RX + LBLW + 180, y, 90, 0, False, "txtEvaluator", "Basic.Evaluator")
    tbEva.Font.Size = 8
    NL y

    ' 行2：氏名 / 年齢 / 性別
    CreateLabel fBasic, "氏名", COL_LX, y
    CreateTextBox fBasic, COL_LX + LBLW, y, 200, 0, False, "txtName", "Basic.Name"
    CreateLabel fBasic, "年齢", COL_RX, y
    CreateTextBox fBasic, COL_RX + LBLW, y, 60, 0, False, "txtAge", "Basic.Age"
    CreateLabel fBasic, "性別", COL_RX + LBLW + 70, y
    Dim cboSex As MSForms.ComboBox: Set cboSex = CreateCombo(fBasic, COL_RX + LBLW + 110, y, 90, "cboSex", "Basic.Gender")
    cboSex.List = MakeList("男性,女性,その他,不明")
    NL y

    ' 行3：主診断 / 発症日
    CreateLabel fBasic, "主診断", COL_LX, y
    CreateTextBox fBasic, COL_LX + LBLW, y, 260, 0, False, "txtDx", "Basic.PrimaryDx"
    CreateLabel fBasic, "発症日", COL_RX, y
    CreateTextBox fBasic, COL_RX + LBLW, y, 120, 0, False, "txtOnset", "Basic.OnsetDate"
    NL y

    ' 行4：生活状況 / 要介護度
    CreateLabel fBasic, "生活状況", COL_LX, y
    CreateTextBox fBasic, COL_LX + LBLW, y, 220, 0, False, "txtLiving", "Basic.Living"
    CreateLabel fBasic, "要介護度", COL_RX, y
    Dim cboLev As MSForms.ComboBox: Set cboLev = CreateCombo(fBasic, COL_RX + LBLW, y, 150, "cboCare", "Basic.CareLevel")
    cboLev.List = MakeList("要支援1,要支援2,要介護1,要介護2,要介護3,要介護4,要介護5")
    NL y

    ' 行5：障害高齢者／認知症高齢者（ラベル個別幅）
    Dim LBLW_LONG_LEFT As Long:  LBLW_LONG_LEFT = 150
    Dim LBLW_LONG_RIGHT As Long: LBLW_LONG_RIGHT = 170

    CreateLabel fBasic, "障害高齢者の日常生活自立度", COL_LX, y, LBLW_LONG_LEFT
    Dim cboEL As MSForms.ComboBox
    Set cboEL = CreateCombo(fBasic, COL_LX + LBLW_LONG_LEFT + 6, y, 180, "cboElder", "Basic.ElderlyLevel")
    cboEL.List = MakeList("自立,J1,J2,A1,A2,B1,B2,C1,C2")

    CreateLabel fBasic, "認知症高齢者の日常生活自立度", COL_RX, y, LBLW_LONG_RIGHT
    Dim cboDL As MSForms.ComboBox
    Set cboDL = CreateCombo(fBasic, COL_RX + LBLW_LONG_RIGHT + 6, y, 160, "cboDementia", "Basic.DementiaLevel")
    cboDL.List = MakeList("自立,I,IIa,IIb,IIIa,IIIb,IV,M")
    NL y, 1

    ' 補助具／リスク（2列）
    NL y, 1
    Dim frAssist As MSForms.Frame, frRisk As MSForms.Frame
    Dim ASSISTIVE_CSV As String: ASSISTIVE_CSV = "杖,シルバーカー,歩行器,車いす,短下肢装具,介助ベルト,手すり,スロープ"
    Dim RISK_CSV As String: RISK_CSV = "転倒,誤嚥,失禁,褥瘡,低栄養,徘徊,せん妄,ADL低下"

    Set frAssist = BuildCheckFrame(fBasic, "補助具", COL_LX, y, 370, MakeList(ASSISTIVE_CSV), "AssistiveGroup")
    Set frRisk = BuildCheckFrame(fBasic, "リスク", COL_RX, y, 370, MakeList(RISK_CSV), "RiskGroup")

    Dim nextY As Single
    nextY = Application.WorksheetFunction.Max(frAssist.Top + frAssist.Height, frRisk.Top + frRisk.Height)
    y = nextY + 8

    ' Needs（左右2カラム）
    Dim needsH As Single: needsH = 36
    CreateLabel fBasic, "患者Needs", COL_LX, y
    CreateTextBox fBasic, COL_LX + LBLW, y, 270, needsH, True, "txtNeedsPt", "Needs.Patient"
    CreateLabel fBasic, "家族Needs", COL_RX, y
    CreateTextBox fBasic, COL_RX + LBLW, y, 270, needsH, True, "txtNeedsFam", "Needs.Family"
    y = y + needsH + 10

    ResizeFrameToContent fBasic, y
    
    
    ' レイアウト＆タブ順
    FitLayout
    If Not fBasicRef Is Nothing Then PositionTopRightButtons fBasicRef
    ResetTabOrder

    ' 初期の保存ボタン活性状態を反映
    RefreshSaveEnabled
    Me.Controls("btnSaveCtl").Enabled = True  ' ← 一旦、保存ボタンを常時有効化
    
    

    '================ 姿勢評価（変形要因は備考へ） ================
    nextTop = pad
    Dim fPost As MSForms.Frame
    Set fPost = CreateFrameP(hostPost, "姿勢評価（変形要因は備考へ）", 200)

    Dim yP As Single: yP = 22

    ' 1行目
    CreateCheck fPost, "頭部前方突出", COL_LX, yP, , "Posture.頭部前方突出"
    CreateCheck fPost, "円背", COL_LX + 150, yP, , "Posture.円背"
    CreateCheck fPost, "側弯", COL_LX + 300, yP, , "Posture.側弯"
    CreateLabel fPost, "骨盤傾斜", COL_RX, yP - 2
    Dim cboPel As MSForms.ComboBox
    Set cboPel = CreateCombo(fPost, COL_RX + LBLW, yP - 2, 120, , "Posture.骨盤傾斜")
    cboPel.List = MakeList("前傾,後傾,正常,不明")
    NL yP

    ' 2行目
    CreateCheck fPost, "体幹回旋", COL_LX, yP, , "Posture.体幹回旋"
    CreateCheck fPost, "反張膝", COL_LX + 150, yP, , "Posture.反張膝"

    ' 備考（右上）
    CreateLabel fPost, "備考", COL_RX, yP - 2
    CreateTextBox fPost, COL_RX + LBLW + 10, yP - 4, 190, 50, True, "", "Posture.備考"

    NL yP, 3
    ResizeFrameToContent fPost, yP

    nextTop = fPost.Top + fPost.Height + 6

    '================ 関節拘縮（右・左）＋備考 ================
    Dim fCon As MSForms.Frame: Set fCon = CreateFrameP(hostPost, "関節拘縮（右・左）＋備考", 180)
    Dim y0 As Single: y0 = 22
    y = y0

    ' ガイド見出し
    CreateLabel fCon, "部位", COL_LX, y
    CreateLabel fCon, "右", COL_LX + 90 + 20, y
    CreateLabel fCon, "左", COL_LX + 90 + 20 + 60, y
    NL y

    CreateCheck fCon, "頸部（左右なし）", COL_LX, y, "", "Contracture.頸部": NL y

    ' 部位ごとにR/Lチェック
    CreateContractureRLRow fCon, y, "肩関節", "Contracture.肩"
    CreateContractureRLRow fCon, y, "肘関節", "Contracture.肘"
    CreateContractureRLRow fCon, y, "手関節", "Contracture.手関節"
    CreateContractureRLRow fCon, y, "股関節", "Contracture.股関節"
    CreateContractureRLRow fCon, y, "膝関節", "Contracture.膝関節"
    CreateContractureRLRow fCon, y, "足関節", "Contracture.足関節"

    ' 備考（右側上部に）
    CreateLabel fCon, "備考", COL_RX, y0 - 2
    CreateTextBox fCon, COL_RX + LBLW, y0 - 4, 250, 80, True, "", "Contracture.備考"

    ' 高さ調整
    ResizeFrameToContent fCon, Application.WorksheetFunction.Max(y, y0 + 80)


  SetupInputModesJP
  
'== ROM内の空ページ(Page14/15)を起動時に自動削除 ==
Dim ctlZ As Object, mpZ As MSForms.MultiPage, iZ As Long, capZ As String
For Each ctlZ In Me.Controls
    If TypeName(ctlZ) = "MultiPage" Then
        Set mpZ = ctlZ
        For iZ = mpZ.Pages.Count - 1 To 0 Step -1
            capZ = CStr(mpZ.Pages(iZ).caption)
            If capZ = "Page14" Or capZ = "Page15" Then mpZ.Pages.Remove iZ
        Next iZ
    End If
Next ctlZ


'== 備考欄（ラベル＋大きいTextBox）を非表示 ==

Dim mpN As Object, pgN As Object, pN As Object, cN As Object

' --- ROMページ特定（"ROM" または "主要関節"） ---
Set mpN = Nothing: Set pgN = Nothing
For Each cN In Me.Controls
    If TypeName(cN) = "MultiPage" Then
        Set mpN = cN
        Exit For
    End If
Next cN

If Not mpN Is Nothing Then
    For Each pN In mpN.Pages
    If InStr(1, CStr(pN.caption), "ROM", vbTextCompare) > 0 _
       Or InStr(1, CStr(pN.caption), "主要関節", vbTextCompare) > 0 Then
        Set pgN = pN: Exit For
    End If
Next pN

End If



If Not pgN Is Nothing Then
    Dim stk As Collection: Set stk = New Collection
    Dim parent As Object, ctl As Object
    Dim nLbl As Object, nTB As Object, isML As Boolean

    ' 子コンテナを含めて深さ優先で探索
    stk.Add pgN
    Do While stk.Count > 0
        Set parent = stk(1): stk.Remove 1
        On Error Resume Next
        For Each ctl In parent.Controls
            On Error GoTo 0
            Select Case TypeName(ctl)
                Case "Frame", "MultiPage", "Page"
                    stk.Add ctl                      ' 子をたどる
                Case "Label"
                    If InStr(1, CStr(ctl.caption), "備考", vbTextCompare) > 0 Then
                        Set nLbl = ctl              ' 「備考/備考欄」を捕捉
                    End If
                Case "TextBox"
                    isML = False
                    On Error Resume Next: isML = ctl.multiline: On Error GoTo 0
                    If isML Or ctl.Height >= 80 Or ctl.Width >= 400 Then
                        If nTB Is Nothing Then
                            Set nTB = ctl
                        ElseIf ctl.Height * ctl.Width > nTB.Height * nTB.Width Then
                            Set nTB = ctl          ' 最大サイズを備考として採用
                        End If
                    End If
            End Select
        Next ctl
    Loop

    ' 見つかったら非表示
    If Not nLbl Is Nothing Then nLbl.Visible = False
    If Not nTB Is Nothing Then nTB.Visible = False
End If


'=== 備考ラベルと備考テキストを再帰的に非表示（全コンテナ対応） ===
Dim qH As New Collection, parentH As Object, ctlH As Object, iH As Long
Dim noteTB As Object, areaMax As Double




' ROMページをその場で特定してから開始
Dim rootPg As Object, c0 As Object, mp0 As Object, i0 As Long
Set rootPg = Nothing
For Each c0 In Me.Controls
    If TypeName(c0) = "MultiPage" Then
        Set mp0 = c0
        For i0 = 0 To mp0.Pages.Count - 1
            If InStr(1, CStr(mp0.Pages(i0).caption), "ROM", vbTextCompare) > 0 _
               Or InStr(1, CStr(mp0.Pages(i0).caption), "主要関節", vbTextCompare) > 0 Then
                Set rootPg = mp0.Pages(i0): Exit For
            End If
        Next i0
        If Not rootPg Is Nothing Then Exit For
    End If
Next c0
If rootPg Is Nothing Then Exit Sub
qH.Add rootPg

Do While qH.Count > 0
    Set parentH = qH(1): qH.Remove 1

    If TypeName(parentH) = "MultiPage" Then
        ' MultiPage は Controls を持たないので Pages を個別に辿る
        For iH = 0 To parentH.Pages.Count - 1
            qH.Add parentH.Pages(iH)
        Next iH
    Else
        On Error Resume Next
        For Each ctlH In parentH.Controls
            On Error GoTo 0
           Select Case TypeName(ctlH)
    Case "Frame", "Page"
        qH.Add ctlH                      ' 子コンテナを辿る
    Case "MultiPage"
        For iH = 0 To ctlH.Pages.Count - 1
            qH.Add ctlH.Pages(iH)        ' ページを個別に辿る
        Next iH
    Case "Label"
        If InStr(1, CStr(ctlH.caption), "備考", vbTextCompare) > 0 Then
            Set nLbl = ctlH
            Set noteTB = ctlH
            ctlH.Visible = False         ' 備考ラベルを消す
        End If
    Case "TextBox"
        Dim mlH As Boolean: mlH = False
        On Error Resume Next: mlH = ctlH.multiline: On Error GoTo 0
        If mlH Or ctlH.Height >= 80 Or ctlH.Width >= 400 Then
            ctlH.Visible = False         ' 大きいテキストBOXを消す
        End If
End Select

        Next ctlH
    End If
Loop

If Not noteTB Is Nothing Then noteTB.Visible = False
'Debug.Print "[ROM_Note] hidden lbl=" & (Not (nLbl Is Nothing)) & "  tb=" & (Not (noteTB Is Nothing))

'=== /備考非表示 ===

Call ROM_Fix_TextBoxHeight_Recursive_OnROM_Once
Call ROM_CheckBoxes_Up12_OnROM_Recursive_Once_V2
Call MMT_BuildChildTabs_Direct


Dim c As Control
For Each c In Me.Controls
    If TypeName(c) = "Label" Then
        If c.caption = "NRS" Then
            c.caption = "安静時NRS"
            Exit For
        End If
    End If
Next

'--- 動作時NRSを自動追加（1回だけ） ---
Dim srcLbl As MSForms.Label, srcCmb As MSForms.ComboBox
Dim lbl As MSForms.Label, cmb As MSForms.ComboBox
Dim ct As Control

' 安静時NRSラベルを特定
For Each ct In Me.Controls
    If TypeName(ct) = "Label" Then
        If ct.caption = "安静時NRS" Then
            Set srcLbl = ct
            Exit For
        End If
    End If
Next

If Not srcLbl Is Nothing Then
    ' 安静時NRSの右側にある既存Comboを推定（同じ高さ±6）
    For Each ct In Me.Controls
        If TypeName(ct) = "ComboBox" Then
            If Abs(ct.Top - srcLbl.Top) <= 20 And ct.left > srcLbl.left Then
                Set srcCmb = ct: Exit For
                srcLbl.left = srcLbl.parent.InsideWidth - (srcLbl.Width + srcCmb.Width + 12)
                srcCmb.left = srcLbl.left + srcLbl.Width + 8
            End If
        End If
    Next

    ' 既に作成済みなら何もしない
    For Each ct In Me.Controls
        If TypeName(ct) = "Label" And ct.name = "lblNRS_Move" Then Set lbl = ct
        If TypeName(ct) = "ComboBox" And ct.name = "cmbNRS_Move" Then Set cmb = ct
    Next

    If lbl Is Nothing Then
       Set lbl = srcLbl.parent.Controls.Add("Forms.Label.1", "lblNRS_Move", True)
        lbl.caption = "動作時NRS"
    End If

    If cmb Is Nothing Then
       Set cmb = srcLbl.parent.Controls.Add("Forms.ComboBox.1", "cmbNRS_Move", True)
        cmb.Style = fmStyleDropDownList
        Dim i As Long
        For i = 0 To 10: cmb.AddItem CStr(i): Next i
    End If

    ' 位置決め（安静時NRSの「下」に配置）
Dim baseLeft As Single, baseTop As Single, gap As Single
gap = 8
baseLeft = 12
If Not srcCmb Is Nothing Then
    baseTop = srcCmb.Top + srcCmb.Height + gap
Else
    baseTop = srcLbl.Top + srcLbl.Height + gap
End If
lbl.left = baseLeft:  lbl.Top = baseTop
cmb.left = lbl.left + lbl.Width + 12
cmb.Top = lbl.Top - 2
cmb.Width = 42

End If
  
  srcLbl.left = srcLbl.parent.InsideWidth - (srcLbl.Width + srcCmb.Width + 12)
srcCmb.left = srcLbl.left + srcLbl.Width + 8
End Sub


Sub ShowFrame12()
    Dim f As Control, t As Control
    For Each f In frmEval.Controls
        If TypeName(f) = "Frame" Then
            For Each t In f.Controls
                If TypeName(t) = "TextBox" And t.name = "TextBox2" Then
                    f.ZOrder 0                 '一番手前に
                    f.caption = "★これがFrame12★" '見つけやすくする
                    Beep
                    Exit Sub
                End If
            Next
        End If
    Next
    MsgBox "TextBox2 の親フレームが見つかりません。"
End Sub













Public Sub AddPainQualUI()
    Dim host As MSForms.Frame
    Dim cap As MSForms.Label
    Dim lb  As MSForms.ListBox
    Dim items As Variant
    Dim i As Long

    ' 既存チェック（安全版）
Dim t As Object: Err.Clear
On Error Resume Next: Set t = Me.Controls("lstPainQual")
If Err.Number = 0 And Not t Is Nothing Then On Error GoTo 0: Exit Sub
On Error GoTo 0


    ' 既存NRSの親フレームに追加する
    Set host = Me.Controls("cmbNRS_Move").parent

    ' 見出し
    Set cap = host.Controls.Add("Forms.Label.1", "lblPainQual", True)
    cap.caption = "痛みの性質（複数選択可）"
    cap.left = 12
    cap.Top = 12
    cap.AutoSize = True

    ' リストボックス（複数選択）
    Set lb = host.Controls.Add("Forms.ListBox.1", "lstPainQual", True)
    lb.left = 12
    lb.Top = cap.Top + cap.Height + 6
    lb.Width = 240
    lb.Height = 96
    lb.MultiSelect = fmMultiSelectMulti
    lb.IntegralHeight = False

    ' 選択肢
    items = Array("鈍痛", "刺すような痛み", "しびれ", "灼熱感", "ズキズキ", _
                  "締め付け感", "圧迫感", "引きつり", "電撃痛", "こわばり", "けいれん", "その他")
    For i = LBound(items) To UBound(items)
        lb.AddItem items(i)
    Next i
End Sub
















Public Sub AddPainFactorsUI()
    Dim host As MSForms.Frame
    Dim fr As MSForms.Frame
    Dim cap As MSForms.Label
    Dim i As Long, y As Single

    ' 既存チェック（重複生成防止）
    Dim t As Object: Err.Clear
    On Error Resume Next: Set t = Me.Controls("fraPainFactors")
    If Err.Number = 0 And Not t Is Nothing Then On Error GoTo 0: Exit Sub
    On Error GoTo 0

    ' 追加先は疼痛タブのフレーム（NRSの親）
    Set host = Me.Controls("cmbNRS_Move").parent

    ' 見出し
    Set cap = host.Controls.Add("Forms.Label.1", "lblPainFactors", True)
    cap.caption = "誘因・軽減因子"
    cap.left = 270
    cap.Top = 280
    cap.AutoSize = True

    ' コンテナフレーム
    Set fr = host.Controls.Add("Forms.Frame.1", "fraPainFactors", True)
    fr.left = cap.left
    fr.Top = cap.Top + cap.Height + 4
    fr.Width = 360
    fr.Height = 120

    ' 左列：誘因（Provoking）
    Dim provItems As Variant, relItems As Variant
    provItems = Array( _
        Array("chkPainProv_Move", "動作"), _
        Array("chkPainProv_Posture", "姿勢"), _
        Array("chkPainProv_Walk", "歩行"), _
        Array("chkPainProv_Lift", "持ち上げ"), _
        Array("chkPainProv_Cough", "咳/くしゃみ") _
    )

    ' 右列：軽減（Relieving）
    relItems = Array( _
        Array("chkPainRelief_Rest", "安静"), _
        Array("chkPainRelief_Heat", "温熱"), _
        Array("chkPainRelief_Cold", "冷却"), _
        Array("chkPainRelief_Med", "服薬"), _
        Array("chkPainRelief_Brace", "コルセット") _
    )

    ' 左列配置
    y = 8
    For i = LBound(provItems) To UBound(provItems)
        Dim cb As MSForms.CheckBox
        Set cb = fr.Controls.Add("Forms.CheckBox.1", CStr(provItems(i)(0)), True)
        cb.caption = CStr(provItems(i)(1))
        cb.left = 12
        cb.Top = y
        y = y + cb.Height + 2
    Next i

    ' 右列配置
    y = 8
    For i = LBound(relItems) To UBound(relItems)
        Dim cb2 As MSForms.CheckBox
        Set cb2 = fr.Controls.Add("Forms.CheckBox.1", CStr(relItems(i)(0)), True)
        cb2.caption = CStr(relItems(i)(1))
        cb2.left = fr.Width \ 2 + 8
        cb2.Top = y
        y = y + cb2.Height + 2
    Next i
End Sub

Public Sub AddVASUI()
    Dim host As MSForms.Frame
    Dim cap As MSForms.Label
    Dim fr As MSForms.Frame
    Dim tb As MSForms.TextBox
    Dim sb As MSForms.ScrollBar

    ' 重複生成防止
    Dim t As Object: Err.Clear
    On Error Resume Next: Set t = Me.Controls("fraVAS")
    If Err.Number = 0 And Not t Is Nothing Then On Error GoTo 0: Exit Sub
    On Error GoTo 0

    ' 追加先＝疼痛タブのフレーム（NRSの親）
    Set host = Me.Controls("cmbNRS_Move").parent

    ' 見出し
    Set cap = host.Controls.Add("Forms.Label.1", "lblVAS", True)
    cap.caption = "VAS（0?100）"
    cap.left = 640
    cap.Top = 280
    cap.AutoSize = True

    ' コンテナ
    Set fr = host.Controls.Add("Forms.Frame.1", "fraVAS", True)
    fr.left = cap.left
    fr.Top = cap.Top + cap.Height + 4
    fr.Width = 122
    fr.Height = 64

    ' テキストボックス（数値 0?100）
    Set tb = fr.Controls.Add("Forms.TextBox.1", "txtVAS", True)
    tb.left = 8
    tb.Top = 10
    tb.Width = 40
    tb.Text = "0"

    ' スクロールバー（横）0?100
    Set sb = fr.Controls.Add("Forms.ScrollBar.1", "sldVAS", True)
    sb.left = tb.left + tb.Width + 6
    sb.Top = tb.Top + 2
    sb.Width = 60
    sb.Height = 14
    sb.Min = 0
    sb.Max = 100
    sb.value = 0
    sb.Orientation = fmOrientationHorizontal
End Sub



Private Sub mVAS_Change()
    On Error Resume Next
    Dim v As Long
    v = mVAS.value
    Me.Controls("fraVAS").Controls("txtVAS").Text = CStr(v)

End Sub


Public Sub WireVAS()
    On Error Resume Next
    Set mVAS = Me.Controls("Frame12").Controls("fraVAS").Controls("sldVAS")


End Sub























Public Sub AddPainCourseUI()
    Dim host As MSForms.Frame
    Dim lb As MSForms.Label
    Dim cb As MSForms.ComboBox
    Dim tb As MSForms.TextBox
    Dim i As Long

    ' 重複生成防止
    Dim t As Object: Err.Clear
    On Error Resume Next: Set t = Me.Controls("fraPainCourse")
    If Err.Number = 0 And Not t Is Nothing Then On Error GoTo 0: Exit Sub
    On Error GoTo 0

    ' 追加先＝疼痛タブのフレーム（NRSの親）
    Set host = Me.Controls("cmbNRS_Move").parent

    ' 見出し
    Set lb = host.Controls.Add("Forms.Label.1", "lblPainCourse", True)
    lb.caption = "痛みの経過・時間変化"
    lb.left = 12
    lb.Top = 280
    lb.AutoSize = True

    ' コンテナ
    Dim fr As MSForms.Frame
    Set fr = host.Controls.Add("Forms.Frame.1", "fraPainCourse", True)
    fr.left = lb.left
    fr.Top = lb.Top + lb.Height + 4
    fr.Width = 610
    fr.Height = 78

    ' 発症時期
    Set lb = fr.Controls.Add("Forms.Label.1", "lblPainOnset", True)
    lb.caption = "発症時期"
    lb.left = 12: lb.Top = 10: lb.AutoSize = True

    Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbPainOnset", True)
    cb.left = lb.left + 60: cb.Top = 8: cb.Width = 140
    cb.List = Array("急性（?1週）", "亜急性（?3か月）", "慢性（3か月?）", "再燃／再発", "不明")

    ' 持続時間
    Set lb = fr.Controls.Add("Forms.Label.1", "lblPainDuration", True)
    lb.caption = "持続"
    lb.left = 260: lb.Top = 10: lb.AutoSize = True

    Set tb = fr.Controls.Add("Forms.TextBox.1", "txtPainDuration", True)
    tb.left = lb.left + 36: tb.Top = 8: tb.Width = 40: tb.Text = ""

    Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbPainDurationUnit", True)
    cb.left = tb.left + tb.Width + 6: cb.Top = 8: cb.Width = 70
    cb.List = Array("日", "週", "か月", "年")

    ' 日内変動
    Set lb = fr.Controls.Add("Forms.Label.1", "lblPainDayPeriod", True)
    lb.caption = "日内変動"
    lb.left = 12: lb.Top = 38: lb.AutoSize = True

    Set cb = fr.Controls.Add("Forms.ComboBox.1", "cmbPainDayPeriod", True)
    cb.left = lb.left + 54: cb.Top = 36: cb.Width = 260
    cb.List = Array("朝に強い", "昼に強い", "夜に強い", "入浴後に軽減", "活動後に増悪", "一定で変化なし")
End Sub








Public Sub AddPainSiteUI()
    Dim host As MSForms.Frame
    Dim lb As MSForms.Label
    Dim fr As MSForms.Frame
    Dim lst As MSForms.ListBox
    Dim i As Long
    Dim items As Variant

    ' 重複生成防止
    Dim t As Object: Err.Clear
    On Error Resume Next: Set t = Me.Controls("fraPainSite")
    If Err.Number = 0 And Not t Is Nothing Then On Error GoTo 0: Exit Sub
    On Error GoTo 0

    ' 追加先＝疼痛タブのフレーム（NRSの親）
    Set host = Me.Controls("cmbNRS_Move").parent

    ' 見出し
    Set lb = host.Controls.Add("Forms.Label.1", "lblPainSite", True)
    lb.caption = "疼痛部位（複数選択可）"
    lb.left = 12
    lb.Top = 380
    lb.AutoSize = True

    ' フレーム
    Set fr = host.Controls.Add("Forms.Frame.1", "fraPainSite", True)
    fr.left = lb.left
    fr.Top = lb.Top + lb.Height + 4
    fr.Width = 360
    fr.Height = 140

    ' リスト（複数選択）
    Set lst = fr.Controls.Add("Forms.ListBox.1", "lstPainSite", True)
    lst.left = 12
    lst.Top = 10
    lst.Width = fr.Width - 24
    lst.Height = fr.Height - 20
    lst.MultiSelect = fmMultiSelectMulti
    lst.IntegralHeight = False

    ' 部位候補
    items = Array( _
        "頭部", "頸部", "肩", "肩甲部", "上腕", "肘", "前腕", "手首", "手/指", _
        "胸部", "背部上部", "背部下部（腰）", _
        "骨盤部/仙腸部", _
        "股", "大腿", "膝", "下腿", "足首", "足/趾" _
    )
    For i = LBound(items) To UBound(items)
        lst.AddItem items(i)
    Next i
End Sub




Public Sub DumpPainUI()
    Dim i As Long, s As String
    Dim lbQ As MSForms.ListBox, lbS As MSForms.ListBox
    Dim frF As MSForms.Frame, c As Control

    On Error Resume Next
    Set lbQ = Me.Controls("Frame12").Controls("lstPainQual")
    Set lbS = Me.Controls("Frame12").Controls("fraPainSite").Controls("lstPainSite")
    Set frF = Me.Controls("Frame12").Controls("fraPainFactors")
    On Error GoTo 0

    Debug.Print "---- DumpPainUI ----"

    ' 痛みの性質
    s = "Qual:"
    If Not lbQ Is Nothing Then
        For i = 0 To lbQ.ListCount - 1
            If lbQ.Selected(i) Then s = s & " [" & lbQ.List(i) & "]"
        Next
    End If
    Debug.Print s

    ' 誘因・軽減因子
    s = "Factors:"
    If Not frF Is Nothing Then
        For Each c In frF.Controls
            If TypeName(c) = "CheckBox" Then
                If c.value = True Then s = s & " [" & c.caption & "]"
            End If
        Next
    End If
    Debug.Print s

    ' VAS
    On Error Resume Next
    Debug.Print "VAS:", Me.Controls("Frame12").Controls("fraVAS").Controls("txtVAS").Text

    ' 経過
    Debug.Print "Onset:", Me.Controls("Frame12").Controls("fraPainCourse").Controls("cmbPainOnset").Text
    Debug.Print "Duration:", Me.Controls("Frame12").Controls("fraPainCourse").Controls("txtPainDuration").Text, _
                Me.Controls("Frame12").Controls("fraPainCourse").Controls("cmbPainDurationUnit").Text
    Debug.Print "DayPeriod:", Me.Controls("Frame12").Controls("fraPainCourse").Controls("cmbPainDayPeriod").Text

    ' 疼痛部位
    s = "Site:"
    If Not lbS Is Nothing Then
        For i = 0 To lbS.ListCount - 1
            If lbS.Selected(i) Then s = s & " [" & lbS.List(i) & "]"
        Next
    End If
    Debug.Print s

    Debug.Print "--------------------"
End Sub




Public Sub SummarizePainUI()
    Dim fr As MSForms.Frame, s As String, i As Long
    Dim lbQ As MSForms.ListBox, lbS As MSForms.ListBox
    Dim frF As MSForms.Frame, c As Control
    Dim onset$, dura$, unit$, day$, vas$

    Set fr = Me.Controls("Frame12")

    ' 参照取得
    On Error Resume Next
    Set lbQ = fr.Controls("lstPainQual")
    Set lbS = fr.Controls("fraPainSite").Controls("lstPainSite")
    Set frF = fr.Controls("fraPainFactors")
    vas = fr.Controls("fraVAS").Controls("txtVAS").Text
    onset = fr.Controls("fraPainCourse").Controls("cmbPainOnset").Text
    dura = fr.Controls("fraPainCourse").Controls("txtPainDuration").Text
    unit = fr.Controls("fraPainCourse").Controls("cmbPainDurationUnit").Text
    day = fr.Controls("fraPainCourse").Controls("cmbPainDayPeriod").Text
    On Error GoTo 0

    ' 痛みの性質
    s = "【疼痛まとめ】"
    s = s & " 性質: "
    If Not lbQ Is Nothing Then
        For i = 0 To lbQ.ListCount - 1
            If lbQ.Selected(i) Then s = s & lbQ.List(i) & "／"
        Next
        If Right$(s, 1) = "／" Then s = left$(s, Len(s) - 1)
    End If

    ' 部位
    s = s & "｜部位: "
    If Not lbS Is Nothing Then
        Dim tmpS As String: tmpS = ""
        For i = 0 To lbS.ListCount - 1
            If lbS.Selected(i) Then tmpS = tmpS & lbS.List(i) & "／"
        Next
        If tmpS <> "" Then tmpS = left$(tmpS, Len(tmpS) - 1)
        s = s & tmpS
    End If

    ' 誘因・軽減因子
    s = s & "｜因子: "
    If Not frF Is Nothing Then
        Dim tmpF As String: tmpF = ""
        For Each c In frF.Controls
            If TypeName(c) = "CheckBox" Then
                If c.value = True Then tmpF = tmpF & c.caption & "／"
            End If
        Next
        If tmpF <> "" Then tmpF = left$(tmpF, Len(tmpF) - 1)
        s = s & tmpF
    End If

    ' 経過＋VAS
    If onset <> "" Then s = s & "｜発症: " & onset
    If dura <> "" Or unit <> "" Then s = s & "｜持続: " & dura & unit
    If day <> "" Then s = s & "｜日内: " & day
    If vas <> "" Then s = s & "｜VAS: " & vas

    ' メモへ反映
    On Error Resume Next
    Me.Controls("Frame12").Controls("txtPainMemo").Text = s
End Sub



Private Sub mBtnPainSum_Click()
    SummarizePainUI
End Sub











' 疼痛タブ( Frame12 )に残っている旧UIを除去する
Public Sub RemoveLegacyPainUI()
    Dim f As MSForms.Frame, n As Variant
    Set f = Me.Controls("Frame12")

    ' Probeで[LEGACY?]と判定されたものだけ削除（新UIやNRS/備考は残す）
    For Each n In Array("Label85", "TextBox1", "Label86", "Label87", "ComboBox39", "TextBox2", "txtPainMemo_lbl", "txtPainMemo", "lblNRS_Move", "cmbNRS_Move")
        On Error Resume Next
        f.Controls.Remove CStr(n)
        If Err.Number = 0 Then Debug.Print "[removed]", n Else Debug.Print "[skip]", n, "err", Err.Number
        Err.Clear
        On Error GoTo 0
    Next n

    Debug.Print "[done] RemoveLegacyPainUI"
   
    
End Sub




Public Sub ArrangePainLayout()
    Dim f As MSForms.Frame
    Set f = Me.Controls("Frame12")

    ' 上段：左＝性質、右＝VAS
    With f.Controls("lblPainQual")
        .left = 12: .Top = 12: .ZOrder 0
    End With
    With f.Controls("lstPainQual")
        .left = 12
        .Top = f.Controls("lblPainQual").Top + f.Controls("lblPainQual").Height + 4
        .Width = 360: .Height = 120
        .ZOrder 0
    End With
    With f.Controls("lblVAS")
        .left = 420: .Top = 12: .ZOrder 0
    End With
    With f.Controls("fraVAS")
        .left = 420
        .Top = f.Controls("lblVAS").Top + f.Controls("lblVAS").Height + 4
        .ZOrder 0
    End With

    ' 中段：左＝経過、右＝誘因・軽減
    With f.Controls("lblPainCourse")
        .left = 12: .Top = 160: .ZOrder 0
    End With
    With f.Controls("fraPainCourse")
        .left = 12
        .Top = f.Controls("lblPainCourse").Top + f.Controls("lblPainCourse").Height + 4
        .Width = 360
        .ZOrder 0
    End With
    With f.Controls("lblPainFactors")
        .left = 420: .Top = 160: .ZOrder 0
    End With
    With f.Controls("fraPainFactors")
        .left = 420
        .Top = f.Controls("lblPainFactors").Top + f.Controls("lblPainFactors").Height + 4
        .Width = 330
        .ZOrder 0
    End With

    ' 下段：左＝部位、最下段＝備考
    With f.Controls("lblPainSite")
        .left = 12: .Top = 300: .ZOrder 0
    End With
    With f.Controls("fraPainSite")
        .left = 12
        .Top = f.Controls("lblPainSite").Top + f.Controls("lblPainSite").Height + 4
        .Width = 360: .Height = 140
        .ZOrder 0
    End With
    With f.Controls("txtPainMemo_lbl")
        .Top = 470: .ZOrder 0
    End With
    With f.Controls("txtPainMemo")
        .Top = 492: .ZOrder 0
    End With
End Sub



Sub RemoveLegacyPainUI_Final()
    Dim fr As MSForms.Frame, c As Control
    Set fr = frmEval.Controls("Frame12")
    
    For Each c In fr.Controls
        Select Case c.name
            Case "Label85", "TextBox1", "Label86", "Label87", _
                 "ComboBox39", "TextBox2", "txtPainMemo_lbl", "txtPainMemo"
                Debug.Print "[remove]", c.name
                fr.Controls.Remove c.name
        End Select
    Next
    
    Debug.Print "[done] RemoveLegacyPainUI_Final"
End Sub









Public Sub MatchPainFrameHeights()
    Dim z As MSForms.Frame, pf As MSForms.Frame, ps As MSForms.Frame, lb As MSForms.Label
    Set z = Me.Controls("Frame12")
    Set pf = z.Controls("fraPainFactors")   ' 誘因・軽減因子
    Set ps = z.Controls("fraPainSite")      ' 疼痛部位
    Set lb = z.Controls("lblPainFactors")

    Dim newH As Single, bottom As Single, availH As Single
    newH = ps.Height
    bottom = ps.Top + ps.Height

    pf.Height = newH
    pf.Top = bottom - pf.Height

    availH = z.Height - 12 - pf.Top
    If pf.Height > availH Then pf.Height = availH

    lb.left = pf.left
    lb.Top = pf.Top - lb.Height - 4

    Debug.Print "[MatchPF] Top=", pf.Top, "H=", pf.Height
End Sub





'== frmEval のコードに貼り付け ==
Public Sub TidyPainBoxes()
    Const gap As Single = 24

    Dim z As MSForms.Frame
    Dim ps As MSForms.Frame, pf As MSForms.Frame
    Dim lbPS As MSForms.Label, lbPF As MSForms.Label

    Set z = Me.Controls("Frame12")
    Set ps = z.Controls("fraPainSite")
    Set pf = z.Controls("fraPainFactors")
    Set lbPS = z.Controls("lblPainSite")
    Set lbPF = z.Controls("lblPainFactors")

    ' 疼痛部位のラベルを枠直上に揃える（位置は現状維持なら不要）
    lbPS.left = ps.left: lbPS.Top = ps.Top - lbPS.Height - 4

    ' 誘因・軽減因子を「疼痛部位の右隣」に配置
    pf.Top = ps.Top
    pf.left = ps.left + ps.Width + gap
    pf.Height = ps.Height   ' 高さ一致

    ' ラベルも枠の直上に
    lbPF.left = pf.left
    lbPF.Top = pf.Top - lbPF.Height - 4

    #If APP_DEBUG Then
    Debug.Print "[Tidy] ps:", ps.left, ps.Top, ps.Width, ps.Height, _
                " pf:", pf.left, pf.Top, pf.Width, pf.Height
#End If



End Sub





'--------------------------------------------
' 汎用: フレーム内コントロール取得（Nothing許容）
Private Function GetCtl(ByVal host As Object, ByVal name As String) As Object
    On Error Resume Next
    Set GetCtl = host.Controls(name)
    On Error GoTo 0
End Function

' 痛みの経過・時間ブロックを恒久レイアウト
Public Sub TidyPainCourse()
    Dim f As MSForms.Frame
    Dim frCourse As MSForms.Frame, lbCourse As MSForms.Label
    Dim frSite As MSForms.Frame, frFactors As MSForms.Frame
    Dim L0 As Single, T0 As Single, m As Single, gap As Single
    Dim wLeftCol As Single, rightEdge As Single
    
    Set f = Me.Controls("Frame12")
    If f Is Nothing Then Exit Sub

    ' 参照（存在しない場合は何もしない）
    Set lbCourse = GetCtl(f, "lblPainCourse")
    Set frCourse = GetCtl(f, "fraPainCourse")
    Set frSite = GetCtl(f, "fraPainSite")
    Set frFactors = GetCtl(f, "fraPainFactors")

    If lbCourse Is Nothing Or frCourse Is Nothing Then Exit Sub

    ' レイアウト定数
    m = 12        ' フレーム内の左右マージン
    gap = 8       ' コントロール間のギャップ
    L0 = frSite.left                        ' 左列の開始位置（疼痛部位と合わせる）
    wLeftCol = frSite.Width                 ' 左列の幅を疼痛部位と一致させる

    ' 「誘因・軽減因子」を右列に下げた前提で、左列の幅で広げる
    lbCourse.left = L0
    frCourse.left = L0
    frCourse.Width = wLeftCol               ' ← 左列と同じ幅に恒久化
    ' 高さは中のレイアウトに依存。必要なら最後に自動で背丈調整も可

    ' 縦位置：痛みの性質の下（現在配置されている位置から少し詰める）
    ' ここでは「痛みの性質」リストの下端＋余白で合わせる
    Dim lstQual As MSForms.ListBox
    Set lstQual = GetCtl(f, "lstPainQual")
    If Not lstQual Is Nothing Then
        lbCourse.Top = lstQual.Top + lstQual.Height + 20
    Else
        ' フォールバック（現在のTopを尊重）
        lbCourse.Top = lbCourse.Top
    End If
    frCourse.Top = lbCourse.Top + lbCourse.Height + gap

    ' --- 内部項目の並び（既存の相対配置を維持しつつ幅だけ追従） ---
    '   [発症時期] [持続 数値][単位]     ←1段目
    '   [日内変動: ＿＿＿＿＿＿＿＿＿＿ ] ←2段目 幅いっぱい
    Dim lblOn As MSForms.Label, cmbOn As MSForms.ComboBox
    Dim lblDur As MSForms.Label, txtDur As MSForms.TextBox, cmbUnit As MSForms.ComboBox
    Dim lblDay As MSForms.Label, cmbDay As MSForms.ComboBox

    Set lblOn = GetCtl(frCourse, "lblPainOnset")
    Set cmbOn = GetCtl(frCourse, "cmbPainOnset")
    Set lblDur = GetCtl(frCourse, "lblPainDuration")
    Set txtDur = GetCtl(frCourse, "txtPainDuration")
    Set cmbUnit = GetCtl(frCourse, "cmbPainDurationUnit")
    Set lblDay = GetCtl(frCourse, "lblPainDayPeriod")
    Set cmbDay = GetCtl(frCourse, "cmbPainDayPeriod")

    ' 1段目は既存のLeftを使いつつ、右端がはみ出さないように微調整
    Dim right1 As Single
    right1 = cmbUnit.left + cmbUnit.Width
    If right1 > frCourse.Width - m Then
        cmbUnit.left = frCourse.Width - m - cmbUnit.Width
        ' 数値・ラベルも左へ詰める
        If Not txtDur Is Nothing Then txtDur.left = cmbUnit.left - gap - txtDur.Width
        If Not lblDur Is Nothing Then lblDur.left = txtDur.left - gap - lblDur.Width - 4   ' ← ★少し余白
    Else
        ' ★通常時も軽く左に余白をとる（被り防止）
        If Not lblDur Is Nothing Then lblDur.left = txtDur.left - gap - lblDur.Width - 4
    End If

    ' 2段目（「日内変動」コンボ）は枠内いっぱいに
    If Not lblDay Is Nothing Then lblDay.left = m
    If Not cmbDay Is Nothing Then
        cmbDay.left = IIf(lblDay Is Nothing, m, lblDay.left + lblDay.Width + gap)
        cmbDay.Width = frCourse.Width - m - cmbDay.left
        If cmbDay.Width < 80 Then cmbDay.Width = 80
    End If

    ' 高さを自動調整（最下部のコントロール下端＋マージン）
    Dim bottomY As Single
    bottomY = 0
    Dim c As Control
    For Each c In frCourse.Controls
        bottomY = Application.WorksheetFunction.Max(bottomY, c.Top + c.Height)
    Next
    frCourse.Height = bottomY + m
End Sub
'--------------------------------------------


Public Sub WidenAndTidyPainCourse()
    ' 相互呼び出しなし／手動実行前提
    Dim f As MSForms.Frame
   Set f = Me.Controls("fraPainCourse")

    With f
        ' 参照
        Dim cmbOnset As MSForms.ComboBox
        Dim lblDur As MSForms.Label
        Dim txtDur As MSForms.TextBox
        Dim cmbUnit As MSForms.ComboBox

        Set cmbOnset = .Controls("cmbPainOnset")
        Set lblDur = .Controls("lblPainDuration")
        Set txtDur = .Controls("txtPainDuration")
        Set cmbUnit = .Controls("cmbPainDurationUnit")

        ' 横並びの確定ロジック（今回「完璧」になった式と同じ）
        lblDur.left = cmbOnset.left + cmbOnset.Width + 12
        txtDur.left = lblDur.left + lblDur.Width + 12
        cmbUnit.left = txtDur.left + txtDur.Width + 8
       

      

        ' 右余白を24pt確保
        .Width = cmbUnit.left + cmbUnit.Width + 24
    End With

#If APP_DEBUG Then
    Debug.Print "[WidenAndTidyPainCourse] ok"; _
                "  width=" & f.Width; _
                "  lblL=" & f.Controls("lblPainDuration").left; _
                "  txtL=" & f.Controls("txtPainDuration").left; _
                "  unitR=" & f.Controls("cmbPainDurationUnit").left + f.Controls("cmbPainDurationUnit").Width
#End If
End Sub


Public Sub TidyPainUI_Once()
    If mPainTidyBusy Then Exit Sub
    mPainTidyBusy = True
    On Error GoTo Clean

#If APP_DEBUG Then
    Debug.Print "[TidyOnce] start"
#End If

    Me.TidyPainBoxes   '※内部で WidenAndTidyPainCourse を1回だけ呼ぶ

Clean:
#If APP_DEBUG Then
    Debug.Print "[TidyOnce] end Err=" & Err.Number & " " & Err.Description
#End If
    mPainTidyBusy = False
    Call FixPainCaptionsAndWidth   ' ← この行だけ追加（1）
    
    '=== Pain headings finalize (once) ===
Dim f As MSForms.Frame
Dim L As MSForms.Label

On Error Resume Next
'--- 直下 ---
Set L = Me.Controls("lblVAS"):           If Not L Is Nothing Then L.WordWrap = False: L.caption = "VAS（0～100）": L.WordWrap = False: L.AutoSize = False: L.Width = 120
Set L = Me.Controls("lblPainQual"):      If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
Set L = Me.Controls("lblPainCourse"):    If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
Set L = Me.Controls("lblPainSite"):      If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150
Set L = Me.Controls("lblPainFactors"):   If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150

'--- Frame3 内 ---
Set f = Me.Controls("Frame3")
If Not f Is Nothing Then
    Set L = f.Controls("lblVAS"):         If Not L Is Nothing Then L.WordWrap = False: L.caption = "VAS（0～100）": L.WordWrap = False: L.AutoSize = False: L.Width = 120
    Set L = f.Controls("lblPainQual"):    If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
    Set L = f.Controls("lblPainCourse"):  If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
    Set L = f.Controls("lblPainSite"):    If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150
    Set L = f.Controls("lblPainFactors"): If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150
End If

'--- Frame12 内 ---
Set f = Me.Controls("Frame12")
If Not f Is Nothing Then
    Set L = f.Controls("lblVAS"):         If Not L Is Nothing Then L.WordWrap = False: L.caption = "VAS（0～100）": L.WordWrap = False: L.AutoSize = False: L.Width = 120
    Set L = f.Controls("lblPainQual"):    If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
    Set L = f.Controls("lblPainCourse"):  If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 140
    Set L = f.Controls("lblPainSite"):    If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150
    Set L = f.Controls("lblPainFactors"): If Not L Is Nothing Then L.WordWrap = False: L.AutoSize = False: L.Width = 150
End If
On Error GoTo 0
'=== /Pain headings finalize ===


End Sub
Private Sub FixPainCaptionsAndWidth()
    Dim c As Control
    For Each c In Me.Controls
        If TypeName(c) = "Frame" Then
            ' 左：見出し（痛みの性質…）を折り返さない幅にする（親右端?24pt）
            If InStr(c.caption, "痛") > 0 And InStr(c.caption, "性質") > 0 Then
                On Error Resume Next
                c.Width = c.parent.InsideWidth - c.left - 24
                On Error GoTo 0
            End If
            ' 右：VASの表記を固定
            If InStr(c.caption, "VAS") > 0 Then
                c.caption = "VAS（0～100）"
            End If
        End If
    Next
End Sub

Public Sub FixPainLabels_Final()
    Dim f As Control, c As Control, L As Object

    '--- 直下のラベルを処理 ---
    For Each c In Me.Controls
        If TypeName(c) = "Label" Then
            If c.name = "lblPainQual" Then
                Set L = c
                On Error Resume Next
                CallByName L, "AutoSize", VbLet, True   ' 必要幅を取得
                CallByName L, "AutoSize", VbLet, False  ' 固定に戻す（折返し防止）
                On Error GoTo 0
            ElseIf c.name = "lblVAS" Then
                c.caption = "VAS（0～100）"
            End If
        End If
    Next

    '--- 各Frame内のラベルを処理 ---
    For Each f In Me.Controls
        If TypeName(f) = "Frame" Then
            For Each c In f.Controls
                If TypeName(c) = "Label" Then
                    If c.name = "lblPainQual" Then
                        Set L = c
                        On Error Resume Next
                        CallByName L, "AutoSize", VbLet, True
                        CallByName L, "AutoSize", VbLet, False
                        On Error GoTo 0
                    ElseIf c.name = "lblVAS" Then
                        c.caption = "VAS（0～100）"
                    End If
                End If
            Next
        End If
    Next
End Sub


Public Sub ListToneKeyCaptions()
    Dim c As Control
    For Each c In frmEval.Controls
        On Error Resume Next
        If TypeName(c) = "CheckBox" Or TypeName(c) = "OptionButton" Or TypeName(c) = "Label" Then
            Dim cap As String: cap = CStr(c.caption)
            If InStr(cap, "MAS_") > 0 Or InStr(cap, "反射_") > 0 Then
                Debug.Print "[TONE-CTL]", TypeName(c), c.name, "|", cap
            End If
        End If
        On Error GoTo 0
    Next
End Sub

