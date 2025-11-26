Attribute VB_Name = "Module1"
Option Explicit

Public Sub Show_EvalForm()
    frmEval.Show vbModeless    ' ←既定インスタンスをモデルレス表示
End Sub






Public Sub Validate_SectionsShallow()
    Dim frm As Object, c As Object, mp As Object
    Dim pTests As Object, pWalk As Object, pCog As Object
    Dim hostTests As Object, hostWalk As Object, hostCog As Object

    On Error Resume Next
    Set frm = VBA.UserForms.Add("frmEval")
    On Error GoTo 0
    If frm Is Nothing Then Debug.Print "frmEval が見つかりません": Exit Sub

    ' 最初のMultiPageを拾う
    For Each c In frm.Controls
        If TypeName(c) = "MultiPage" Then Set mp = c: Exit For
    Next
    If mp Is Nothing Then GoTo Bye

    ' 0:基本 1:身体 2:日常 3:テスト 4:歩行 5:認知 を想定
    Set pTests = mp.Pages(3)
    Set pWalk = mp.Pages(4)
    Set pCog = mp.Pages(5)

    ' 各ページで最初のFrameを代表ホストとみなす
    Set hostTests = FirstFrameOn(pTests)
    Set hostWalk = FirstFrameOn(pWalk)
    Set hostCog = FirstFrameOn(pCog)

    Debug.Print "[TESTS] host:", Not hostTests Is Nothing, _
                " children:", IIf(hostTests Is Nothing, -1, hostTests.Controls.Count)
    If Not hostTests Is Nothing Then Debug.Print "  size:", hostTests.Width, hostTests.Height

    Debug.Print "[WALK ] host:", Not hostWalk Is Nothing, _
                " children:", IIf(hostWalk Is Nothing, -1, hostWalk.Controls.Count)
    If Not hostWalk Is Nothing Then Debug.Print "  size:", hostWalk.Width, hostWalk.Height

    Debug.Print "[COG  ] host:", Not hostCog Is Nothing, _
                " children:", IIf(hostCog Is Nothing, -1, hostCog.Controls.Count)
    If Not hostCog Is Nothing Then Debug.Print "  size:", hostCog.Width, hostCog.Height

Bye:
    If Not frm Is Nothing Then Unload frm
End Sub

Private Function FirstFrameOn(pg As Object) As Object
    Dim cc As Object
    For Each cc In pg.Controls
        If TypeName(cc) = "Frame" Then Set FirstFrameOn = cc: Exit Function
    Next
End Function




Public Sub Probe_ShowLastTestEvalRow()
    Dim ws As Worksheet
    Dim c As Long
    Dim lastCol As Long
    Dim lastRow As Long

    Set ws = ThisWorkbook.Worksheets("EvalData")

    ' IO_TestEval 列を探す
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If ws.Cells(1, c).value = "IO_TestEval" Then Exit For
    Next c

    If c > lastCol Then
        Debug.Print "[TestEval] IO_TestEval header not found"
        Exit Sub
    End If

    ' IO_TestEval 列の最終行を取得
    lastRow = ws.Cells(ws.rows.Count, c).End(xlUp).row

    Debug.Print "[TestEval] LastRow=" & lastRow & " | Value=" & ws.Cells(lastRow, c).value
End Sub






' 直呼び禁止リンタ：LoadPainFromSheet の外部直叩きを検知
Public Sub Verify_NoDirectPainLoad()
    Dim vbc As Object, cm As Object
    Dim i As Long, n As Long, ln As String, hits As Long
    For Each vbc In ThisWorkbook.VBProject.VBComponents
        Set cm = vbc.CodeModule
        n = cm.CountOfLines
        For i = 1 To n
            ln = cm.Lines(i, 1)
            ' コメントは除外、宣言は除外、検査は呼び出しのみ
            If InStr(1, ln, "LoadPainFromSheet", vbTextCompare) > 0 _
               And left$(Trim$(ln), 1) <> "'" _
               And LCase$(Trim$(ln)) Like "private sub loadpainfromsheet(*" = False _
              And LCase$(Trim$(ln)) Like "public sub loadpainfromsheet(*" = False _
   And ThisWorkbook.VBProject.VBComponents(vbc.name).CodeModule.ProcOfLine(i, 0) <> "LoadLatestPainNow" _
   And ThisWorkbook.VBProject.VBComponents(vbc.name).CodeModule.ProcOfLine(i, 0) <> "Probe_FindAllRefs_LoadPainFromSheet" _
   And vbc.name <> "Module1" Then

                ' ラッパ内（LoadLatestPainNow）は許可
                If InStr(1, ln, "LoadPainFromSheet frmEval", vbTextCompare) > 0 _
                   Or InStr(1, ln, "LoadPainFromSheet(", vbTextCompare) > 0 Then
                    Debug.Print "[NG-Direct]", vbc.name, "L=" & i, "|", Trim$(ln)
                    hits = hits + 1
                End If
            End If
        Next i
    Next vbc
    If hits = 0 Then
        Debug.Print "[OK] No direct calls to LoadPainFromSheet"
    Else
        Debug.Print "[NG] Direct calls found =", hits
        Debug.Assert hits = 0   ' デバッグ時は即停止
    End If
End Sub



Public Sub PreRelease_PainIO_Checklist()
Attribute PreRelease_PainIO_Checklist.VB_Description = "PainIO quick check (直呼びリンタ＋スモーク)"
Attribute PreRelease_PainIO_Checklist.VB_ProcData.VB_Invoke_Func = "p\n14"
    Debug.Print "=== PainIO Checklist ==="
    Call Verify_NoDirectPainLoad      ' 直呼び出し検知（NGなら停止）
    Call Verify_PainIO_Smoke          ' BootBlank→AfterManual→SaveTail
    Debug.Print "=== /Checklist DONE ==="
End Sub



' 汎用リンタ：*FromSheet の直叩きを全モジュールから検知（宣言/コメント除外）
Public Sub Verify_NoDirectFromSheet_All()
    Dim vbc As Object, cm As Object
    Dim i As Long, n As Long, ln As String, hits As Long
    For Each vbc In ThisWorkbook.VBProject.VBComponents
        Set cm = vbc.CodeModule
        n = cm.CountOfLines
        For i = 1 To n
            ln = cm.Lines(i, 1)
            If InStr(1, ln, "FromSheet", vbTextCompare) > 0 _
   And left$(Trim$(ln), 1) <> "'" _
   And LCase$(Trim$(ln)) Like "* sub *fromsheet(*" = False _
   And InStr(1, ln, "LoadAllSectionsFromSheet", vbTextCompare) = 0 _
   And vbc.name <> "modPainIO_LoadTemp" _
   And vbc.name <> "modEvalIOEntry" _
   And vbc.name <> "Module1" Then

                ' ラッパ／許容名はここに追加（例：LoadLatestPainNow など）
                If InStr(1, ln, "LoadLatest", vbTextCompare) = 0 Then
                    Debug.Print "[NG-DirectFS]", vbc.name, "L=" & i, "|", Trim$(ln)
                    hits = hits + 1
                End If
            End If
        Next i
    Next vbc
    If hits = 0 Then
        Debug.Print "[OK] No direct *FromSheet calls"
    Else
        Debug.Print "[NG] *FromSheet direct calls found =", hits
        Debug.Assert hits = 0
    End If
End Sub






Public Sub Debug_ListDuplicateROMHeaders()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("EvalData")
    Dim lastCol As Long, c As Long
    Dim h As String
    Dim map As Object, cols As Object
    Set map = CreateObject("Scripting.Dictionary") ' key: header, value: Collection of columns

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        h = CStr(ws.Cells(1, c).value)
        If Len(h) > 0 Then
            If LCase$(left$(h, 4)) = "rom_" Then
                If Not map.Exists(h) Then
                    Set cols = New Collection
                    map.Add h, cols
                End If
                map(h).Add c
            End If
        End If
    Next c

    Debug.Print "=== [DUP ROM HEADERS] ==="
    Dim k As Variant, keepCol As Long, i As Long
    For Each k In map.KEYS
        If map(k).Count > 1 Then
            ' 右端（最大列）を残す想定
            keepCol = -1
            For i = 1 To map(k).Count
                If map(k)(i) > keepCol Then keepCol = map(k)(i)
            Next i

            Debug.Print k, "count=" & map(k).Count & _
                        " | keep=" & keepCol & _
                        " | delete=", Join(ColsExcept(map(k), keepCol), ",")
        End If
    Next k
    Debug.Print "=== [/DUP ROM HEADERS] ==="
End Sub

Private Function ColsExcept(ByVal cols As Collection, ByVal keepCol As Long) As String()
    Dim arr() As String
    Dim i As Long, n As Long
    ReDim arr(0 To Application.WorksheetFunction.Max(0, cols.Count - 2))
    n = -1
    For i = 1 To cols.Count
        If cols(i) <> keepCol Then
            n = n + 1
            arr(n) = CStr(cols(i))
        End If
    Next i
    If n < 0 Then ReDim arr(-1 To -1) ' empty
    ColsExcept = arr
End Function



Public Sub Cleanup_DuplicateROMHeaders_KeepRightmost()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("EvalData")
    Dim lastCol As Long, c As Long, h As String
    Dim map As Object
    Set map = CreateObject("Scripting.Dictionary") ' key: header, value: Collection of columns

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    ' 1) ROM_* の位置を全走査
    For c = 1 To lastCol
        h = CStr(ws.Cells(1, c).value)
        If Len(h) > 0 Then
            If LCase$(left$(h, 4)) = "rom_" Then
                If Not map.Exists(h) Then Set map(h) = New Collection
                map(h).Add c
            End If
        End If
    Next c

    ' 2) 右端(最大列)だけ残し、他は削除対象として収集
    Dim toDel As New Collection
    Dim k As Variant, i As Long, keepCol As Long
    For Each k In map.KEYS
        If map(k).Count > 1 Then
            keepCol = -1
            For i = 1 To map(k).Count
                If map(k)(i) > keepCol Then keepCol = map(k)(i)
            Next i
            For i = 1 To map(k).Count
                If map(k)(i) <> keepCol Then toDel.Add CLng(map(k)(i))
            Next i
        End If
    Next k

    ' 3) 降順で削除
    Dim arr() As Long, n As Long
    n = toDel.Count
    If n > 0 Then
        ReDim arr(1 To n)
        For i = 1 To n
            arr(i) = toDel(i)
        Next i
        ' 降順ソート
        Dim j As Long, tmp As Long
        For i = 1 To n - 1
            For j = i + 1 To n
                If arr(i) < arr(j) Then
                    tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
                End If
            Next j
        Next i
        ' 削除実行
        For i = 1 To n
            Debug.Print "[DUP-CLEAN] delete col", arr(i), "(" & ws.Cells(1, arr(i)).value & ")"
            ws.Columns(arr(i)).Delete
        Next i
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub




' 見出しが完全一致する「一番右の列番号」を返すユーティリティ
Public Function HeaderCol_Compat_Rightmost(ByVal name As String, ByVal ws As Worksheet) As Long
    Dim lastCol As Long, c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = lastCol To 1 Step -1
        If StrComp(CStr(ws.Cells(1, c).value), name, vbTextCompare) = 0 Then
            HeaderCol_Compat_Rightmost = c
            Exit Function
        End If
    Next c
End Function



' IO連結文字列 "key=value|key=value|..." から、指定keyの value を返す簡易パーサ
Public Function GetIOValue(ByVal ioStr As String, ByVal key As String) As String
    Dim token As Variant, klen As Long
    klen = Len(key) + 1 ' "key=" の長さ
    For Each token In Split(ioStr, "|")
        If left$(token, klen) = key & "=" Then
            GetIOValue = Mid$(token, klen + 1) ' "=" の後ろ
            Exit Function
        End If
    Next token
End Function



' "key=value|key:...|" の混在を想定。
' 指定 key の右側（= または : の後ろ）を“そのまま”返す。
Public Function GetIOChunk(ByVal ioStr As String, ByVal key As String) As String
    Dim token As Variant, t As String, k1 As String, k2 As String, p As Long
    k1 = key & "=": k2 = key & ":"
    For Each token In Split(ioStr, "|")
        t = Trim$(CStr(token))
        If left$(t, Len(k1)) = k1 Then
            GetIOChunk = Mid$(t, Len(k1) + 1)
            Exit Function
        ElseIf left$(t, Len(k2)) = k2 Then
            GetIOChunk = Mid$(t, Len(k2) + 1)
            Exit Function
        End If
    Next token
End Function



' 例: chunk="R=,L=消失" -> GetIOSubVal(chunk,"R")="" / GetIOSubVal(chunk,"L")="消失"
Public Function GetIOSubVal(ByVal chunk As String, ByVal subkey As String) As String
    Dim parts As Variant, p As Variant, k As String, pos As Long, tail As String, nextPos As Long
    k = subkey & "="
    ' カンマ区切りで走査（R=... , L=... , など）
    parts = Split(chunk, ",")
    For Each p In parts
        p = Trim$(CStr(p))
        If left$(p, Len(k)) = k Then
            tail = Mid$(p, Len(k) + 1)
            ' もし "R=xxx L=yyy" みたいにカンマ無しで続く場合に備え、次のスペースまでを値とみなす
            nextPos = InStr(1, tail, " ", vbBinaryCompare)
            If nextPos > 0 Then
                GetIOSubVal = left$(tail, nextPos - 1)
            Else
                GetIOSubVal = tail
            End If
            Exit Function
        End If
    Next p
End Function



Public Sub ListCommandButtons()
    Dim c As Control
    For Each c In frmEval.Controls
        If TypeName(c) = "CommandButton" Then
            Debug.Print "[BTN]", c.name, "|", c.caption
        End If
    Next
End Sub




Public Sub Probe_FindAll_txtSemi()
    Dim vbc As Object
    Dim i As Long
    Dim ln As String

    For Each vbc In ThisWorkbook.VBProject.VBComponents
        With vbc.CodeModule
            For i = 1 To .CountOfLines
                ln = .Lines(i, 1)
                If InStr(1, ln, "txtSemi", vbTextCompare) > 0 Then
                    Debug.Print vbc.name & ":", i, ln
                End If
            Next i
        End With
    Next vbc
End Sub


Public Sub Probe_ListSaveAllSectionsCalls()
    Dim vbc As Object
    Dim i As Long
    Dim ln As String
    Dim procName As String

    For Each vbc In ThisWorkbook.VBProject.VBComponents
        With vbc.CodeModule
            For i = 1 To .CountOfLines
                ln = .Lines(i, 1)
                ' 自分自身の定義行は除外
                procName = .ProcOfLine(i, 0)
                If InStr(1, ln, "SaveAllSectionsToSheet", vbTextCompare) > 0 _
                   And procName <> "SaveAllSectionsToSheet" _
                   And left$(Trim$(ln), 1) <> "'" Then
                    Debug.Print vbc.name & ":", i, ln
                End If
            Next i
        End With
    Next vbc
End Sub


