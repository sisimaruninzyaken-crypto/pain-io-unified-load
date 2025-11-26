Attribute VB_Name = "IO_SmokeTest"
Public Sub IO_SmokeTest()
    ' 即時ウィンドウ（Ctrl+G）を開いた状態で実行するとログが見やすい
    Load frmEval
    frmEval.Show vbModeless

    ' 保存系
   'SaveEvaluation_Append_From frmEval   ' ← 先頭に ' を付けて無効化
    ' 読込系（直後に同じ行から）
Dim ws As Worksheet: Set ws = modSchema.GetEvalDataSheet()
Dim cName As Long: cName = modEvalIOEntry.FindColByHeaderExact(ws, "氏名"): If cName = 0 Then cName = modEvalIOEntry.FindColByHeaderExact(ws, "利用者名"): If cName = 0 Then cName = modEvalIOEntry.FindColByHeaderExact(ws, "名前")
frmEval.Controls("txtName").Text = CStr(ws.Cells(ws.rows.Count, cName).End(xlUp).value)



End Sub

