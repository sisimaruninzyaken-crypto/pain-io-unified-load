Attribute VB_Name = "Module3"
Sub ListFrmEvalControls()
    Dim c As Control
    For Each c In frmEval.Controls
        Debug.Print TypeName(c), c.name, "Top=" & c.Top, "Left=" & c.left
    Next
End Sub

