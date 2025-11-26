Attribute VB_Name = "îzóÒÇ…ëµÇ¶ÇÈè¨ÉwÉãÉpÅ["
Public Function AsLongArray(ByVal v As Variant) As Variant
    If IsEmpty(v) Then Exit Function
    If IsArray(v) Then AsLongArray = v: Exit Function
    If IsObject(v) Then
        Dim i As Long, arr() As Long
        ReDim arr(1 To v.Count)
        For i = 1 To v.Count
            arr(i) = CLng(v(i))
        Next
        AsLongArray = arr
    End If
End Function

