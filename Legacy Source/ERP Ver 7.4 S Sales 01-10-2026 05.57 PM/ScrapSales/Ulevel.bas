Attribute VB_Name = "Module1"
Public Sub ToAlphanumNoSp(Obj As Object, maxlen As Integer, KeyAscii As Integer)
'On Error Resume Next
    If (KeyAscii >= 97 And KeyAscii <= 122) Then
    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
         KeyAscii = 32 Or KeyAscii >= 48 And KeyAscii <= 57) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
       KeyAscii = 0
    End If
End Sub


