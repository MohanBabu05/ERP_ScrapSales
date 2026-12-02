Attribute VB_Name = "MainModule"
Dim conModule As ADODB.Connection
Dim rsnum As New Recordset
Public con As New Connection
Global GSNO As Integer
Public Function GenNumber(ByVal Fieldname As String, ByVal TableName As String, ByVal Condition As String, Optional DB As Connection) As String
Set conModule = New Connection

'conModule.Open connectstring
'conModule.CursorLocation = adUseClient
'conModule.Open "PROVIDER=MSDataShape;" + connectstring
'conModule.CommandTimeout = 0
GenNumber = ""

If rsnum.State = 1 Then rsnum.Close
   rsnum.Open " select isnull(max(RIGHT(isnull(" & Fieldname & ",0),6)),0)+1 as idd from " & TableName & " " & Condition, DB, adOpenStatic, adLockReadOnly
    
    If rsnum.EOF = False Then
        If Len(rsnum!idd <= 6) Then
            GenNumber = Format(YearNo, "00") + Format(rsnum!idd, "000000")
        Else
            GenNumber = Format(YearNo, "00") + Format(rsnum!idd, "0000000")
        End If
    End If
End Function

Public Sub Open_Connection()
con.CursorLocation = adUseClient
con.Open "PROVIDER=MSDataShape;" + connectstring
con.CommandTimeout = 0

End Sub
Public Static Sub QueryCat(sQry As String, Optional ByRef vReturn As Variant)
Dim sBuff As Variant
    If IsMissing(vReturn) Then
        If IsEmpty(sBuff) Then
            sBuff = sQry
        Else
            sBuff = sBuff & vbCrLf & sQry
        End If
    Else
        vReturn = ""
        vReturn = sBuff & vbCrLf & sQry
        sBuff = Empty
    End If
End Sub

Public Sub SetSpreadCol1(Spd As fpSpread, ByVal Col As Integer, ByVal head As String, ByVal celltype As CellTypeConstants, Optional ByVal iColWth As Integer = 0, Optional ByVal DecWth As Integer = 0, Optional ByVal HideCol As Boolean = False, Optional ByVal IsLock As Boolean = True)
On Error GoTo SetSpreadCol_Error
    With Spd
        .Col = Col
        .row = -1: .celltype = celltype
        If iColWth <> 0 Then .ColWidth(Col) = iColWth
        If HideCol = True Then
          .ColHidden = True
        Else
          .ColHidden = False
        End If
        .Protect = True
        If IsLock = True Then .Lock = True Else .Lock = False
        If celltype = CellTypeNumber And DecWth >= 0 Then .TypeNumberDecPlaces = DecWth
        .ColHeaderRows = 1
        .SetText Col, 0, head
    End With
Exit Sub
SetSpreadCol_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SetSpreadCol of Module RMIMod"
End Sub

Public Function GetText(Spd As fpSpread, ByVal iCOL As Integer, ByVal iRow As Integer) As String
On Error GoTo GetText_Error
   With Spd
        .Col = iCOL: .row = iRow: GetText = .Text
   End With
Exit Function
GetText_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GetText of Module RMIMod"
End Function

Public Sub SetTag(Spd As fpSpread, ByVal sValue As String, ByVal iCOL As Integer, ByVal iRow As Integer)

On Error GoTo SetTag_Error
   With Spd
        .Col = iCOL: .row = iRow: .CellTag = sValue
   End With
Exit Sub
SetTag_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SetTag of Module Module1"
End Sub
Public Function GetTag(Spd As fpSpread, ByVal iCOL As Integer, ByVal iRow As Integer) As String
On Error GoTo GetTag_Error
   With Spd
        .Col = iCOL: .row = iRow: GetTag = .CellTag
   End With
Exit Function
GetTag_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GetTag of Module RMIMod"
End Function

Public Sub SetSpreadColold(Spd As fpSpread, ByVal Col As Integer, ByVal head As String, ByVal celltype As CellTypeConstants, Optional ByVal DecWth As Integer = 0, Optional MinVal As Double = 0, Optional Maxval As Double = 9999999.99)
On Error GoTo SetSpreadCol_Error
    With Spd
        .row = -1: .Col = Col: .celltype = celltype:


        .TypeNumberDecPlaces = DecWth


        If celltype = CellTypeNumber Then
            .TypeNumberMin = MinVal
            .TypeNumberMax = Maxval
        End If

        .ColHeaderRows = 1
        .SetText Col, 0, head
    End With
Exit Sub
SetSpreadCol_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SetSpreadCol of Module RMIMod"
End Sub
Public Sub SetSpreadCol(Spd As fpSpread, ByVal Col As Integer, ByVal head As String, ByVal celltype As CellTypeConstants, Optional ByVal iColWth As Integer = 0, Optional ByVal DecWth As Integer = 0, Optional ByVal HideCol As Boolean = False, Optional ByVal IsLock As Boolean = True)
On Error GoTo SetSpreadCol_Error
    With Spd
        .Col = Col
        .row = -1: .celltype = celltype
        If iColWth <> 0 Then .ColWidth(Col) = iColWth
        If HideCol = True Then
          .ColHidden = True
        Else
          .ColHidden = False
        End If
        .Protect = True
        If IsLock = True Then .Lock = True Else .Lock = False
        If celltype = CellTypeNumber And DecWth > 0 Then .TypeNumberDecPlaces = DecWth
        .ColHeaderRows = 1
        .SetText Col, 0, head
    End With
Exit Sub
SetSpreadCol_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SetSpreadCol of Module RMIMod"
End Sub



