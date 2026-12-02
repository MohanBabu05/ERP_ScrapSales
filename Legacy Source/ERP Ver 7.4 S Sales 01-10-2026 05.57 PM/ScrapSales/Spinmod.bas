Attribute VB_Name = "Spinmod"
Global Const head As String = " Kalsofte "
Global rnd As Double
Global Divcode As String
Global CompName As String
Global CompCode As String
Global Repindex As Integer
Global connectstring As String
Global YearNo  As String
Global yfdate As String
Global yldate As String
Global OpgStk As String
Global pdate As Date
Global divname, DivAbbr As String
Global usrid As String
Global Ini_file As String
Global ulevel As Integer
Global CustLen As Integer
Global abc As Long
Global mfdate As Date
Global mldate As Date
Global rh As String
Global rh1 As String
Global ln As String
Global sp As String
Global Const ModuleNo As String = 15
Global deltype As String     'Deletion type
Global DelOrdType As String  'Delivery order type
Global ConType As String     'Contract type
Global TrnType As String
Global YarnType As String    'Yarn Type
Global CrType As String      'Credit Type
Global AdjType As String     'Adjustment type
Global SalType
Global Label As String
Global Invoicetype As String 'Invoice type
Global SoldInvType As String 'Sold invoice type
Global InvPrnType As String  'Invoice plain format Print
Global trnyearflg As String 'check for Tranyear empty
Global TypeInd As Integer
Global Prod As String
Global CustId As String
Global CustId1 As String
'''Multi User
Global gl_Database As String
Global gl_Server As String
Global gl_userId As String
Global gl_Passwd As String
Global gl_Driver As String
Global gl_Cmpnylst As Integer
Global gl_Divlst As Integer
Global gl_db As String
Public adocon As ADODB.Connection

Global GSTRDBNAME As String
Global DBUser As String
Global DBPWD As String
Global GSERVER As String

Global dCRindex As Integer
Global crupe As String
Global cslname As String
Global cadd As String
Global ccity As String
Global cpin As String
Global crs As String
Global cdbdt As String
Global csupcd As String
Global cdbno As String
Global cyfdate As String
Global cytdate As String
Global cfdate As String
Global ctdate As String
Global repformula As String
Global cbqty As Double
Global cbkgs As Double
Global cbval As Double
Global cf1 As String
Global CType As String
Global CNo As String
Global cyear As String
Global cpmonth As Double
Global cnomonth As Double
Global cdiv As String

'Global dv As New DataEnvironment1
'Dim dv1 As New DataEnvironment1
Global MIS_InvType As String
Public nullcheck
'Define the Backend
Global Const backend As String = "Sql Server"
'Define the Module
Global Const Module As String = "Invoicing"
'Declear the Ini file name
Public Const pagelen As Integer = 64
Global PartyTypeStr As String

Dim ST1() As String
Dim p, l As Integer
Global Agentstr As String
Global brokerstr As String
Global custstr As String


Global Const MasCust = 0
Global Const mnuUnit = 1
Global Const mnutax = 2
Global Const mnup = 3
Global Const mnuinvtype = 4
Global Const mnuCexInv = 5

Global Addallow As Boolean

Global intervalMinutes As Integer
Global IdealMinutes As Integer

Global LoginType As String
Global Autologoff As String
Global RsGrid As Recordset

Global Gbl_MenuName As String

Public Function NWord(num As Long) As String
   On Error GoTo NWord_Error

Select Case num
    Case Is = 1
        NWord = "One"
    Case Is = 2
        NWord = "Two"
    Case Is = 3
        NWord = "Three"
    Case Is = 4
        NWord = "Four"
    Case Is = 5
        NWord = "Five"
    Case Is = 6
        NWord = "Six"
    Case Is = 7
        NWord = "Seven"
    Case Is = 8
        NWord = "Eight"
    Case Is = 9
        NWord = "Nine"
    Case Is = 10
        NWord = "Ten"
    Case Is = 11
        NWord = "Eleven"
    Case Is = 12
        NWord = "Twelve"
    Case Is = 13
        NWord = "Thirteen"
    Case Is = 14
        NWord = "Fourteen"
    Case Is = 15
        NWord = "Fifteen"
    Case Is = 16
        NWord = "Sixteen"
    Case Is = 17
        NWord = "Seventeen"
    Case Is = 18
        NWord = "Eighteen"
    Case Is = 19
        NWord = "Nineteen"
    Case Is = 20
        NWord = "Twenty"
    Case Is = 30
        NWord = "Thirty"
    Case Is = 40
        NWord = "Forty"
    Case Is = 50
        NWord = "Fifty"
    Case Is = 60
        NWord = "Sixty"
    Case Is = 70
        NWord = "Seventy"
    Case Is = 80
        NWord = "Eighty"
    Case Is = 90
        NWord = "Ninety"
    Case Is = 100
        NWord = "Hundred"
End Select

   On Error GoTo 0
   Exit Function

NWord_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure NWord of Module Spinmod", vbInformation, head
End Function
Public Sub adddelmod(tol As Object)
On Error Resume Next
'This is used to disable the required buttons when add  operation performs
    tol(0).Enabled = False  'ADD
    tol(1).Enabled = False  'MOD
    tol(2).Enabled = False  'DEL
    tol(3).Enabled = False  'LIST
    tol(4).Enabled = False  'QUERY
    tol(5).Enabled = False  'FIRST
    tol(6).Enabled = False  'NEXT
    tol(7).Enabled = False  'PREVIOUS
    tol(8).Enabled = False  'LAST
    tol(9).Enabled = True   'SAVE
    tol(10).Enabled = True  'CANCEL
    tol(11).Enabled = False 'EXIT
    tol(12).Enabled = False  'Print
End Sub
Public Sub query(tol As Object)
    On Error Resume Next
    'This procedure for Query
     tol(0).Enabled = True      'ADD
     tol(1).Enabled = True      'MOD
     tol(2).Enabled = True      'DEL
     tol(3).Enabled = True      'LIST
     tol(4).Enabled = True      'QUERY
     tol(5).Enabled = True      'FIRST
     tol(6).Enabled = True      'NEXT
     tol(7).Enabled = True      'PREVIOUS
     tol(8).Enabled = True      'LAST
     tol(9).Enabled = False     'SAVE
     tol(10).Enabled = False    'CANCEL
     tol(11).Enabled = True     'EXIT
End Sub
Public Sub NEWFORM(tol As Object, Sno As Integer)
'This is used for cancel  and form load button.
On Error Resume Next
If Sno <> 0 Then
    On Error Resume Next
    Dim DB As New Connection
    DB.Open connectstring
    Dim Rs As New Recordset
    
    Set Rs = New Recordset
    Rs.Open "SELECT SNO,FORM_NAME,ADD_FLG,MOD_FLG,DEL_FLG FROM USERLEVEL WHERE DIVCODE = '" & Divcode & "' AND MODULE =" & ModuleNo & " AND ULEVEL = " & ulevel & " AND SNO = " & Sno, DB, adOpenStatic
    
        If Rs.RecordCount > 0 Then
            If Rs("ADD_FLG") = "Y" Then tol(0).Enabled = True Else tol(0).Enabled = False
            If Rs("MOD_FLG") = "Y" Then tol(1).Enabled = True Else tol(1).Enabled = False
            If Rs("DEL_FLG") = "Y" Then tol(2).Enabled = True Else tol(2).Enabled = False
            tol(3).Enabled = True   'LIST
            tol(4).Enabled = True   'FIND
            tol(5).Enabled = True   'FIRST
            tol(6).Enabled = True   'NEXT
            tol(7).Enabled = True   'PREVIOUS
            tol(8).Enabled = True   'LAST
            tol(9).Enabled = False  'SAVE
            tol(10).Enabled = False 'CANCEL
            tol(11).Enabled = True  'EXIT
            tol(12).Enabled = True  'Print
        Else
            tol(0).Enabled = True   'ADD
            tol(1).Enabled = True   'MOD
            tol(2).Enabled = True   'DEL
            tol(3).Enabled = True   'LIST
            tol(4).Enabled = True   'FIND
            tol(5).Enabled = True   'FIRST
            tol(6).Enabled = True   'NEXT
            tol(7).Enabled = True   'PREVIOUS
            tol(8).Enabled = True   'LAST
            tol(9).Enabled = False  'SAVE
            tol(10).Enabled = False 'CANCEL
            tol(11).Enabled = True  'EXIT
            tol(12).Enabled = True  'Print
        End If
 Else
    tol(0).Enabled = True   'add
    tol(1).Enabled = True   'mod
    tol(2).Enabled = True   'del
    tol(3).Enabled = True   'FIND
    tol(4).Enabled = True   'LIST
    tol(5).Enabled = True   'FIRST
    tol(6).Enabled = True   'NEXT
    tol(7).Enabled = True   'PREVIOUS
    tol(8).Enabled = True   'LAST
    tol(9).Enabled = False  'SAVE
    tol(10).Enabled = False 'CANCEL
    tol(11).Enabled = True  'EXIT
    tol(12).Enabled = True  'Print
 End If
Exit Sub
End Sub

Public Sub NEWFORM07122008(tol As Object, NO As Integer)
'This is used for cancel  and form load button.
On Error Resume Next
If NO <> 0 Then
On Error Resume Next
Dim DB As New Connection
DB.Open connectstring
Dim Rs As New Recordset
Rs.Open "SELECT SNO,FORM_NAME,ADD_FLG,MOD_FLG,DEL_FLG FROM USERLEVEL WHERE DIVCODE = '" & Divcode & "' AND MODULE =5 AND ULEVEL = " & ulevel & " AND SNO = " & NO, DB
  If Rs.RecordCount > 0 Then
    If Rs("ADD_FLG") = "Y" Then tol(0).Enabled = True Else tol(0).Enabled = False
    If Rs("MOD_FLG") = "Y" Then tol(1).Enabled = True Else tol(1).Enabled = False
    If Rs("DEL_FLG") = "Y" Then tol(2).Enabled = True Else tol(2).Enabled = False
    tol(3).Enabled = True   'LIST
    tol(4).Enabled = True   'LIST
    tol(5).Enabled = True   'FIRST
    tol(6).Enabled = True   'NEXT
    tol(7).Enabled = True   'PREVIOUS
    tol(8).Enabled = True   'LAST
    tol(9).Enabled = False  'SAVE
    tol(10).Enabled = False 'CANCEL
    tol(11).Enabled = True  'EXIT
 Else
    tol(0).Enabled = True   'add
    tol(1).Enabled = True   'mod
    tol(2).Enabled = True   'del
    tol(3).Enabled = True   'LIST
    tol(4).Enabled = True   'find
    tol(5).Enabled = True   'FIRST
    tol(6).Enabled = True   'NEXT
    tol(7).Enabled = True   'PREVIOUS
    tol(8).Enabled = True   'LAST
    tol(9).Enabled = False  'SAVE
    tol(10).Enabled = False 'CANCEL
    tol(11).Enabled = True  'EXIT
 End If
 End If
End Sub

Public Sub las(tol As Object)
   On Error GoTo las_Error

       tol(6).Enabled = False
       tol(8).Enabled = False
       tol(5).Enabled = True
       tol(7).Enabled = True

   On Error GoTo 0
   Exit Sub

las_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure las of Module Spinmod", vbInformation, head
End Sub
Public Sub FIR(tol As Object)
   On Error GoTo FIR_Error

       tol(5).Enabled = False
       tol(7).Enabled = False
       tol(6).Enabled = True
       tol(8).Enabled = True

   On Error GoTo 0
   Exit Sub

FIR_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure FIR of Module Spinmod", vbInformation, head
End Sub
Public Sub cancl(tol As Object, NO As Integer)
On Error Resume Next
If Opt = 0 Then
Dim DB As New Connection
DB.Open connectstring
Dim Rs As New Recordset
Rs.Open "SELECT SNO,FORM_NAME,ADD_FLG,MOD_FLG,DEL_FLG FROM USERLEVEL WHERE DIVCODE = '" & Divcode & "' AND MODULE =5 AND ULEVEL = " & ulevel & "  AND SNO = " & NO, DB
    If Rs("ADD_FLG") = "Y" Then tol(0).Enabled = True Else tol(0).Enabled = False
    If Rs("MOD_FLG") = "Y" Then tol(1).Enabled = True Else tol(1).Enabled = False
    If Rs("DEL_FLG") = "Y" Then tol(2).Enabled = True Else tol(2).Enabled = False
    tol(3).Enabled = True  'LIST
    tol(5).Enabled = True  'FIRST
    tol(6).Enabled = True  'NEXT
    tol(7).Enabled = True  'PREVIOUS
    tol(8).Enabled = True  'LAST
    tol(9).Enabled = False 'SAVE
    tol(10).Enabled = False 'CANCEL
    tol(11).Enabled = True 'EXIT
    tol(12).Enabled = True  'Print
Else
    tol(0).Enabled = True  'add
    tol(1).Enabled = True  'mod
    tol(2).Enabled = True  'del
    tol(3).Enabled = True  'LIST
    tol(5).Enabled = True  'FIRST
    tol(6).Enabled = True  'NEXT
    tol(7).Enabled = True  'PREVIOUS
    tol(8).Enabled = True  'LAST
    tol(9).Enabled = False 'SAVE
    tol(10).Enabled = False 'CANCEL
    tol(11).Enabled = True 'EXIT
    tol(12).Enabled = True  'Print
End If
End Sub

Public Sub navi(tol As Object)
On Error Resume Next
    tol(0).Enabled = False 'ADD
    tol(1).Enabled = False 'MOD
    tol(2).Enabled = False 'DEL
    tol(3).Enabled = False 'LIST
    tol(9).Enabled = False 'SAVE
    tol(10).Enabled = True 'CANCEL
    tol(11).Enabled = True 'EXIT
End Sub
Public Sub PREV(tol As Object)
   On Error GoTo PREV_Error

    tol(5).Enabled = False
    tol(7).Enabled = False
    tol(6).Enabled = True
    tol(8).Enabled = True

   On Error GoTo 0
   Exit Sub

PREV_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure PREV of Module Spinmod", vbInformation, head
End Sub
Public Sub NEX(tol As Object)
   On Error GoTo NEX_Error

    tol(6).Enabled = False
    tol(8).Enabled = False
    tol(5).Enabled = True
    tol(7).Enabled = True

   On Error GoTo 0
   Exit Sub

NEX_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure NEX of Module Spinmod", vbInformation, head
End Sub
Public Function fnyfdate(dmyr)
   On Error Resume Next

c = Mid$(dmyr, 4, 2)
If c = "01" Or c = "02" Or c = "03" Then
    fnyfdate = "01/04/" + CStr(Val(Mid$(dmyr, 7, 4)) - 1)
Else
   fnyfdate = "01/04/" + Mid$(dmyr, 7, 4)
End If

End Function

Public Function fnyldate(dmyr)
   On Error Resume Next

c = Mid$(dmyr, 4, 2)
If c = "01" Or c = "02" Or c = "03" Then
    fnyldate = "31/03/" + Mid$(dmyr, 7, 4)
Else
    fnyldate = "31/03/" + CStr(Val(Mid$(dmyr, 7, 4)) + 1)
End If
   
End Function

Public Function fnyopym(dmyr)
   On Error Resume Next

c = Mid$(dmyr, 4, 2)
If c = "01" Or c = "02" Or c = "03" Then
    fnyopym = CStr(Val(Mid$(dmyr, 7, 4)) - 1) + "04"
Else
    fnyopym = Mid$(dmyr, 7, 4) + "04"
End If

   
End Function

Public Function fnmfdate(dmyr)
fnmfdate = "01/" + Mid$(dmyr, 4, 2) + "/" + Mid$(dmyr, 7, 4)
End Function

Public Function fnylastym(dmyr)
   On Error Resume Next

c = Mid$(dmyr, 4, 2)
If c = "01" Or c = "02" Or c = "03" Then
    fnylastym = "03" + Mid$(dmyr, 7, 4)
Else
    fnylastym = "03" + CStr(Val(Mid$(dmyr, 7, 4) + 1))
End If
   
End Function
Public Function fnmldate(dmyr)
   On Error Resume Next

Select Case Val(Mid$(dmyr, 4, 2))
Case 1, 3, 5, 7, 8, 10, 12
    fnmldate = "31/" + Mid$(dmyr, 4, 7)
Case 4, 6, 9, 11
    fnmldate = "30/" + Mid$(dmyr, 4, 7)
Case 2
    If Val(Mid$(dmyr, 7, 4)) Mod 4 = 0 Then
        fnmldate = "29/" + Mid$(dmyr, 4, 7)
    Else
        fnmldate = "28/" + Mid$(dmyr, 4, 7)
    End If
End Select

   
End Function
Public Function Num_To_Word(what_num As Double) As String
'Parameter what_num
   Dim n_hcrore As Double
   Dim n_bcrore As Double
   Dim n_crores As Double
   Dim n_lacs As Double
   Dim n_thousand As Double
   Dim n_hundred As Double
   Dim n_lt100 As Double
   Dim n_paise As Double
   
   
   'STORE 0 TO n_crores, n_lacs, n_thousand, n_hundred, n_lt100, n_paise
   
   ' Maximum Number is 999,99,99,999.99
   
   On Error GoTo Num_To_Word_Error

   If what_num <= 0 Or what_num > 9999999999.99 Then
'      Return  'Cannot Print this Number'
   End If
   
   'SET DECIMALS TO 18
   
   If what_num >= 10000000 Then    ' && 1,00,00,000
      n_crores = Int(what_num / 10000000)
   End If
   
   If what_num >= 100000 Then   '  && 1,00,000 THEN
      n_lacs = Int((what_num - (n_crores * 10000000)) / 100000)
   End If
   
   If what_num >= 1000 Then     '&& 1,000
      n_thousand = Int((what_num - (n_crores * 10000000) - (n_lacs * 100000)) / 1000)
   End If
   
   If what_num >= 100 Then     ''&& 100
      n_hundred = Int((what_num - (n_crores * 10000000) - (n_lacs * 100000) - (n_thousand * 1000)) / 100)
   End If
   
   n_lt100a = what_num - (n_crores * 10000000) - (n_lacs * 100000) - (n_thousand * 1000) - (n_hundred * 100)
   
   n_lt100 = Int(n_lt100a)
   
   n_paise = Round(((n_lt100a - n_lt100) * 100), 0)
   
   'SET DECIMALS TO 2
   
   '-------------------
   
   all_word = " "
   
   If Int(what_num) > 0 Then
      If Int(what_num) > 1 Then
         all_word = "Rupees."
      Else
         all_word = "Rupee."
      End If
   End If
   
   '------------- CRORES
   
   If n_crores > 0 Then
      
      If n_crores > 99 Then
         
         n_hcrore = Int(n_crores / 100)             ''&& HUNDRED CRORES
         n_bcrore = n_crores - (n_hcrore * 100)     ''&& BALANCE CRORES
         
         all_word = all_word + " " + base_num(n_hcrore) + "HUNDRED"
         
         If n_bcrore > 0 Then
            all_word = all_word + " " + base_num(n_bcrore)
         End If
         
      Else
         all_word = all_word + " " + base_num(n_crores)
      End If
      
      If n_crores = 1 Then
         all_word = all_word + " CRORE"
      Else
         all_word = all_word + " CRORES"
      End If
      
   End If
   
   
   '------------- LAKHS
   
   If n_lacs > 0 Then
      
      all_word = all_word + " " + base_num(n_lacs)
      
      If n_lacs = 1 Then
         all_word = all_word + " LAKH"
      Else
         all_word = all_word + " LAKHS"
      End If
      
   End If
   
   '------------- THOUSANDS
   
   If n_thousand > 0 Then
      all_word = all_word + " " + base_num(n_thousand) + " THOUSAND"
   End If
   
   '------------- HUNDREDS
   
   If n_hundred > 0 Then
      all_word = all_word + " " + base_num(n_hundred) + " HUNDRED"
   End If
   
   '------------- LESS THAN HUNDRED
   
   If n_lt100 > 0 Then
      all_word = all_word + " " + base_num(n_lt100)
   End If
   
   '------------- PAISE
   
   If n_paise > 0 Then
      
      all_word = all_word + IIf(Int(what_num) > 0, " And ", "") + "Paise " + base_num(n_paise)
      
   End If
   
   '------------
   
   all_word = all_word + " ONLY"
   
  ' RETURN (all_word)
  Num_To_Word = all_word



   On Error GoTo 0
   Exit Function

Num_To_Word_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Num_To_Word of Module Spinmod", vbInformation, head

End Function
'!*****************************************************************************
'!
'!       Function: BASE_NUM()
'!
'!*****************************************************************************
Public Function base_num(n_number As Double) As String
Dim n_tens As Double
Dim n_lt19 As Double

  ' Parameter n_number
   
   On Error Resume Next

   c_word = ""
   
   If n_number <> 0 Then
      
      c_tens = ""
      c_lt19 = ""
      n_tens = 0
      n_lt19 = 0
      
      If n_number > 19 Then
         n_tens = Int((n_number / 10)) * 10
         n_lt19 = n_number - n_tens
      Else
         n_lt19 = n_number
      End If
      
      If n_tens <> 0 Then
         c_tens = num_inword(n_tens) + IIf(n_lt19 <> 0, " ", "")
      End If
      
      c_lt19 = num_inword(n_lt19)
      
      c_word = c_tens + c_lt19
      
   End If
   
   base_num = c_word
End Function
'!*****************************************************************************
'!
'!       Function: NUM_INWORD()
'!
'!*****************************************************************************
Public Function num_inword(in_num As Double) As String
 '  Parameter in_num
On Error Resume Next

   out_word = ""
 
   Select Case in_num
   Case 1
      'out_word = "ONE"
      out_word = "One"
   Case 2
      'out_word = " TWO"
      out_word = " Two"
   Case 3
      'out_word = " THREE"
      out_word = " Three"
   Case 4
      'out_word = "FOUR"
      out_word = "Four"
   Case 5
      'out_word = "FIVE"
      out_word = "Five"
   Case 6
      'out_word = "SIX"
      out_word = "Six"
   Case 7
      'out_word = "SEVEN"
      out_word = "Seven"
   Case 8
      'out_word = "EIGHT"
      out_word = "Eight"
   Case 9
      out_word = "Nine"
   Case 10
      out_word = "Ten"
   Case 11
      out_word = "Eleven"
   Case 12
      out_word = "Twelve"
   Case 13
      out_word = "Thirteen"
   Case 14
      'out_word = "FOURTEEN"
       out_word = "Fourteen"
   Case 15
      'out_word = "FIFTEEN"
      out_word = "Fifteen"
   Case 16
      'out_word = "SIXTEEN"
      out_word = "Sixteen"
   Case 17
     ' out_word = "SEVENTEEN"
     out_word = "Seventeen"
   Case 18
      'out_word = "EIGHTEEN"
       out_word = "Eighteen"
   Case 19
      'out_word = "NINETEEN"
        out_word = "Nineteen"
   Case 20
      'out_word = "TWENTY"
      out_word = "Twenty"
   Case 30
      'out_word = "THIRTY"
      out_word = "Thirty"
   Case 40
      'out_word = "FORTY"
      out_word = "Forty"
   Case 50
     out_word = "Fifty"
      'out_word = "FIFTY"
   Case 60
      'out_word = "SIXTY"
      out_word = "Sixty"
   Case 70
      'out_word = "SEVENTY"
      out_word = "Seventy"
   Case 80
      'out_word = "EIGHTY"
      out_word = "Eighty"
   Case 90
      'out_word = "NINETY"
      out_word = "Ninety"
   End Select
      'RETURN (out_word)
  '    out_word = "SIXTY"
    num_inword = out_word

         
End Function
': EOF: TSAYWORD.PRG


Public Sub enabdisab(tol)
   On Error Resume Next

Set NewCon = New Connection
NewCon.Open connectstring
Set butenabrs = New Recordset
butenabrs.Open "select addition,modification,deletion,additionno,modificationno,deletionno from pp_level where alevel = " & ulevel & " ", NewCon, adOpenStatic
    'addno
    If butenabrs(0).value = "N" Then
        tol(0).Enabled = False  'ADD
    ElseIf butenabrs(0).value = "Y" And butenabrs(3).value = "Y" And addno = "Y" Then
        tol(0).Enabled = False  'ADD
    ElseIf butenabrs(0).value = "Y" Then
        tol(0).Enabled = True  'ADD
    End If
    
    If butenabrs(1).value = "N" Then
        tol(1).Enabled = False  'MOD
    Else: butenabrs(1).value = "N"
        tol(1).Enabled = True  'MOD
    End If
    
    If butenabrs(2).value = "N" Then
        tol(2).Enabled = False  'DEL
    Else
        tol(2).Enabled = True  'DEL
    End If
    

End Sub


Public Sub Norecfound(tol As Object)
'This is used to disable the required buttons when add  operation performs
   On Error Resume Next

    tol(0).Enabled = True 'ADD
    tol(1).Enabled = False  'MOD
    tol(2).Enabled = False  'DEL
    tol(3).Enabled = False  'LIST
    'TOL(4).Enabled = False  'QUERY
    tol(5).Enabled = False  'FIRST
    tol(6).Enabled = False  'NEXT
    tol(7).Enabled = False  'PREVIOUS
    tol(8).Enabled = False  'LAST
    tol(9).Enabled = False  'SAVE
    tol(10).Enabled = False  'CANCEL
    tol(11).Enabled = True 'EXIT
   
End Sub

Public Sub ToAlphanum1(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

   If (KeyAscii >= 97 And KeyAscii <= 122) Then
    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
             KeyAscii = 32 Or KeyAscii >= 44 And KeyAscii <= 59) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    Beep
    End If

   
End Sub
Public Sub validlen(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

 If (KeyAscii >= 97 And KeyAscii <= 122) Then
    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
             KeyAscii = 32 Or KeyAscii >= 49 And KeyAscii <= 59) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    Beep
    End If

   
End Sub
Public Sub ToUpCase(Ofld As Object, KeyAscii As Integer, Optional maxlen As Integer)
On Error Resume Next
    If maxlen = 0 Then maxlen = 300
    'If Len(Trim(Ofld)) < maxlen Then
    If (KeyAscii >= 97 And KeyAscii <= 122) Then
        KeyAscii = KeyAscii - 32
    End If
    If (KeyAscii = 9 Or KeyAscii = 13) Then
        KeyAscii = 0
    End If
End Sub
'Public Sub tonumary(obj As Object, maxlen As Integer, KeyAscii As Integer, Index As Integer)
'   On Error Resume Next
'
' If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
'    'to allow numbers,decimal pt and backspace
'    Else
'        KeyAscii = 0
'
'    End If
'    If Not (InStr(obj(Index).Text, ".") = 0) And KeyAscii = 46 Then
'    'to check for 2nd occurence of decimal pt
'    KeyAscii = 0
'    End If
'    If Not (InStr(obj(Index).Text, ".") = 0) And Len(obj(Index)) - InStr(obj(Index), ".") = 2 And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
'         KeyAscii = 0
'    End If
'    If Len(obj(Index)) = maxlen And KeyAscii <> 46 And (InStr(obj(Index), ".") = 0) And KeyAscii <> 8 And KeyAscii <> 9 Then
'    KeyAscii = 0
'    End If
'
'
'End Sub
Public Sub todate(Obj As Object, KeyAscii As Integer)
   On Error Resume Next

    If Not ((KeyAscii >= 47 And KeyAscii <= 57) Or _
             KeyAscii = 8 Or KeyAscii = 9) Then
        KeyAscii = 0
    End If
    If KeyAscii = 47 And Not (Len(Obj) = 2 Or Len(Obj) = 5) Then KeyAscii = 0
    If (KeyAscii >= 48 And KeyAscii <= 57) And (Len(Obj) = 2 Or Len(Obj) = 5) Then KeyAscii = 0

  
End Sub
Public Sub todateNEW(Obj As Object, KeyAscii As Integer)
   On Error Resume Next
    If KeyAscii <> 9 And KeyAscii <> 8 Then
    If Len(Obj) < 10 Then
    If Not ((KeyAscii >= 47 And KeyAscii <= 57) Or _
             KeyAscii = 8 Or KeyAscii = 9) Then
        KeyAscii = 0
    End If
    If KeyAscii = 47 And Not (Len(Obj) = 2 Or Len(Obj) = 5) Then KeyAscii = 0
    If (KeyAscii >= 48 And KeyAscii <= 57) And (Len(Obj) = 2 Or Len(Obj) = 5) Then KeyAscii = 0
    Else
        KeyAscii = 0
    End If
  End If
End Sub
Public Sub Tonum1(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer = 0)
  On Error Resume Next

    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
    KeyAscii = 0
    End If
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = 3 + ary And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
   End If

End Sub
Public Sub ToNum(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer = 0)
   On Error Resume Next
    
    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
    KeyAscii = 0
    End If
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = 2 + ary And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
   End If
End Sub
Public Sub ToNumPer(Obj As Object, maxlen As Integer, Optional ind As Integer = 0)
   If Val(Obj) > 100 Then
    MsgBox "Percentage must be less then 100", vbInformation, head
    If ind = 0 Then
        Obj = ""
        Obj.SetFocus
    Else
        Obj = ""
        Obj.Col = ind
        Obj.SetFocus
        Exit Sub
    End If
    Exit Sub
   End If
End Sub
Public Sub ToNumPin(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer = 0)
   On Error Resume Next
    
    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    If Len(Obj) = 3 And KeyAscii <> 32 Then
        KeyAscii = 32
    Else
    End If
    Else
        KeyAscii = 0
    End If
End Sub
Public Sub ToWeight(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer)

   On Error GoTo ToWeight_Error

    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
    KeyAscii = 0
    End If
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = 3 And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
   End If

   On Error GoTo 0
   Exit Sub

ToWeight_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToWeight of Module Spinmod", vbInformation, head

End Sub

Public Sub Tomarks(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer)
   On Error GoTo Tomarks_Error

    If KeyAscii = 46 Or KeyAscii = 65 Or KeyAscii = 97 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
    KeyAscii = 0
    End If
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = 2 And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
   End If

   On Error GoTo 0
   Exit Sub

Tomarks_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Tomarks of Module Spinmod", vbInformation, head
End Sub
Public Sub tolowcase(Ofld As Object, KeyAscii As Integer)
   On Error GoTo tolowcase_Error

    If (KeyAscii >= 65 And KeyAscii <= 90) Then
        KeyAscii = KeyAscii + 32
    End If

   On Error GoTo 0
   Exit Sub

tolowcase_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure tolowcase of Module Spinmod", vbInformation, head
End Sub

Public Sub ToAlphaNumber(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

If Len(Ofld) < maxlen Then
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             (KeyAscii >= 65 And KeyAscii <= 90) Or _
            (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 45 Or KeyAscii = 95 Or _
            KeyAscii = 47 Or KeyAscii = 37 Or KeyAscii = 9 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If

  
End Sub
Public Sub ToAlphaNumbermail(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
On Error Resume Next

If Len(Ofld) < maxlen Then
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             (KeyAscii >= 65 And KeyAscii <= 90) Or _
            (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 45 Or KeyAscii = 95 Or KeyAscii = 46 Or _
            KeyAscii = 47 Or KeyAscii = 37 Or KeyAscii = 9 Or KeyAscii = 8 Or KeyAscii = 64 Or KeyAscii = 62) Then
        KeyAscii = 0
    End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If
End Sub
Public Sub ToAlphaNumbernew(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

If Len(Ofld) < maxlen Then
'if ksyascii=38 or keyascii=40 or KeyAscii=41 or
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             (KeyAscii >= 65 And KeyAscii <= 90) Or _
            (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 45 Or KeyAscii = 46 Or KeyAscii = 44 Or _
            KeyAscii = 47 Or KeyAscii = 40 Or KeyAscii = 38 Or KeyAscii = 41 Or KeyAscii = 9 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If

  
End Sub
Public Sub ToAlphaNumberweb(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
On Error Resume Next
If Len(Ofld) < maxlen Then
If Len(Ofld) < 4 Then
    KeyAscii = 0
Else
If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             (KeyAscii >= 65 And KeyAscii <= 90) Or _
            (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 45 Or KeyAscii = 46 Or KeyAscii = 44 Or _
            KeyAscii = 47 Or KeyAscii = 40 Or KeyAscii = 38 Or KeyAscii = 41 Or KeyAscii = 9 Or KeyAscii = 8) Then
        KeyAscii = 0
    End If
End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If
End Sub

Public Sub ToAlpha(fld As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

If Len(fld) < maxlen Then
    If Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
           (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 9 Or KeyAscii = 46 Or KeyAscii = 44 Or KeyAscii = 13) Then
            KeyAscii = 0
    End If
Else
    KeyAscii = 0
End If

  
End Sub
Public Sub Tochar(fld As Object, KeyAscii As Integer)
    On Error Resume Next

    If Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
           (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 32 Or KeyAscii = 9 Or KeyAscii = 46 Or KeyAscii = 44 Or KeyAscii = 13) Then
        KeyAscii = 0
    End If

   
End Sub

Public Sub ToNumber(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next

 On Error Resume Next
    If Not (((KeyAscii >= 48 And KeyAscii <= 57) Or _
             KeyAscii = 8) Or KeyAscii = 9) Then
        KeyAscii = 0
    ElseIf Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
        KeyAscii = 0
    End If

 
End Sub

Public Sub ToFloatNo(Obj As Object, KeyAscii As Integer)
   On Error Resume Next

    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             KeyAscii = 8 Or KeyAscii = 46) Then
        KeyAscii = 0
    End If

 
End Sub

Public Sub ToNumPhone(Obj As Object, KeyAscii As Integer)
   On Error GoTo ToNumPhone_Error

    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             KeyAscii = 8 Or KeyAscii = 47 Or KeyAscii = 44 Or _
                             KeyAscii = 45 Or KeyAscii = 95) Then
        KeyAscii = 0
    End If

   On Error GoTo 0
   Exit Sub

ToNumPhone_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToNumPhone of Module Spinmod", vbInformation, head
End Sub
Public Sub Initials(Obj As Object, KeyAscii As Integer)
   On Error GoTo Initials_Error

    If (KeyAscii >= 65 And KeyAscii <= 90 Or _
        KeyAscii >= 97 And KeyAscii <= 122 Or _
        KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 32 Or KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 9) Then
        On Error Resume Next
        If (Len(Obj) = 0 And (KeyAscii >= 97 And KeyAscii <= 122)) Then
                KeyAscii = KeyAscii - 32
        ElseIf Len(Obj) <= 2 And (KeyAscii = 13) Then
                KeyAscii = 0
        ElseIf Len(Obj) >= 2 Then
            If Mid(Obj, Len(Obj), 1) = "." Or _
                Mid(Obj, Len(Obj), 1) = " " _
                And (KeyAscii >= 97 And KeyAscii <= 122) Then
                 If Not KeyAscii = 8 Then KeyAscii = KeyAscii - 32
            End If
        End If
    Else
        KeyAscii = 0
    End If

   On Error GoTo 0
   Exit Sub

Initials_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Initials of Module Spinmod", vbInformation, head
End Sub
'prevents entry of all special characters
Public Sub fchar(Obj As Object, KeyAscii As Integer)
   On Error GoTo fchar_Error

   If (KeyAscii > 32 And KeyAscii <= 47 Or _
        KeyAscii >= 58 And KeyAscii <= 64 Or _
        KeyAscii >= 91 And KeyAscii <= 96 Or _
        KeyAscii >= 123 And KeyAscii <= 126) Then
        On Error Resume Next
        KeyAscii = 0
    End If

   On Error GoTo 0
   Exit Sub

fchar_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure fchar of Module Spinmod", vbInformation, head
End Sub
Public Sub ToAlphanum(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error GoTo ToAlphanum_Error
If KeyAscii <> 9 Then
    If (KeyAscii >= 97 And KeyAscii <= 122) Then
    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
             KeyAscii = 32 Or KeyAscii >= 44 And KeyAscii <= 59) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    Beep
    End If
End If
   On Error GoTo 0
   Exit Sub

ToAlphanum_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToAlphanum of Module Spinmod", vbInformation, head
End Sub
Public Sub ToAlphanumuNIT(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error GoTo ToAlphanum_Error
If KeyAscii <> 9 Then
    If (KeyAscii >= 97 And KeyAscii <= 122) Then
    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
             KeyAscii = 32 Or KeyAscii >= 44 And KeyAscii <= 59) Then
         KeyAscii = 0
    End If
    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 And Obj <> " " Then
    KeyAscii = 0
    Beep
    End If
End If
   On Error GoTo 0
   Exit Sub

ToAlphanum_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToAlphanum of Module Spinmod", vbInformation, head
End Sub

Public Sub ToAlphanumPhone(Obj As Object, maxlen As Integer, KeyAscii As Integer)
   On Error Resume Next
If Len(Ofld) < maxlen Then
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
             KeyAscii = 32 Or KeyAscii = 45 Or _
             KeyAscii = 37 Or KeyAscii = 9 Or KeyAscii = 8 Or _
             KeyAscii = 43 Or KeyAscii = 40 Or KeyAscii = 45 Or KeyAscii = 41) Then
        KeyAscii = 0
    End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If
End Sub

Public Function Record_Exists(tname As String, Optional Message As String) As Boolean
On Error Resume Next
Set cn2 = New Connection
cn2.Open connectstring
Set Rs = New Recordset
Rs.Open "select count(*) from " & tname & "", cn2
 If Rs(0) = 0 Then
     If Trim(Message) = "" Then
        MsgBox "No Records Found ", vbInformation, head
     Else
        MsgBox Message, vbInformation, head
     End If
        Screen.MousePointer = 0
        Opt = ""
        Record_Exists = False
        Exit Function
    End If

Record_Exists = True
End Function
Public Function Padr(TStr As Variant, Tlen As Integer, Tchar As String) As String
    Dim lnlen As Integer
   On Error GoTo Padr_Error

    If Tchar = "" Then Tchar = " "
    If IsNull(TStr) Then
        TStr = ""
    End If
    TStr = Trim(TStr)
    lnlen = Len(TStr)
    Select Case lnlen
        Case Is < Tlen
            Padr = TStr & String(Tlen - lnlen, Tchar)
        Case Is >= Tlen
            Padr = Left(TStr, Tlen)
    End Select

   On Error GoTo 0
   Exit Function

Padr_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Padr of Module Spinmod", vbInformation, head
End Function

Public Function Padl(TStr As Variant, Tlen As Integer, Tchar As String) As String
On Error Resume Next
    Dim lnlen As Integer
    If Tchar = "" Then Tchar = " "
    
    If IsNull(TStr) Then
        TStr = ""
     End If
    TStr = Trim(TStr)
    lnlen = Len(TStr)
    Select Case lnlen
        Case Is < Tlen
              Padl = String(Tlen - lnlen, Tchar) & TStr
        Case Is >= Tlen
            Padl = Left(TStr, Tlen)
    End Select
End Function
Public Function Table_Exists(table_name As String) As Boolean
    On Error GoTo err1
    table_name = UCase(table_name)
    Dim TDb As New Connection
    Dim tRs As New Recordset
    TDb.CursorLocation = adUseClient
    TDb.Open connectstring
    tRs.Open "SELECT * FROM dbo.sysobjects WHERE UPPER(name) = '" & table_name & "'", TDb, adOpenStatic, adLockReadOnly
    If tRs.RecordCount > 0 Then
        tRs.Close
        TDb.Close
        Table_Exists = True
        Exit Function
    End If
    tRs.Close
    TDb.Close
    Table_Exists = False
    Exit Function
    
err1:
    MsgBox "Unable To Test Existence Of Table", vbInformation, head
    'Exit Sub
End Function
Public Function CENTRE(TStr As Variant, Tlen As Double, Tchar As String) As String
   On Error Resume Next

    If Tchar = "" Then Tchar = " "
    If IsNull(TStr) Then
        TStr = ""
    End If
    TStr = CStr(TStr)
    Dim Lstr As String
    Lstr = String(Round(Tlen - Len(TStr)) / 2, Tchar) + TStr + String(Round(Tlen - Len(TStr)) / 2, Tchar)
    CENTRE = Lstr

 
End Function
Public Function GiveMonthName(mth As Variant)
   On Error GoTo GiveMonthName_Error

    mth = Padl(mth, 2, "0")
    Select Case mth
        Case "01"
            GiveMonthName = "January"
        Case "02"
            GiveMonthName = "February"
        Case "03"
            GiveMonthName = "March"
        Case "04"
            GiveMonthName = "April"
        Case "05"
            GiveMonthName = "May"
        Case "06"
            GiveMonthName = "June"
        Case "07"
            GiveMonthName = "July"
        Case "08"
            GiveMonthName = "August"
        Case "09"
            GiveMonthName = "September"
        Case "10"
            GiveMonthName = "October"
        Case "11"
            GiveMonthName = "November"
        Case "12"
            GiveMonthName = "December"
        Case Else
            GiveMonthName = "Invalid"
    End Select

   On Error GoTo 0
   Exit Function

GiveMonthName_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GiveMonthName of Module Spinmod", vbInformation, head
End Function
Public Function INF(Inval As Variant, dLen As Integer)
    
    '--- INF Function Developed by Mr. C. Sivakumar
    '--- on behalf of M/s. Kalpatharu Software Limited
    '--- Tested and Corrected by N.Senthilchinnappa (09/04/2002)
    
   On Error GoTo INF_Error

    If IsNull(Inval) Then
        Inval = 0
    End If
    
    Dim cDecimals As String
    Dim cInteger As String
    Dim cMoney As String
    Dim nIntLen As Integer
    Dim ndecimals As Variant
    
    If Val(Inval) <> 0 Then
        
      If Inval < 0 Then
        ndecimals = Round(-Inval - Int(-Inval), dLen)
      Else
        ndecimals = Round(Inval - Int(Inval), dLen)
      End If
      
       If Int(Inval) = Inval Then
            cDecimals = "." + String(dLen, "0")
            cInteger = Format(Inval, "##")
        Else
            If Inval < 0 Then
                cDecimals = Format(-Inval - Int(-Inval), "##." + String(dLen, "0"))
                cInteger = "-" + Format(Int(-Inval), "##")
            Else
                cDecimals = Format(Inval - Int(Inval), "##." + String(dLen, "0"))
                cInteger = Format(Int(Inval), "##")
            End If
        End If
        
        If Val(cDecimals) >= 1 Then
            cInteger = Val(cInteger) + Val(cDecimals)
            cDecimals = "." + String(dLen, "0")
        End If
        
        
        
        If Val(cInteger) < 0 Then
            nIntLen = Len(CStr(-Val(cInteger)))
        Else
            nIntLen = Len(cInteger)
        End If
        
        If nIntLen < 4 Then
            cInteger = cInteger
        ElseIf nIntLen < 6 Then
            cInteger = Left(cInteger, 2 - (5 - Len(cInteger))) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 8 Then
            cInteger = Left(cInteger, 2 - (7 - Len(cInteger))) + "," + Mid(cInteger, 3 - (7 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 11 Then
            cInteger = Left(cInteger, 3 - (10 - Len(cInteger))) + "," + Mid(cInteger, 4 - (10 - Len(cInteger)), 2) + "," + Mid(cInteger, 6 - (10 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 13 Then
            cInteger = Left(cInteger, 2 - (12 - Len(cInteger))) + "," + Mid(cInteger, 3 - (12 - Len(cInteger)), 3) + "," + Mid(cInteger, 6 - (12 - Len(cInteger)), 2) + "," + Mid(cInteger, 8 - (12 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 15 Then
            cInteger = Left(cInteger, 2 - (14 - Len(cInteger))) + "," + Mid(cInteger, 3 - (14 - Len(cInteger)), 2) + "," + Mid(cInteger, 5 - (14 - Len(cInteger)), 3) + "," + Mid(cInteger, 8 - (14 - Len(cInteger)), 2) + "," + Mid(cInteger, 10 - (14 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        End If
        
        If nIntLen < 15 Then
            If Not dLen = 0 Then
                INF = cInteger + cDecimals
            Else
               ' INF = Format(cInteger, "#0.00")
                INF = cInteger
            End If
        Else
            INF = "*** Overflow ***"
        End If
    Else
            INF = " "
            'INF = "0"
    End If

   On Error GoTo 0
   Exit Function

INF_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure INF of Module Spinmod", vbInformation, head
End Function
Public Sub Open_conn()
Set DB = New Connection
DB.CursorLocation = adUseClient
DB.Provider = "MSDatashape"
DB.Open connectstring
End Sub
'Public Static Sub QueryCat(sQry As String, Optional ByRef vReturn As Variant)
'Dim sBuff As Variant
'   On Error GoTo QueryCat_Error
'
'    If IsMissing(vReturn) Then
'        If IsEmpty(sBuff) Then
'            sBuff = sQry
'        Else
'            sBuff = sBuff & vbCrLf & sQry
'        End If
'    Else
'        vReturn = ""
'        vReturn = sBuff & vbCrLf & sQry
'        sBuff = Empty
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'QueryCat_Error:
'
'    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure QueryCat of Module Spinmod", vbInformation, head
'End Sub
Public Function INFG(Inval As Variant, dLen As Integer)
    
    '--- INF Function -Used for Only print Not for calc so Modified by G
    '--- on behalf of M/s. Kalpatharu Software Limited
    '--- Tested and Corrected by G (08/12/2007)
    
   On Error GoTo INFG_Error

    If IsNull(Inval) Then
        Inval = 0
    End If
    
    Dim cDecimals As String
    Dim cInteger As String
    Dim cMoney As String
    Dim nIntLen As Integer
    Dim ndecimals As Variant
    
    If Val(Inval) <> 0 Then
        
      If Inval < 0 Then
        ndecimals = Round(-Inval - Int(-Inval), dLen)
      Else
        ndecimals = Round(Inval - Int(Inval), dLen)
      End If
      
       If Int(Inval) = Inval Then
            cDecimals = "." + String(dLen, "0")
            cInteger = Format(Inval, "##")
        Else
            If Inval < 0 Then
                cDecimals = Format(-Inval - Int(-Inval), "##." + String(dLen, "0"))
                cInteger = "-" + Format(Int(-Inval), "##")
            Else
                cDecimals = Format(Inval - Int(Inval), "##." + String(dLen, "0"))
                'cDecimals = Format(Inval - Int(Inval), ".##" + String(dLen, "0"))
                cInteger = Format(Int(Inval), "##")
            End If
        End If
        If Val(cDecimals) >= 1 Then
            cInteger = Val(cInteger) + Val(cDecimals)
            cDecimals = "." + String(dLen, "0")
        End If
        If Val(cInteger) < 0 Then
            nIntLen = Len(CStr(-Val(cInteger)))
        Else
            nIntLen = Len(cInteger)
        End If
        If nIntLen < 4 Then
            cInteger = cInteger
        ElseIf nIntLen < 6 Then
            cInteger = Left(cInteger, 2 - (5 - Len(cInteger))) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 8 Then
            cInteger = Left(cInteger, 2 - (7 - Len(cInteger))) + "," + Mid(cInteger, 3 - (7 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 11 Then
            cInteger = Left(cInteger, 3 - (10 - Len(cInteger))) + "," + Mid(cInteger, 4 - (10 - Len(cInteger)), 2) + "," + Mid(cInteger, 6 - (10 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 13 Then
            cInteger = Left(cInteger, 2 - (12 - Len(cInteger))) + "," + Mid(cInteger, 3 - (12 - Len(cInteger)), 3) + "," + Mid(cInteger, 6 - (12 - Len(cInteger)), 2) + "," + Mid(cInteger, 8 - (12 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        ElseIf nIntLen < 15 Then
            cInteger = Left(cInteger, 2 - (14 - Len(cInteger))) + "," + Mid(cInteger, 3 - (14 - Len(cInteger)), 2) + "," + Mid(cInteger, 5 - (14 - Len(cInteger)), 3) + "," + Mid(cInteger, 8 - (14 - Len(cInteger)), 2) + "," + Mid(cInteger, 10 - (14 - Len(cInteger)), 2) + "," + Right(cInteger, 3)
        End If
        
        If nIntLen < 15 Then
            If Not dLen = 0 Then
                INFG = cInteger + cDecimals
            Else
               ' INF = Format(cInteger, "#0.00")
                INFG = cInteger
            End If
        Else
            INFG = "*** Overflow ***"
        End If
    Else
            INFG = "0"
    End If

   On Error GoTo 0
   Exit Function

INFG_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure INFG of Module Spinmod", vbInformation, head
End Function

Public Sub Tolen(Obj As Object, maxlen As Integer, KeyAscii As Integer)
    If Len(Obj) = maxlen And Not (KeyAscii = 8 Or KeyAscii = 9) Then KeyAscii = 0
End Sub

'Public Sub ToAlphanumNoSp(obj As Object, maxlen As Integer, KeyAscii As Integer)
''On Error Resume Next
'    If (KeyAscii >= 97 And KeyAscii <= 122) Then
'    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
'         KeyAscii = 32 Or KeyAscii >= 48 And KeyAscii <= 57) Then
'         KeyAscii = 0
'    End If
'    If Len(obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
'       KeyAscii = 0
'    End If
'End Sub

Public Sub RateDecimal()
On Error GoTo RateDecimal_Error
Dim I As Integer

Set DB = New Connection
DB.Open connectstring
Dim RsRateDec As Recordset
    Set RsRateDec = New Recordset
     RsRateDec.Open "select isnull(RateDeciPos,0)RateDeciPos from ig_param ", DB, adOpenStatic
     If RsRateDec.RecordCount > 0 Then
        RateDec = RsRateDec!RateDeciPos
     End If
    If RateDec > 0 Then
        DesStr = "########0."
        For I = 1 To RateDec
            DesStr = DesStr & 0
        Next
    End If


Exit Sub
RateDecimal_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure RateDecimal of Module modGeneral", vbInformation, head

End Sub

Public Sub getAgenttype()
    Dim DB As New Connection
    DB.Open connectstring
    
    Set Rs = New Recordset
    Rs.Open "select PTYPE_SALESAGENT from masterlen", DB
    If IsNull(Rs(0)) = False Then
        agenttype = Rs(0)
    End If
    l = 1
    p = 1
    Do While InStr(Mid(agenttype, l, 20), Chr(44)) <> 0
        l = l + InStr(Mid(agenttype, l, 20), Chr(44))
        p = p + 1
    Loop
    
    If InStr(agenttype, Chr(44)) Then
        ST1() = Split(agenttype, Chr(44))
    Else
        st = agenttype
        Agentstr = Agentstr + " or slcode like '" & st & "%'"
    End If
    
    I = 0
    Do While I <> p And p <> 1
        Agentstr = Agentstr + " or slcode like '" & ST1(I) & "%'"
        I = I + 1
    Loop
        
End Sub

Public Sub getBrokertype()
    Dim DB As New Connection
    DB.Open connectstring
    
    Set Rs = New Recordset
    Rs.Open "select PTYPE_SALESBROKER from masterlen", DB
    If IsNull(Rs(0)) = False Then
        brokertype = Rs(0)
    End If
    l = 1
    p = 1
    Do While InStr(Mid(brokertype, l, 20), Chr(44)) <> 0
        l = l + InStr(Mid(brokertype, l, 20), Chr(44))
        p = p + 1
    Loop
    
    If InStr(brokertype, Chr(44)) Then
        ST1() = Split(brokertype, Chr(44))
    Else
        st = brokertype
        brokerstr = brokerstr + " or slcode like '" & st & "%'"
    End If
    
    I = 0
    Do While I <> p And p <> 1
        brokerstr = brokerstr + " or slcode like '" & ST1(I) & "%'"
        I = I + 1
    Loop
        
End Sub


Public Sub getCusttype()
    Dim DB As New Connection
    DB.Open connectstring
    
    Set Rs = New Recordset
    Rs.Open "select PTYPE_Scrap from masterlen", DB
    If IsNull(Rs(0)) = False Then
        CustType = Rs(0)
    End If
    l = 1
    p = 1
    Do While InStr(Mid(CustType, l, 20), Chr(44)) <> 0
        l = l + InStr(Mid(CustType, l, 20), Chr(44))
        p = p + 1
    Loop
    
    If InStr(CustType, Chr(44)) Then
        ST1() = Split(CustType, Chr(44))
    Else
        st = CustType
        custstr = custstr + " or slcode like '" & st & "%' and isnull(IsActive,'N')='Y' "
    End If
    
    I = 0
    Do While I <> p And p <> 1
        custstr = custstr + " or slcode like '" & ST1(I) & "%' and isnull(IsActive,'N')='Y'"
        I = I + 1
    Loop
        
End Sub
Public Sub tonumary(Obj As Object, maxlen As Integer, KeyAscii As Integer, Index As Integer)
On Error GoTo tonumary_Error

 If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
    'to allow numbers,decimal pt and backspace
    Else
        KeyAscii = 0
        
    End If
    If Not (InStr(Obj(Index).Text, ".") = 0) And KeyAscii = 46 Then
    'to check for 2nd occurence of decimal pt
    KeyAscii = 0
    End If
    If Not (InStr(Obj(Index).Text, ".") = 0) And Len(Obj(Index)) - InStr(Obj(Index), ".") = 2 And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
    End If
    If Len(Obj(Index)) = maxlen And KeyAscii <> 46 And (InStr(Obj(Index), ".") = 0) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
    End If
Exit Sub
tonumary_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure tonumary of Module Spinmod", vbInformation, head
End Sub

'Public Sub ToAlphanumNoSp(Obj As Object, maxlen As Integer, KeyAscii As Integer)
''On Error Resume Next
'    If (KeyAscii >= 97 And KeyAscii <= 122) Then
'    ElseIf Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
'         KeyAscii = 32 Or KeyAscii >= 48 And KeyAscii <= 57) Then
'         KeyAscii = 0
'    End If
'    If Len(Obj) = maxlen And KeyAscii <> 8 And KeyAscii <> 9 Then
'       KeyAscii = 0
'    End If
'End Sub

Public Sub ToAlpha_NoSp(fld As Object, maxlen As Integer, KeyAscii As Integer)
If Len(fld) < maxlen Then
    If Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
           (KeyAscii >= 97 And KeyAscii <= 122) Or _
            KeyAscii = 32 Or KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then
            KeyAscii = 0
    End If
Else
    KeyAscii = 8
End If
End Sub

Public Sub OnlyQueryMode(tol As Object)
On Error Resume Next
    tol(0).Enabled = False  'ADD
    tol(1).Enabled = False  'MOD
    tol(2).Enabled = False  'DEL
    tol(9).Enabled = False   'SAVE
    tol(10).Enabled = False  'CANCEL
End Sub
Public Sub Find(tol As Object)
    On Error Resume Next
    tol(0).Enabled = False 'add
    tol(1).Enabled = False 'mod
    tol(2).Enabled = False 'del
    tol(3).Enabled = False  'LIST
    tol(4).Enabled = False  'Find
    tol(5).Enabled = False  'FIRST
    tol(6).Enabled = False  'NEXT
    tol(7).Enabled = False  'PREVIOUS
    tol(8).Enabled = False  'LAST
    tol(9).Enabled = False  'SAVE
    tol(10).Enabled = True 'CANCEL
    tol(11).Enabled = True 'EXIT
    tol(12).Enabled = True 'PRINT
End Sub
Public Sub ToNumNew(Obj As Object, maxlen As Integer, KeyAscii As Integer, Optional ary As Integer)
On Error GoTo ToNumNew_Error

On Error Resume Next
    If KeyAscii = 46 Or KeyAscii = 9 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 13 Then
    Else
        KeyAscii = 0
    End If
    
    If KeyAscii = 65 Then
      KeyAscii = 0
    End If
    
    If Not (InStr(Obj.Text, ".") = 0) And KeyAscii = 46 Then
    KeyAscii = 0
    End If
    If Not (InStr(Obj, ".") = 0) And Len(Obj) - InStr(Obj, ".") = ary And Not (KeyAscii = 8) And Not (KeyAscii = 9) Then
         KeyAscii = 0
         Beep
    End If
    If Len(Obj) = maxlen And KeyAscii <> 46 And (InStr(Obj, ".") = 0) And Not (KeyAscii = 13) And KeyAscii <> 8 And KeyAscii <> 9 Then
    KeyAscii = 0
   End If


Exit Sub
ToNumNew_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToNumNew of Module Spinmod", vbInformation, head
End Sub

Public Sub ToChrNum(Obj As Object, maxlen As Integer, KeyAscii As Integer)
'On Error Resume Next
If Len(Ofld) < maxlen Then
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or _
            KeyAscii = 8 Or _
            KeyAscii = 32 Or KeyAscii = 43 Or KeyAscii = 40 Or KeyAscii = 41 Or KeyAscii = 45 Or KeyAscii = 95 Or _
            KeyAscii = 9) Then
        KeyAscii = 0
    End If
 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If
End Sub
Public Sub ToEmailId(Ofld As Object, maxlen As Integer, KeyAscii As Integer)
On Error GoTo ToAlphaNumber_Error

  If Len(Ofld) < maxlen Then
        If Not (KeyAscii = 8 Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
               (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 45 Or KeyAscii = 95 Or _
                KeyAscii = 32 Or KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 64 Or KeyAscii = 13 _
                 Or (KeyAscii >= 49 And KeyAscii <= 58)) Then
                KeyAscii = 0
        End If
        
        If Len(Ofld) = 0 And (KeyAscii = 64 Or KeyAscii = 46) Then
            KeyAscii = 0
        End If
        
        If Len(Ofld) > 0 And KeyAscii = 46 And (InStr(Ofld.Text, "@") = 0) And InStr(Ofld.Text, ".") > 0 Then
            KeyAscii = 0
        End If
        
        If (InStr(Ofld.Text, "@") > 0 And KeyAscii = 64) Then
            KeyAscii = 0
        End If
                
        If InStr(Ofld.Text, "@") > 0 And KeyAscii = 46 Then
            If (InStr(Ofld.Text, "@") - Len(Ofld)) = 0 Then
                KeyAscii = 0
            End If
        End If
                

 Else
    If Not (KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 13) Then KeyAscii = 0
 End If


Exit Sub
ToAlphaNumber_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ToAlphaNumber of Module Spinmod", vbInformation, head
End Sub



Public Function INVOICEHeader(pg1 As Integer, co As Integer, Optional U As String, Optional V As String, Optional a As Integer)
    Dim sp As Recordset
    Set sp = New Recordset
    If backend = "Oracle" Then
    sp.Open "select divname,add1,add2,isnull(add3,' ') as add3,city,isnull(rc_no,' ') as rc_no ,pincode,phone1,fax,isnull(tinno,'') as tngst,isnull(vaTDT ,'') as tngstdt,isnull(CGST,'') as cgst,isnull(CGSTDT,'') as cgstdt,isnull(ce_code,'') as ce_code,range,range_addr1,range_addr2,range_addr3,division,isnull(division_addr1,0) as division_addr1,isnull(division_addr2,0) as division_addr2,isnull(division_addr3,0) as division_addr3,lower(EMAIL) as email from pp_divmas where divcode='" & Divcode & "'", connectstring, adOpenStatic, adLockReadOnly
    Else
    sp.Open "select divname,add1,add2,isnull(add3,0) as add3,city,isnull(rc_no,' ') as rc_no ,pincode,phone1,fax,isnull(tinno,0) as tngst,isnull(vatdt,0) as tngstdt,isnull(cgst,0) as cgst,isnull(cgstdt,0) as cgstdt,isnull(ce_code,'') as ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,0) as division_addr1,isNull(division_addr2,0) as division_addr2,isnull(division_addr3,0) as division_addr3,EMAIL from pp_divmas where divcode='" & Divcode & "'", connectstring, adOpenStatic, adLockReadOnly
    End If
    a1 = sp("tngst")
    B = Format(sp("tngstdt"), "dd/mm/yyyy")
    C1 = sp("cgst")
    d = sp("cgstdt")
    If IsNull(sp("ce_code")) = True Then
    E = 0
    Else
    E = sp("ce_code")
    End If
    
    Dim i1, i2 As Integer
    Dim s(2) As String
    i2 = 0
    For i1 = 1 To 3
        If Not (IsNull(sp(i1)) = True Or Trim(sp(i1)) = "") Then
                s(i2) = sp(i1)
                i2 = i2 + 1
        End If
    Next
    
    Print #a, Space(1) + Chr(14) & CENTRE(divname, 80, " ") & Chr(18)
    Print #a, Space(5) & CENTRE(s(0) & "," & sp("city") & "-" & sp("pincode") & "." & Space(1) & "PH:" & sp("phone1"), 80, " ")
    Print #a, Space(5) & CENTRE("Fax No. " & sp("fax") & Space(1) & "EMAIL :" & sp("email"), 80, " ")
    Print #a,
    Print #a, Space(5) & "TIN NO. " & a1 & Space(36) & "CST.RC.No." & sp("cgst") & " Dt." & Space(1) & Format(sp("CGSTDT"), "dd.mm.yy")
    Print #a, Space(5) & String(84, "-")
End Function
Public Sub VaildAdd(Opt As String, Optional table As String, Optional field As String)
    Dim DB As New Connection
    DB.Open connectstring
    
    Addallow = True
    
    Set Rs = New Recordset
    Rs.Open " SELECT start_date FROM IG_TRANYEAR a WHERE year_code=(SELECT max(year_code) FROM IG_TRANYEAR b WHERE a.DIVCODE=b.divcode) AND DIVCODE='" & Divcode & "'", DB
    If Not Rs.EOF Then
            If Format(Rs("start_date"), "yyyy-mm-dd") > Format(pdate, "yyyy-mm-dd") Then
            If Opt = "add" Then
                MsgBox "You are Adding this transaction  before the date " & Rs("start_date") & " is not allowed", vbInformation, head
            ElseIf Opt = "mod" Then
                MsgBox "You are Modifying this transaction  before the date " & Rs("start_date") & " is not allowed", vbInformation, head
            ElseIf Opt = "del" Then
                MsgBox "You are Deleting this transaction  before the date " & Rs("start_date") & " is not allowed", vbInformation, head
            End If
                Addallow = False
            ElseIf Opt = "add" Then
                Set Rs = New Recordset
                Rs.Open "select max(" & field & ") as date from " & table & " where divcode='" & Divcode & "'", DB
                If Not Rs.EOF Then
                    If Format(Rs("Date"), "yyyy-mm-dd") > Format(pdate, "yyyy-mm-dd") Then
                        MsgBox "You are adding this transaction  before the date " & Rs("date") & " is not allowed", vbInformation, head
                        Addallow = False
                    End If
                End If
            End If
            Exit Sub
    End If
End Sub
Public Function GetServerDate() As String
    Dim RsDt As New ADODB.Recordset
    Dim CNNN As ADODB.Connection
    Set RsDt = New Recordset
    Set CNNN = New ADODB.Connection
    
    CNNN.Open connectstring
    RsDt.Open "Select Getdate() As CurrDateTime", CNNN
    GetServerDate = Format(RsDt("CurrDateTime"), "yyyy-MM-dd HH:MM:SS")
    CNNN.Close
End Function
Public Function FALink() As Boolean
Dim adors As ADODB.Recordset
On Error GoTo FALink_Error

Set adors = New ADODB.Recordset
adors.ActiveConnection = adocon
adors.CursorLocation = adUseClient
Set DB = New Connection
DB.Open connectstring
adors.Open "select FA_LINK from ig_param where divcode='" & Divcode & "' ", DB
If adors.EOF = True Then
   FALink = False
Else
   If adors.Fields("fa_link").value = "Y" Then
      FALink = True
   Else
      FALink = False
   End If
End If


Exit Function
FALink_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure FALink of Module Spinmod", vbInformation, head
End Function
Public Sub GetPartyType(Ptype As String, fname As String)
Set DB = New Connection
DB.Open connectstring
    Dim k, p, ag As Integer
    k = 1
    p = 1
    Dim CType, st, PartyType As String
    Dim ST1() As String
    Dim RSK As Recordset
    Set RSK = New Recordset
    If UCase(Ptype) = "AGENT" Then
       PartyType = "PTYPE_SALESAGENT"
    ElseIf UCase(Ptype) = "CUSTOMER" Then
        If UCase(CustId) = "KUMARAGIRI" Then
            If UCase(DivAbbr) = "KSPL" Then
                PartyType = "PTYPE_LOCALSALES"
            Else
                PartyType = "PTYPE_FABRICSALES"
            End If
        Else
            PartyType = "PTYPE_LOCALSALES"
        End If
        
    ElseIf UCase(Ptype) = "BROKER" Then
        PartyType = "PTYPE_SALESBROKER"
    ElseIf UCase(Ptype) = "SCRAP" Then
        PartyType = "PTYPE_SCRAP"
    End If
    
        RSK.Open "SELECT " & PartyType & "   FROM MASTERLEN ", DB, adOpenStatic, adLockBatchOptimistic
 
    If UCase(Ptype) = "AGENT" Then
       CType = RSK("PTYPE_SALESAGENT")
    ElseIf UCase(Ptype) = "CUSTOMER" Then
         If UCase(CustId) = "KUMARAGIRI" Then
            If UCase(DivAbbr) = "KSPL" Then
                CType = RSK("PTYPE_LOCALSALES")
            Else
                CType = RSK("PTYPE_FABRICSALES")
            End If
        Else
            CType = RSK("PTYPE_LOCALSALES")
        End If
        
        
    ElseIf UCase(Ptype) = "BROKER" Then
        CType = RSK("PTYPE_SALESBROKER")
    ElseIf UCase(Ptype) = "SCRAP" Then
        CType = RSK("PTYPE_SCRAP")
    End If

    PartyTypeStr = ""
    Do While InStr(Mid(CType, k, 20), ",") <> 0
    k = k + InStr(Mid(CType, k, 20), ",")
    p = p + 1
    Loop
    If InStr(CType, ",") Then
         ST1() = Split(CType, Chr(44))
    Else
        st = CType
        PartyTypeStr = "Like '" & st & "%' "
    End If
    ag = 1
    If p > 1 Then
        PartyTypeStr = "Like '" & ST1(0) & "%' "
    End If
    Do While ag <> p
        PartyTypeStr = PartyTypeStr & " or " & fname & " like '" & ST1(ag) & "%'"
        ag = ag + 1
    Loop
End Sub

Public Sub Global_SetFocusColor(txt As TextBox, gotFocus As Boolean)
    If gotFocus = True Then
        txt.BackColor = &HFFCCCC    ' light blue
    Else
        txt.BackColor = vbWhite     ' Default White
    End If
End Sub




