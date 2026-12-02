VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form invoicedetails 
   BackColor       =   &H00C0E0FF&
   Caption         =   "Invoice"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9480
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0E0FF&
      Height          =   6285
      Left            =   1005
      TabIndex        =   1
      Top             =   705
      Width           =   10410
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Customer Details"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   105
         TabIndex        =   14
         Top             =   2250
         Width           =   10200
         Begin MSDataGridLib.DataGrid DataGrid1 
            Height          =   1695
            Left            =   105
            TabIndex        =   15
            Top             =   270
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   2990
            _Version        =   393216
            BackColor       =   16777152
            HeadLines       =   1
            RowHeight       =   16
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   ""
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   ""
               Caption         =   ""
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   ""
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   0
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Product Details"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1755
         Left            =   120
         TabIndex        =   12
         Top             =   4395
         Width           =   10185
         Begin MSDataGridLib.DataGrid DataGrid2 
            Height          =   1395
            Left            =   135
            TabIndex        =   13
            Top             =   240
            Width           =   9945
            _ExtentX        =   17542
            _ExtentY        =   2461
            _Version        =   393216
            BackColor       =   16777152
            HeadLines       =   1
            RowHeight       =   16
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   ""
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   ""
               Caption         =   ""
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   ""
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1033
                  SubFormatType   =   0
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0E0FF&
         Height          =   1650
         Left            =   135
         TabIndex        =   4
         Top             =   105
         Width           =   10185
         Begin MSDataListLib.DataCombo DataCombo5 
            Height          =   315
            Left            =   1455
            TabIndex        =   5
            Top             =   1155
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   16777152
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo4 
            Height          =   315
            Left            =   5145
            TabIndex        =   6
            Top             =   713
            Width           =   5010
            _ExtentX        =   8837
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   16777152
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo3 
            Height          =   315
            Left            =   5145
            TabIndex        =   7
            Top             =   210
            Width           =   5010
            _ExtentX        =   8837
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   16777152
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo2 
            Height          =   315
            Left            =   1455
            TabIndex        =   8
            Top             =   713
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   16777152
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Height          =   315
            Left            =   1455
            TabIndex        =   9
            Top             =   210
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   16777152
            Text            =   " "
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            Caption         =   "Inv.Type"
            DataField       =   " "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   4
            Left            =   450
            TabIndex        =   18
            Top             =   1155
            Width           =   885
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            Caption         =   "From Inv"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   420
            TabIndex        =   17
            Top             =   240
            Width           =   915
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            Caption         =   "To Inv"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   3
            Left            =   675
            TabIndex        =   16
            Top             =   705
            Width           =   660
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            Caption         =   "To Customer"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   3735
            TabIndex        =   11
            Top             =   743
            Width           =   1305
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            Caption         =   "From Customer"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   3480
            TabIndex        =   10
            Top             =   240
            Width           =   1560
         End
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0C0FF&
         Caption         =   "Ok"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4125
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1830
         Width           =   990
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0C0FF&
         Caption         =   "Exit"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   5730
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1830
         Width           =   990
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Invoice - Details"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   345
      Left            =   435
      TabIndex        =   0
      Top             =   225
      Width           =   2100
   End
End
Attribute VB_Name = "invoicedetails"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim DB As Connection
Dim Rs As Recordset
Dim rsi As Recordset
Dim rsp As Recordset
Dim RSS As Recordset
Dim rs1 As Recordset
Dim a As Integer
Dim c As Integer

Private Sub Command1_Click()
On Error GoTo Command1_Click_Error

Unload Me

Exit Sub
Command1_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command1_Click of Form invoicedetails", vbInformation, head
End Sub
Private Sub Command2_Click()
    On Error GoTo Command2_Click_Error

    cust1 = Mid$(DataCombo3, 1, 7)
    cust2 = Mid$(DataCombo4, 1, 7)
     If DataCombo1.Text > DataCombo2.Text Then
        MsgBox "From Invoice Number must be less than or equal to To Invoice Number ", , head
        Exit Sub
     ElseIf cust1 > cust2 Then
        MsgBox "From Customer Code must be less than or equal to To Customer Code", , head
         Exit Sub
     End If
     
     Set Rs = New Recordset
     Rs.Open "select distinct a.invono ""Invoice No"" ,a.inv_type ""Type"",b.slname ""Customer Name"",sum(c.QTY) ""    QTY"" from ig_winvhd a,fa_slmas b,ig_winvdt c where a.party_code=b.slcode and a.invono=c.invono and a.inv_type=c.inv_type and a.invono between '" & Trim(DataCombo1.Text) & "' and '" & Trim(DataCombo2.Text) & "' and a.party_code between '" & cust1 & "' and '" & cust2 & "' and a.inv_type='" & Trim(DataCombo5.Text) & "' and a.divcode=c.divcode GROUP BY a.INVONO,a.INV_TYPE,b.slname order by a.invono", DB, adOpenStatic, adLockReadOnly
    If Rs.RecordCount <= 0 Then
        MsgBox "No Records Found For this Invoice Type", vbInformation, head
        Set DataGrid1.DataSource = Nothing
        Set DataGrid2.DataSource = Nothing
        Exit Sub
    End If
    Set DataGrid1.DataSource = Rs
    With DataGrid1
        .Columns(0).Width = 1200
        .Columns(1).Width = 750
        .Columns(2).Width = 3000
        .Columns(3).Width = 1200
        '.Columns(4).Width = 1200
        .Columns(3).NumberFormat = "######0.000"
        '.Columns(4).NumberFormat = "######0.000"
        .Columns(3).Alignment = dbgRight
        '.Columns(4).Alignment = dbgRight
    End With

Exit Sub
Command2_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Command2_Click of Form invoicedetails", vbInformation, head
    'Resume
End Sub

Private Sub DataGrid1_Click()
'On Error GoTo DataGrid1_Click_Error
'
' Set rs1 = New Recordset
' rs1.Open "select a.PRODUCT_CODE ""Code"",b.DESCRIPTION ""Product Name"",a.packs ""Packs"",a.Rate_Ex ""Rate Ex"",a.Rate_Nett ""Rate Nett"",a.Tax_Amt "" Tax Amount"",a.Bed_Amt ""BED Amount"",a.Aed_Amt ""AED Amount"" ,a.Lsc_Amt ""LSC Amount"",a.Cess_Amt ""Cess Amount"",a.TCs_Amt ""TCS Amount"",a.ECONTCS_Amt ""EC ON TCS Amount"",a.HSONTCS_Amt ""HS ON TCS Amount"",c.TOTAL_AMT ""Total Amount"" from ig_rinvdt a,ig_rproduct b,ig_rinvhd c where a.inv_no=c.inv_no and a.inv_type=c.inv_type and a.product_code=b.product_code and a.inv_no='" & Rs("Invoice No") & "' and a.inv_type='" & Rs("Type") & "' and a.divcode='" & divcode & "' and a.divcode = b.divcode and a.divcode = c.divcode order by a.product_code", DB, adOpenStatic, adLockBatchOptimistic
' Set DataGrid2.DataSource = rs1
''' Set rs4 = New Recordset
''' rs4.Open "select distinct d.product_code,d.bo_no,d.bo_type from ig_bodt d,ig_bohd h where h.bo_no=d.bo_no and h.bo_type=d.bo_type and h.divcode=d.divcode and h.inv_no = '" & Rs("Invoice No") & " ' and h.inv_type='" & Rs("Type") & "' and h.divcode='" & divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
''' PackNo = ""
''' Do While Not rs4.EOF
'''    Set rs5 = New Recordset
'''    rs5.Open "select distinct b.product_code,(a.SHORT_CODE) as product,d.spack_no as spack,d.epack_no as epack,(d.epack_no-d.spack_no)+1 as Packs,b.nett_kgs, t.description,b.inv_no,c.slname,b.value,H.DELIVEYAT,d.lot_code,h.cust_code,h.bo_no,d.packchrg_wt,b.invSNo,d.bo_type,d.packno_code,d.pack_type from ig_bodt D,ig_bohd H,ig_packtype t,ig_product a,ig_invdt b,fa_slmas c, ig_packnotype p where h.inv_no='" & Rs("Invoice No") & "' and b.inv_type=d.bo_type and  d.bo_type = h.bo_type And d.bo_no = h.bo_no And d.pack_type = T.pack_type  and h.inv_type='" & Rs("Type") & "' and d.packno_code=p.packno_code and d.divcode=p.divcode and d.divcode = '" & divcode & "' and a.product_code=d.product_code and a.divcode=d.divcode and b.inv_no=h.inv_no and b.divcode=h.divcode and c.slcode = h.cust_code And B.product_code = d.product_code and b.product_code='" & rs1("Code") & "' and d.sl_no=b.invSNo order by b.invSNo", DB, adOpenStatic, adLockBatchOptimistic
'''    Do While Not rs5.EOF
'''       Set rs6 = New Recordset
'''       rs6.Open " select  distinct pack_no from ig_packnos a,ig_bodt b where  PACK_NO BETWEEN '" & rs5("spack") & "' AND '" & rs5("epack") & "' and invoiced='Y' and a.packno_code='" & rs5("packno_code") & "' and a.pack_type='" & rs5("pack_type") & "' and a.lot_code='" & rs5("lot_code") & "' and a.PRODUCT_CODE ='" & rs5("product_code") & "' AND a.product_code=b.product_code and a.packno_code=b.packno_code " & _
'''                    " and a.pack_type=b.pack_type and b.divcode='" & divcode & "' and a.lot_code=b.lot_code and a.divcode=b.divcode " & _
'''                   " and a.pack_no>=spack_no and a.pack_no<=epack_no and a.bo_no*=b.bo_no and b.bo_no ='" & rs4("bo_no") & "' and  bo_type='" & rs4("bo_type") & "' " & _
'''                   " and a.pack_no not in ( select pack_no from ig_packnos a,ig_bodt b where a.product_code=b.product_code and a.packno_code=b.packno_code " & _
'''                   " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode " & _
'''                   " and a.pack_no>=spack_no and a.pack_no<=epack_no and a.bo_no*=b.bo_no and  b.bo_no<>'" & rs4("bo_no") & "' and  bo_type<>'" & rs4("bo_type") & "' and a.divcode='" & divcode & "'and a.packno_code='" & rs5("packno_code") & "' and a.pack_type='" & rs5("pack_type") & "' and a.lot_code='" & rs5("lot_code") & "' and a.PRODUCT_CODE ='" & rs5("product_code") & "' )", DB, adOpenStatic, adLockBatchOptimistic
'''
'''       Do While Not rs6.EOF
'''           If PackNo = "" Then
'''               PackNo = rs6("pack_no")
'''           Else
'''               PackNo = PackNo & "," & rs6("pack_no")
'''           End If
'''           rs6.MoveNext
'''       Loop
'''       rs5.MoveNext
'''    Loop
'''    rs4.MoveNext
'''Loop
' With DataGrid2
'   .Columns(0).Width = 1000
'   .Columns(1).Width = 3000
'   .Columns(2).Width = 800
'   .Columns(3).Width = 1000
'   .Columns(4).Width = 1200
'   .Columns(5).Width = 1500
'   .Columns(6).Width = 1500
'   .Columns(7).Width = 1500
'   .Columns(8).Width = 1500
'   .Columns(9).Width = 1500
'   .Columns(10).Width = 1500
'   .Columns(11).Width = 1500
'   .Columns(12).Width = 1500
'   .Columns(13).Width = 1500
'   .Columns(2).Alignment = dbgRight
'   .Columns(3).Alignment = dbgRight
'   .Columns(4).Alignment = dbgRight
'   .Columns(5).Alignment = dbgRight
'   .Columns(6).Alignment = dbgRight
'   .Columns(7).Alignment = dbgRight
'   .Columns(8).Alignment = dbgRight
'   .Columns(9).Alignment = dbgRight
'   .Columns(10).Alignment = dbgRight
'   .Columns(11).Alignment = dbgRight
'   .Columns(12).Alignment = dbgRight
'   .Columns(13).Alignment = dbgRight
'   .Columns(3).NumberFormat = "######0.00"
'   .Columns(4).NumberFormat = "######0.00"
'   .Columns(5).NumberFormat = "######0.00"
'   .Columns(6).NumberFormat = "######0.00"
'   .Columns(7).NumberFormat = "######0.00"
'   .Columns(8).NumberFormat = "######0.00"
'   .Columns(9).NumberFormat = "######0.00"
'   .Columns(10).NumberFormat = "######0.00"
'   .Columns(11).NumberFormat = "######0.00"
'   .Columns(12).NumberFormat = "######0.00"
'   .Columns(13).NumberFormat = "######0.00"
' End With
'
'Exit Sub
'DataGrid1_Click_Error:
'    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataGrid1_Click of Form invoicedetails", vbInformation, head
 End Sub

Private Sub DataGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo DataGrid1_KeyDown_Error

Call DataGrid1_Click

Exit Sub
DataGrid1_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataGrid1_KeyDown of Form invoicedetails", vbInformation, head
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo DataGrid1_KeyUp_Error

Call DataGrid1_Click

Exit Sub
DataGrid1_KeyUp_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataGrid1_KeyUp of Form invoicedetails", vbInformation, head
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo DataGrid1_RowColChange_Error

 Set rs1 = New Recordset
 rs1.Open "select a.PROD_CODE ""Code"",b.scrdesc ""Description"",a.qty ""Qty"",a.Rate ""Rate"",round(c.Tax,0) "" Tax Amount"",round(a.cess_amt,0) ""Cess Amount"",round(a.Bed_Amt,0) ""BED Amount"",round(a.it_Amt,0) ""IT Amount"",round(a.itsc_Amt,0)" & _
          """ITSC Amount"",round(a.TCs_Amt,0) ""TCS Amount"",round(a.edu_cessamt,0)""ED Cess Amount"",round(a.hs_cessamt,0)""HS Cess Amount"",round(a.sc_amt,0) ""SC Amount"",round(a.educess_tcsamt,0) ""EC ON TCS Amount"",round(a.HScess_tcsAmt,0) ""HS ON TCS Amount"", " & _
            "round(a.Others,0) ""Others"",round(a.totalamt,0) ""Total Amount""  from ig_winvdt a,ig_scraptype b,ig_winvhd c where a.invono=c.invono and a.inv_type=c.inv_type and a.PROD_CODE=b.scrtyp AND a.DIVCODE=b.divcode and a.invono='" & Rs("Invoice No") & "' and a.inv_type='" & Rs("Type") & "' and a.divcode='" & divcode & "' and a.divcode = c.divcode order by a.prod_code", DB, adOpenStatic, adLockBatchOptimistic
 Set DataGrid2.DataSource = rs1
 
 With DataGrid2
   .Columns(0).Width = 1000
   .Columns(1).Width = 3000
   .Columns(2).Width = 800
   .Columns(3).Width = 1000
   .Columns(4).Width = 1200
   .Columns(5).Width = 1500
   .Columns(6).Width = 1500
   .Columns(7).Width = 1500
   .Columns(8).Width = 1500
   .Columns(9).Width = 1500
   .Columns(10).Width = 1500
   .Columns(11).Width = 1500
   .Columns(12).Width = 1500
   .Columns(13).Width = 1500
   .Columns(14).Width = 1500
   .Columns(15).Width = 1500
   .Columns(16).Width = 1500
   .Columns(2).Alignment = dbgRight
   .Columns(3).Alignment = dbgRight
   .Columns(4).Alignment = dbgRight
   .Columns(5).Alignment = dbgRight
   .Columns(6).Alignment = dbgRight
   .Columns(7).Alignment = dbgRight
   .Columns(8).Alignment = dbgRight
   .Columns(9).Alignment = dbgRight
   .Columns(10).Alignment = dbgRight
   .Columns(11).Alignment = dbgRight
   .Columns(12).Alignment = dbgRight
   .Columns(13).Alignment = dbgRight
   .Columns(14).Alignment = dbgRight
   .Columns(15).Alignment = dbgRight
   .Columns(16).Alignment = dbgRight
   .Columns(3).NumberFormat = "######0.00"
   .Columns(4).NumberFormat = "######0.00"
   .Columns(5).NumberFormat = "######0.00"
   .Columns(6).NumberFormat = "######0.00"
   .Columns(7).NumberFormat = "######0.00"
   .Columns(8).NumberFormat = "######0.00"
   .Columns(9).NumberFormat = "######0.00"
   .Columns(10).NumberFormat = "######0.00"
   .Columns(11).NumberFormat = "######0.00"
   .Columns(12).NumberFormat = "######0.00"
   .Columns(13).NumberFormat = "######0.00"
   .Columns(14).NumberFormat = "######0.00"
   .Columns(15).NumberFormat = "######0.00"
   .Columns(16).NumberFormat = "######0.00"
 End With

Exit Sub
DataGrid1_RowColChange_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataGrid1_RowColChange of Form invoicedetails", vbInformation, head
    'Resume
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Error
    Set DB = New Connection
    DB.Provider = "MSDATASHAPE"
    DB.CursorLocation = adUseClient
    DB.Open connectstring
    Call QUERY_MODE
    Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form invoicedetails", vbInformation, head
End Sub

Public Sub QUERY_MODE()
    On Error GoTo query_mode_Error

    Set rsp = New Recordset
     rsp.Open "select invono from ig_winvhd a,fa_slmas b  WHERE A.party_CODE =B.SLCODE AND  DIVCODE='" & divcode & "'  ORDER BY INVDT,INVONO,INV_TYPE DESC", DB, adOpenStatic, adLockReadOnly
     If Not rsp.RecordCount = 0 Then
        rsp.MoveFirst
        Set DataCombo1.RowSource = rsp
        DataCombo1.ListField = "invono"
        DataCombo1.Text = rsp(0)
        rsp.MoveLast
        Set DataCombo2.RowSource = rsp
        DataCombo2.ListField = "invono"
        DataCombo2.Text = rsp(0)
        
    Else
        MsgBox "Invoice Not Found", vbInformation, head
        Exit Sub
    End If
    
    Set RSS = New Recordset
    RSS.Open "select distinct a.party_code + ' - ' + b.slname as slname from ig_winvhd a,fa_slmas b where a.party_code=b.slcode and a.invono between '" & Trim(DataCombo1.Text) & "' and '" & Trim(DataCombo2.Text) & "' order by slname", DB, adOpenStatic, adLockReadOnly
    Set DataCombo3.RowSource = RSS
    DataCombo3.ListField = "slname"
    Set DataCombo4.RowSource = RSS
    DataCombo4.ListField = "slname"
    If Not RSS.RecordCount = 0 Then
        RSS.MoveFirst
        DataCombo3.Text = RSS(0)
        RSS.MoveLast
        DataCombo4.Text = RSS(0)
    End If
    
    Set rsi = New Recordset
    rsi.Open "select distinct inv_type from ig_winvhd a,fa_slmas b where a.party_code=b.slcode order by inv_type", DB, adOpenStatic, adLockReadOnly
    
    Set DataCombo5.RowSource = rsi
    DataCombo5.ListField = "inv_type"
    'RSI.MoveFirst
    DataCombo5.Text = rsi(0)

Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form invoicedetails", vbInformation, head
    'Resume
End Sub

