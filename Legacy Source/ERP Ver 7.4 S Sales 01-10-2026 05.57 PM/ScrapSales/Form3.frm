VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Form3 
   Caption         =   "Party Stock"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      Caption         =   " "
      Height          =   2385
      Left            =   1155
      TabIndex        =   4
      Top             =   1560
      Width           =   5910
      Begin VB.CommandButton Cmd_Ok 
         Caption         =   "&Ok"
         Height          =   375
         Left            =   1635
         TabIndex        =   2
         Top             =   1695
         Width           =   1185
      End
      Begin VB.CommandButton Cmd_Exit 
         Caption         =   "&Exit"
         Height          =   375
         Left            =   2970
         TabIndex        =   3
         Top             =   1710
         Width           =   1185
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   345
         Left            =   2400
         TabIndex        =   1
         Top             =   990
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd-mmm-yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         Height          =   345
         Left            =   2415
         TabIndex        =   0
         Top             =   630
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd-mmm-yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1605
         TabIndex        =   7
         Top             =   1020
         Width           =   495
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "Party Wise Stock"
         DataField       =   "&H8000000D&"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   15
         TabIndex        =   6
         Top             =   90
         Width           =   5865
      End
      Begin VB.Line Line1 
         X1              =   45
         X2              =   5895
         Y1              =   1560
         Y2              =   1560
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1605
         TabIndex        =   5
         Top             =   660
         Width           =   495
      End
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection

Private Sub Cmd_Exit_Click()
Unload Me
End Sub

Private Sub Cmd_Ok_Click()
        Screen.MousePointer = 11
         Set DB = New Connection
         DB.Open connectstring
         Set REP = New Report.ReportView
          a = FreeFile
          pg = 1
          co = 0
          Close
          'Open "c:\sale.txt" For Output As #a
          Open KALFOLDERDATA & "\sale.TXT" For Output As #a
          Print #a, Chr(18)
          Set rs = New Recordset
          rs.Open "SELECT DATE,A.PRODUCT_CODE,SUM(EPACK_NO-SPACK_NO+1) AS PROD_PACKS,SUM(KGS)AS RECEIPTS,a.cust_code,description FROM IG_RPACKHD A,IG_RPACKDT B,ig_product c  WHERE a.product_code=c.product_code and b.product_code=c.product_code and A.DIVCODE=B.DIVCODE AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.DOC_NO=B.DOC_NO AND A.DOC_TYPE=B.DOC_TYPE  and a.date between '" & Format(MaskEdBox2.Text, "yyyy/mm/dd") & "' and '" & Format(MaskEdBox1.Text, "yyyy/mm/dd") & "'  GROUP BY DATE,A.PRODUCT_CODE,A.RATE,a.cust_code,C.DESCRIPTION ", DB, adOpenStatic
          If rs.BOF Then
            MsgBox "No records found for this month", vbInformation, head
            Close #f
            Exit Sub
          End If
          Print #a, Space(5); CENTRE(divname, 80, " ")
          Print #a, Space(5); String(86, "-")
          Print #a, Space(5) + "PARTY "
          Print #a, Space(5) + "PARTY                        CODE    DESCRIPTION                 BALE            KGS"
          Print #a, Space(5); String(86, "-")
          For i = 1 To rs.RecordCount
          Set Namers = New Recordset
          Namers.Open "SELECT SLNAME FROM FA_SLMAS WHERE SLCODE='" & rs("CUST_CODE") & "'", DB, adOpenStatic
          If Not Namers.EOF Then
                Name1 = Namers(0)
          Else
                Name1 = ""
          End If
          Print #a, Space(5); Padr(Name1, 28, " "); Space(1); Padr(rs("PRODUCT_CODE"), 6, " "); Space(2); Padr(rs("DESCRIPTION"), 27, " "); Padl(rs("PROD_PACKS"), 6, " "); ; Padl(INF(rs("RECEIPTS"), 1), 14, " ")
          co = co + 1
          If co > 65 Then
            pg = pg + 1
          co = 0
          'Call header(pg, co)
          End If
          
          rs.MoveNext
          Next
      
      Print #a, Space(5); String(86, "-")
      Print #a, Chr(12)
      Close #a
'      Open "c:\sale.bat" For Output As #a
'      Print #a, "cd\"
'      Print #a, "c:"
'      Print #a, "cd\"
'      Print #a, "type sale.txt > prn"
'    Close #a
'    REP.txtfile = "c:\sale.txt"
'    REP.Batfile = "c:\sale.bat"
     a = FreeFile
    Call KALBATPROCESS("sale")
    Screen.MousePointer = 0
End Sub

Private Sub Form_Load()
MaskEdBox2.Text = Format(yfdate, "DD/MM/YYYY")
MaskEdBox1.Text = Format(pdate, "DD/MM/YYYY")
End Sub

Private Sub MaskEdBox1_Validate(Cancel As Boolean)
Dim chk As Integer
'If IsDate(MaskEdBox1.Text) = False Then
'    Cancel = True
'    MaskEdBox1.Text = "__/__/____"
'    MaskEdBox1.SetFocus
'Else
'    MsgBox "Invalid Date Format", vbInformation
'End If
End Sub
Private Sub MaskEdBox2_Validate(Cancel As Boolean)
Dim chk As Integer
'If IsDate(MaskEdBox2.Text) Then
'   If DateValue(Format(MaskEdBox2.Text, "dd-mmm-yy")) < DateValue(Format(yfdate, "dd-mmm-yy")) Or DateValue(Format(MaskEdBox2.Text, "dd-mmm-yy")) > DateValue(Format(yldate, "dd-mmm-yy")) Then
'      MsgBox "Enter Current Financial Year Date Only", vbInformation
'      Cancel = True
'   Else
'      Cancel = False
'      Cmd_Ok.SetFocus
'      Exit Sub
'   End If
'Else
'MsgBox "Invalid Date Format", vbInformation
'End If
'Cancel = True
'MaskEdBox2.Text = "__/__/____"
'MaskEdBox2.SetFocus
End Sub
