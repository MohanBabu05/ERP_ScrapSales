VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frm_salesrate 
   Caption         =   "SALES RATE"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9630
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command2 
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6285
      TabIndex        =   3
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Crystal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4890
      TabIndex        =   0
      Top             =   4200
      Width           =   1215
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   570
      Top             =   1230
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Height          =   315
      Left            =   4890
      TabIndex        =   1
      Top             =   3600
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Height          =   315
      Left            =   4890
      TabIndex        =   2
      Top             =   3000
      Width           =   3765
      _ExtentX        =   6641
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin Crystal.CrystalReport CR1 
      Left            =   600
      Top             =   2040
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   4890
      TabIndex        =   4
      Top             =   1750
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221249537
      CurrentDate     =   39283
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   4890
      TabIndex        =   5
      Top             =   2370
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      Format          =   221249537
      CurrentDate     =   39283
   End
   Begin VB.Label Label1 
      Caption         =   "From Date"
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
      Left            =   2670
      TabIndex        =   10
      Top             =   1800
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "To Date"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2670
      TabIndex        =   9
      Top             =   2400
      Width           =   1815
   End
   Begin VB.Shape Shape1 
      Height          =   3945
      Left            =   1890
      Top             =   1080
      Width           =   6855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Sales Rate"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   1900
      TabIndex        =   8
      Top             =   1080
      Width           =   6855
   End
   Begin VB.Label Label5 
      Caption         =   "From Scrap Type"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2670
      TabIndex        =   7
      Top             =   3000
      Width           =   1965
   End
   Begin VB.Label Label6 
      Caption         =   "To Scrap Type"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2670
      TabIndex        =   6
      Top             =   3600
      Width           =   1935
   End
End
Attribute VB_Name = "frm_salesrate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim lincnt As Integer
Dim Rs As Recordset, rs1 As Recordset, RS2 As Recordset
Dim a As Integer
Dim pg As Integer
Dim cnt As Integer
Dim rsb As Recordset

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
    Dim Rs As Recordset
    Dim result As Recordset
    
    Set DB = New Connection
    DB.Open "PROVIDER=MSDataShape;" & connectstring
    
    U = Format(DTPicker1.value, "yyyy/mm/dd")
    V = Format(DTPicker2.value, "yyyy/mm/dd")
    W = Trim(Mid(DataCombo1.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    z = Trim(Mid(DataCombo2.Text, 1, InStr(DataCombo1.Text, "-") - 1))
    
    Y = ""
    'X = Trim(Combo1.Text)
    s = ""
   
    On Error GoTo ErrHand
       
    Set DB = New Connection
    DB.Open connectstring
    
    Dim CryCls_ScrapSales_ScrapInvoice As New clsCrystal
    Set CryCls_ScrapSales_ScrapInvoice.cryRept = Cry_ScrapSales_Rate
    CryCls_ScrapSales_ScrapInvoice.CrystalPrint

    CrystalReport1.Reset
    CrystalReport1.Connect = connectstring
    CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
    CrystalReport1.ParameterFields(0) = "@DIVCODE;" & divcode
    CrystalReport1.ParameterFields(1) = "@FDATE;" & Format(U, "yyyy-mm-dd")
    CrystalReport1.ParameterFields(2) = "@TDATE;" & Format(V, "yyyy-mm-dd")
    CrystalReport1.ParameterFields(3) = "@FSCRAPTYPE;" & W
    CrystalReport1.ParameterFields(4) = "@TSCRAPTYPE;" & z
    
    CrystalReport1.WindowShowPrintSetupBtn = True
    CrystalReport1.WindowShowSearchBtn = True
    CrystalReport1.WindowState = crptMaximized
    
    SendKeys "{ENTER}"
    CrystalReport1.Action = 1
    CrystalReport1.PrinterCopies = 1
    Screen.MousePointer = 0
    Exit Sub
ErrHand:
    MsgBox err.Description, vbCritical, head
End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

 Set DB = New Connection
   DB.CursorLocation = adUseClient
   DB.Open "PROVIDER=MSDataShape;" & connectstring
   DTPicker1.value = Format(Date, "DD/MM/YYYY")
   DTPicker2.value = Format(Date, "DD/MM/YYYY")
  Set Rs = New Recordset
  Rs.Open "Select  scrtyp + ' - '+ scrdesc as scrtype from ig_scraptype ORDER BY scrtyp ", DB, adOpenDynamic
  If Rs.RecordCount > 0 Then Rs.MoveFirst
            Set DataCombo1.RowSource = Rs
            DataCombo1.ListField = "scrtype"
            Set DataCombo2.RowSource = Rs
            DataCombo2.ListField = "scrtype"
            If Not Rs.EOF Then
            DataCombo1.Text = Rs(0)
            Rs.MoveLast
            DataCombo2.Text = Rs(0)
         End If

Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form salrpt", vbInformation, head

End Sub



