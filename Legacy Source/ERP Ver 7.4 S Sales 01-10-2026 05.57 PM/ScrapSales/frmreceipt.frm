VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmreceipt 
   Caption         =   "Yarn Purchase Bill"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11010
   ScaleWidth      =   15240
   Visible         =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtpjvno 
      DataField       =   "pjvno"
      Height          =   345
      Left            =   7185
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   28
      Top             =   690
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.Frame Buttonframe 
      Height          =   675
      Left            =   15
      TabIndex        =   10
      Top             =   -15
      Width           =   11715
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   1095
         Picture         =   "frmreceipt.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "List"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   12
         Left            =   5820
         Picture         =   "frmreceipt.frx":0397
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Print (Ctrl P)"
         Top             =   120
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":07D9
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "frmreceipt.frx":0C23
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Next Record (Ctrl N)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":0F70
         Height          =   510
         Index           =   0
         Left            =   30
         Picture         =   "frmreceipt.frx":127A
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Add (Ctrl +)"
         Top             =   135
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":160D
         Height          =   510
         Index           =   5
         Left            =   2145
         Picture         =   "frmreceipt.frx":1A57
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "First Record (Ctrl F)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":1DBC
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   2
         Left            =   555
         Picture         =   "frmreceipt.frx":20C6
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Delete (Ctrl -)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":2462
         Height          =   510
         Index           =   1
         Left            =   8535
         Picture         =   "frmreceipt.frx":276C
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Modify (Ctrl M)"
         Top             =   135
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":2AE6
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "frmreceipt.frx":2F30
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Previous Record (Ctrl O)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":3280
         Height          =   510
         Index           =   11
         Left            =   5295
         Picture         =   "frmreceipt.frx":36CA
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Exit (Ctrl Q)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":3A5F
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "frmreceipt.frx":3D69
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Save (Ctrl S)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":410B
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "frmreceipt.frx":4415
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Cancel (Ctrl Z)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":4791
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "frmreceipt.frx":4BDB
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Last Record (Ctrl E)"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmreceipt.frx":4F3D
         Height          =   510
         Index           =   4
         Left            =   1620
         Picture         =   "frmreceipt.frx":5247
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Find (Ctrl R)"
         Top             =   135
         Width           =   520
      End
      Begin VB.Label DATLAB 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATE"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d MMMM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   9450
         TabIndex        =   20
         Top             =   240
         Width           =   630
      End
      Begin VB.Label desc 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DESC"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   6720
         TabIndex        =   18
         Top             =   255
         Width           =   2130
      End
   End
   Begin TabDlg.SSTab SSTab2 
      Height          =   6870
      Left            =   135
      TabIndex        =   2
      Top             =   1125
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   12118
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "frmreceipt.frx":55DC
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "CountDataGrid"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      Begin VB.Frame Frame2 
         Height          =   3855
         Left            =   165
         TabIndex        =   3
         Top             =   30
         Width           =   11205
         Begin VB.TextBox Txt_depName 
            BackColor       =   &H00E0E0E0&
            DataField       =   "SUPPLIER"
            Enabled         =   0   'False
            Height          =   345
            Left            =   2865
            Locked          =   -1  'True
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1200
            Width           =   4635
         End
         Begin VB.TextBox Txt_depCode 
            DataField       =   "SLCODE"
            Enabled         =   0   'False
            Height          =   345
            Left            =   1320
            TabIndex        =   4
            Top             =   1200
            Width           =   1440
         End
         Begin VB.TextBox TxtRECIPTNO 
            DataField       =   "reciptno"
            Height          =   345
            Left            =   1320
            TabIndex        =   0
            Top             =   270
            Width           =   1440
         End
         Begin MSComCtl2.DTPicker DTRECIPTDATE 
            DataField       =   "reciptdate"
            Height          =   345
            Left            =   5040
            TabIndex        =   6
            Top             =   195
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   609
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   16056321
            CurrentDate     =   38807
         End
         Begin VB.Label Label4 
            Caption         =   "Department"
            Height          =   240
            Left            =   210
            TabIndex        =   9
            Top             =   1330
            Width           =   1440
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Receipt  No."
            Height          =   195
            Index           =   2
            Left            =   210
            TabIndex        =   8
            Top             =   315
            Width           =   900
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Receipt Date"
            Height          =   195
            Index           =   3
            Left            =   3855
            TabIndex        =   7
            Top             =   240
            Width           =   945
         End
      End
      Begin MSDataGridLib.DataGrid CountDataGrid 
         Height          =   1950
         Left            =   105
         TabIndex        =   1
         Top             =   3885
         Width           =   11325
         _ExtentX        =   19976
         _ExtentY        =   3440
         _Version        =   393216
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   2
         WrapCellPointer =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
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
   Begin ComctlLib.StatusBar StBar 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      TabIndex        =   24
      Top             =   10680
      Width           =   15240
      _ExtentX        =   26882
      _ExtentY        =   582
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   4
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   2028
            MinWidth        =   2028
            Text            =   " Kalsofte"
            TextSave        =   " Kalsofte"
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   15616
            MinWidth        =   15616
            Text            =   "Welcome to Kalsofte. Software Developed by Kalpatharu Software Limited, Coimbatore-641018, Tamilnadu, India."
            TextSave        =   "Welcome to Kalsofte. Software Developed by Kalpatharu Software Limited, Coimbatore-641018, Tamilnadu, India."
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   6
            Object.Width           =   1799
            MinWidth        =   1799
            TextSave        =   "06/08/2014"
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   5
            Object.Width           =   1482
            MinWidth        =   1482
            TextSave        =   "9:47 AM"
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker DTPJVDATE 
      DataField       =   "PJVDATE"
      Height          =   345
      Left            =   5550
      TabIndex        =   29
      Top             =   675
      Visible         =   0   'False
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   609
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   16056321
      CurrentDate     =   38807
   End
   Begin VB.Label heading 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "SCRAP REEIPT ENTRY"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   330
      Left            =   195
      TabIndex        =   22
      Top             =   690
      Width           =   3090
   End
   Begin VB.Shape Shape1 
      BorderWidth     =   2
      Height          =   7125
      Left            =   105
      Top             =   1095
      Width           =   11610
   End
End
Attribute VB_Name = "frmreceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim rs As New ADODB.Recordset
Dim Opt As String
Dim Sql As String
Dim DB As ADODB.Connection
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim SaveEnable As Boolean
Dim adoSecRS As Recordset


Private Sub sAVE_Records()
Dim Rsrec As Recordset
Dim RsPrimary As Recordset
Dim rs1 As Recordset
Dim Thisgl As String
On Error GoTo SaveErr
    SaveEnable = True
    
'    If Validate_Save = False Then Exit Sub
    
If Opt = "add" Then
    Txt_DocNo.Text = GenNumber("docno", "ig_yarnbill_hd", " where divcode='" & divcode & "'", DB)
End If
     
 
 DB.BeginTrans
 

If Opt = "del" Then
    
    '----- aCCOUNTS DELETE
        Set rs1 = New Recordset
        rs1.Open "SELECT a.glcode FROM fa_tcmas a,fa_glmas b WHERE a.glcode=b.glcode and tc = " & Val(txttrans.Text), DB, adOpenStatic
        
        Thisgl = ""
        If Not rs1.EOF Then Thisgl = rs1(0)
        
        DB.Execute (" delete from FA_PURHD where DIVCODE='" & divcode & "' and TC=" & Val(txttrans.Text) & " and PJVNO=" & Val(txtpjvno.Text) & _
            " and  PJVDT='" & Format(DTPJVDATE.value, "yyyy-mm-dd") & "' and SLCODE='" & adoPrimaryRS("SLCODE") & "' and BILLNO='" & Txt_DocNo.Text & _
            "' and BILLDT='" & Format(dtdocdate.value, "yyyy-mm-dd") & "'")
        
        DB.Execute ("delete from FA_PURDT where DIVCODE='" & divcode & "' and TC=" & Val(txttrans.Text) & " and PJVNO=" & Val(txtpjvno.Text) & " and " & _
                    " PJVDT='" & Format(DTPJVDATE.value, "yyyy-mm-dd") & "' and PJVSNO=1 and GLCODE='" & Thisgl & "'")
        
    '--------------
    
    DB.Execute " DELETE FROM IG_YARNBILL_DT WHERE docno='" & Txt_DocNo.Text & "' and docdt='" & Format(dtdocdate.value, "DD-MMM-YYYY") & "' "
    DB.Execute " delete from ig_yarnbill_hd where docno='" & Txt_DocNo.Text & "' and docdt='" & Format(dtdocdate.value, "DD-MMM-YYYY") & "' "

End If


If Opt = "add" Then

    'Update_FA ' FOR ACCOUNTS UPDATION
    
       Set RsPrimary = New Recordset
        
       RsPrimary.Open " select DIVCODE,DOCNO,DOCDT,RECIPTNO,RECIPTDATE,YARNTYPE,a.SLCODE,a.AGENTCODE,AGENTCOMMIS, " & _
     " INVOICENO,INVOICEDATE,DELIVERYMODE,VEHICLENO,PAYTYPE,DUEDATE,a.INSPECT,A.PURTYPE,TOTALAMOUNT,TOTALAMOUNT,a.taxamount,a.pjvno,a.pjvdate,a.transtype from ig_yarnbill_hd A ", DB, adOpenStatic, adLockBatchOptimistic
        RsPrimary.AddNew
        
        If cmbinspect.Text = "YES" Then
             RsPrimary("inspect") = "Y"
        ElseIf cmbinspect.Text = "NO" Then
           RsPrimary("inspect") = "N"
        End If

    adoPrimaryRS("divcode") = divcode
    adoPrimaryRS("docno") = Txt_DocNo.Text
    adoPrimaryRS("docdt") = Format(dtdocdate.value, "DD-MMM-YYYY")
    
    RsPrimary("divcode") = divcode
    RsPrimary("docno") = Txt_DocNo.Text
    RsPrimary("docdt") = Format(dtdocdate.value, "DD-MMM-YYYY")
    RsPrimary("RECIPTNO") = TxtRECIPTNO.Text
    RsPrimary("RECIPTDATE") = Format(DTRECIPTDATE.value, "DD-MMM-YYYY")
    RsPrimary("YARNTYPE") = Mid(Cmb_OJwyn.Text, 1, 1)
    RsPrimary("SLCODE") = Txt_SLCode.Text
    RsPrimary("AGENTCODE") = Txt_BrkrCode.Text
    RsPrimary("AGENTCOMMIS") = Txt_CommPer.Text
    RsPrimary("INVOICENO") = Txt_DcNo.Text
    RsPrimary("INVOICEDATE") = Format(dtdcdate.value, "DD-MMM-YYYY")
    RsPrimary("DELIVERYMODE") = Txt_Delivery.Text
    RsPrimary("VEHICLENO") = Txt_VhNo.Text
    RsPrimary("PAYTYPE") = Txt_PayType.Text
    RsPrimary("DUEDATE") = Format(dtduedate.value, "DD-MMM-YYYY")
    RsPrimary("PURTYPE") = txtpurtype.Text
    RsPrimary("TOTALAMOUNT") = Format(txttotalamount.Text, "#.00")
    RsPrimary("taxamount") = Format(txttax.Text, "#.00")
    RsPrimary("pjvno") = txtpjvno.Text
    RsPrimary("pjvdate") = Format(DTPJVDATE.value, "DD-MMM-YYYY")
    RsPrimary("TRANSTYPE") = txttrans.Text
     
    Set Rsrec = New Recordset
    
    QueryCat " select divcode , DocNo, DOCDT, Sno, COUNTCODE, MILLCODE, GODOWNCODE,PACKTYPE, LOTNO,"
    QueryCat "NOOFPACKS,TOTALKGS,RATEFLAG,RATE,RATEPER,VALUE,DISPER,DISAMT,BEDPER,BEDAMT,"
    QueryCat "EDUCESSPER , EDUCESSAMT, HSCESSPER, HSCESSAMOUNT, CESS_PER, CESS_AMT,a.TAXCODE, TAXPER,"
    QueryCat "TAXAMT , SURPER, SURAMT, FRGPER, FRGAMT, INSPER, INSAMT, PACKPER, PACKAMT, OTHERCHARGES,"
    QueryCat "TOTALAMT FROM ig_yarnbill_Dt A WHERE 1=2 ", Sql
    
    Rsrec.Open Sql, DB, adOpenStatic, adLockBatchOptimistic
    
    adoPrimaryRS.MoveFirst
    adoSecRS.MoveFirst
    
    While Not adoSecRS.EOF
        Rsrec.AddNew
        Rsrec("divcode") = adoPrimaryRS("divcode")
        Rsrec("DocNo") = adoPrimaryRS("docno")
        Rsrec("docdt") = adoPrimaryRS("docdt")
        Rsrec("sno") = adoSecRS("sno")
        Rsrec("countcode") = adoSecRS("countcode")
        Rsrec("millcode") = adoSecRS("millcode")
        Rsrec("godowncode") = adoSecRS("godowncode")
        Rsrec("packtype") = adoSecRS("packtype")
        Rsrec("lotno") = adoSecRS("lotno")
        Rsrec("noofpacks") = adoSecRS("noofpacks")
        Rsrec("totalkgs") = adoSecRS("totalkgs")
        Rsrec("rateflag") = adoSecRS("rateflag")
        Rsrec("rate") = adoSecRS("rate")
        Rsrec("rateper") = adoSecRS("rateper")
        Rsrec("value") = adoSecRS("value")
        Rsrec("DISPER") = adoSecRS("DISPER")
        Rsrec("DISAMT") = adoSecRS("DISAMT")
        Rsrec("BEDPER") = adoSecRS("BEDPER")
        Rsrec("BEDAMT") = adoSecRS("BEDAMT")
        Rsrec("EDUCESSPER") = adoSecRS("EDUCESSPER")
        Rsrec("EDUCESSAMT") = adoSecRS("EDUCESSAMT")
        Rsrec("HSCESSPER") = adoSecRS("HSCESSPER")
        Rsrec("HSCESSAMOUNT") = adoSecRS("HSCESSAMOUNT")
        Rsrec("CESS_PER") = adoSecRS("CESS_PER")
        Rsrec("CESS_AMT") = adoSecRS("CESS_AMT")
        Rsrec("TAXCODE") = adoSecRS("TAXCODE")
        Rsrec("TAXPER") = adoSecRS("TAXPER")
        Rsrec("TAXAMT") = adoSecRS("TAXAMT")
        Rsrec("SURPER") = adoSecRS("SURPER")
        Rsrec("SURAMT") = adoSecRS("SURAMT")
        Rsrec("FRGPER") = adoSecRS("FRGPER")
        Rsrec("FRGAMT") = adoSecRS("FRGAMT")
        Rsrec("INSPER") = adoSecRS("INSPER")
        Rsrec("INSAMT") = adoSecRS("INSAMT")
        Rsrec("PACKPER") = adoSecRS("PACKPER")
        Rsrec("PACKAMT") = adoSecRS("PACKAMT")
        Rsrec("OTHERCHARGES") = adoSecRS("OTHERCHARGES")
        Rsrec("TOTALAMT") = adoSecRS("TOTALAMT")
    adoSecRS.MoveNext
    Wend
    
    RsPrimary.UpdateBatch adAffectAllChapters
    Rsrec.UpdateBatch adAffectAllChapters
        
End If
    
    DB.CommitTrans
  
  If Opt = "add" Then
        MsgBox "Record Saved Successfully", vbInformation, head
    ElseIf Opt = "mod" Then
        MsgBox "Record Modified Successfully", vbInformation, head
    ElseIf Opt = "del" Then
        MsgBox "Record Deleted Successfully", vbInformation, head
    End If
        
        SaveEnable = False
        Opt = "qry"
        Screen.MousePointer = 0
        desc.Caption = "Query"
        querymode
        BUTTON(0).Enabled = True
        BUTTON(0).SetFocus
        Exit Sub
        
SaveErr:
        If SaveEnable = True Then
            DB.RollbackTrans
        End If
        SaveEnable = False
        MsgBox Err.Description, vbInformation, head
        Screen.MousePointer = 0
       ' Call query_mode
        Exit Sub
    
End Sub

Private Sub Add_Records()

    Set adoPrimaryRS = New Recordset
    
    adoPrimaryRS.Open " SELECT divcode,tc,recptno,recptdt,depcode FROM ig_wrechd where 1=2", DB, adOpenStatic, adLockBatchOptimistic
    BindControls
    adoPrimaryRS.AddNew
    add
        
    Set adoSecRS = New Recordset
    adoSecRS.Open " SELECT divcode,tc, recptno,recptdt, sno, scrtyp [Scarp Name], Qty, Uom ,balqty FROM ig_wrecdt WHERE 1=2", DB, adOpenStatic, adLockBatchOptimistic
    
    Set CountDataGrid.DataSource = adoSecRS
    
    Grid_Align

End Sub

Public Sub BindControls()

Dim Obj As Control

For Each Obj In Me.Controls
    If TypeOf Obj Is TextBox Then ' Or TypeOf obj Is DTPicker
        If Trim(Obj.DataField) <> "" Then
            Set Obj.DataSource = adoPrimaryRS
        End If
    End If
Next
If Not adoPrimaryRS.EOF And Not adoPrimaryRS.BOF And adoPrimaryRS.AbsolutePosition > 0 Then
    Set dtduedate.DataSource = adoPrimaryRS
    Set dtdocdate.DataSource = adoPrimaryRS
    Set dtdcdate.DataSource = adoPrimaryRS
    Set DTPJVDATE.DataSource = adoPrimaryRS
End If
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

    If Not adoPrimaryRS.EOF And Not adoPrimaryRS.BOF And SaveEnable = False Then
        
            QueryCat " select divcode , DocNo, DOCDT, Sno, COUNTCODE, MILLCODE, GODOWNCODE,b.description [PACK_TYPE],A.PACKTYPE, LOTNO,"
            QueryCat "NOOFPACKS,TOTALKGS,RATEFLAG,RATE,RATEPER,VALUE,DISPER,DISAMT,BEDPER,BEDAMT,"
            QueryCat "EDUCESSPER , EDUCESSAMT, HSCESSPER, HSCESSAMOUNT, CESS_PER, CESS_AMT,a.TAXCODE, TAXPER,"
            QueryCat "TAXAMT , SURPER, SURAMT, FRGPER, FRGAMT, INSPER, INSAMT, PACKPER, PACKAMT, OTHERCHARGES,"
            QueryCat "TOTALAMT FROM ig_yarnbill_Dt A, IG_PACKTYPE B WHERE A.PACKTYPE=B.PACK_TYPE AND DOCNO='" & adoPrimaryRS("DOCNO") & "' AND DOCDT='" & Format(adoPrimaryRS("DOCDT"), "DD-MMM-YYYY") & "' ", Sql
            
            Set adoSecRS = New Recordset
            adoSecRS.Open Sql, DB, adOpenKeyset, adLockReadOnly
            Set CountDataGrid.DataSource = adoSecRS
            Grid_Align
    End If
    
End Sub

Private Sub CountDataGrid_KeyPress(KeyAscii As Integer)

With CountDataGrid
       
   If CountDataGrid.Col >= 12 And CountDataGrid.Col <= .Columns.count - 1 Then
        Call ToNum(CountDataGrid, 12, KeyAscii)
   End If

  End With
End Sub

Private Sub desc_Change()
Select Case desc.Caption
    Case "Addition"
        Opt = "add"
        
    Case "Modification"
        Opt = "mod"
    Case "Deletion"
        Opt = "del"
        Disabled_controls
    Case "Find"
        Opt = "fnd"
        Disabled_controls
    Case Else
        Opt = "qry"
        'To return default settings - i.e query mode
        'If bTrans = True Then DB.RollbackTrans: bTrans = False
        Call querymode
        Disabled_controls
End Select
'ButtonStatus BUTTON, Opt, adoPrimaryRS, Me.Caption
Screen.MousePointer = 0
End Sub
Private Sub BUTTON_Click(Index As Integer)
Select Case Index
    
Case 0
        Call adddelmod(BUTTON)
      'ADD
       
        desc.Caption = "Addition"
        stbar.Panels(2).Text = ""
        Enabled_controls
        Clear_controls
        Add_Records
        Opt = "add"
      
      TxtRECIPTNO.SetFocus
Case 3
    'LISTING
      ListReport.Strrep = "Yarn Bill"
      ListReport.Show
Case 2
     
      'DEL

      If Record_Exists("IG_YARNbill_HD WHERE DIVCODE='" & divcode & "' and docdt='" & Format(pdate, "DD-MMM-YYYY") & "'", "No Bill For Modify") = False Then Exit Sub
        Opt = "del"
        desc.Caption = "Deletion"
        Buttonframe.Enabled = False
        stbar.Panels(2).Text = "Select Billno from the List"
        LookUp.clear = True
        LookUp.query = " select docno [Bill No],docdt [Bill Date],B.Slname [Supplier],a.slcode from IG_YARNbill_HD A,fa_slmas B where A.slcode=B.slcode AND A.DIVCODE='" & divcode & "' and docdt='" & Format(pdate, "DD-MMM-YYYY") & "' order by docno desc"
        LookUp.ALIGN = "1500,1500,1500,4500"
        LookUp.DefCol = "Supplier,Bill no,Bill date,slcode"
        LookUp.Caption = "Bill Nos"
        LookUp.Show vbModal
        
        If LookUp.Cancel = False Then
        
            Txt_DocNo.Text = LookUp.Fields("bill no")
            dtdocdate.value = LookUp.Fields("bill date")
                                                
            Call querymode
            Call adddelmod(BUTTON)
            Call Disabled_controls
            
            Buttonframe.Enabled = True
            Screen.MousePointer = 0
        Else
            BUTTON(10).Enabled = True
            BUTTON(10).SetFocus
       End If

Case 4
     
      'DEL

      If Record_Exists("IG_YARNbill_HD WHERE DIVCODE='" & divcode & "' ", "No Bill For Modify") = False Then Exit Sub
        Opt = "fnd"
        desc.Caption = "Find"
        Buttonframe.Enabled = False
        stbar.Panels(2).Text = "Select Billno from the List"
        LookUp.clear = True
        LookUp.query = " select docno [Bill No],docdt [Bill Date],B.Slname [Supplier],a.slcode from IG_YARNbill_HD A,fa_slmas B where A.slcode=B.slcode AND A.DIVCODE='" & divcode & "' order by docno desc"
        LookUp.ALIGN = "1500,1500,1500,4500"
        LookUp.DefCol = "Supplier,Bill no,Bill date,slcode"
        LookUp.Caption = "Bill Nos"
        LookUp.Show vbModal
        
        If LookUp.Cancel = False Then
        
            Txt_DocNo.Text = LookUp.Fields("bill no")
            dtdocdate.value = LookUp.Fields("bill date")
                                                
            Call querymode
            Call adddelmod(BUTTON)
            Call Disabled_controls
            
            Buttonframe.Enabled = True
            Screen.MousePointer = 0
            BUTTON(9).Enabled = False
        Else
            BUTTON(10).Enabled = True
            BUTTON(10).SetFocus
       End If


Case 9
    SaveEnable = True
    sAVE_Records
    SaveEnable = False
Case 6
      'NEXT
      desc.Caption = "Query"
      DATLAB.Caption = pdate
      BUTTON(5).Enabled = True
      BUTTON(6).Enabled = True
      BUTTON(7).Enabled = True
      BUTTON(8).Enabled = True
      adoPrimaryRS.MoveNext
      If adoPrimaryRS.EOF Then
        adoPrimaryRS.MoveLast
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            If adoPrimaryRS.AbsolutePosition = adoPrimaryRS.RecordCount Then
                BUTTON(6).Enabled = False
                BUTTON(8).Enabled = False
            Else
                BUTTON(6).Enabled = True
                BUTTON(8).Enabled = True
            End If
       
      End If
      If BUTTON(0).Enabled = True Then BUTTON(0).SetFocus
      
    Case 7
      'PREVIOUS
      desc.Caption = "Query"
      DATLAB.Caption = pdate
      BUTTON(5).Enabled = True
      BUTTON(6).Enabled = True
      BUTTON(7).Enabled = True
      BUTTON(8).Enabled = True
      adoPrimaryRS.MovePrevious
      If adoPrimaryRS.BOF Then
        adoPrimaryRS.MoveFirst
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
            If adoPrimaryRS.AbsolutePosition = 1 Then
                BUTTON(5).Enabled = False
                BUTTON(7).Enabled = False
            Else
                BUTTON(5).Enabled = True
                BUTTON(7).Enabled = True
            End If
      End If
        If BUTTON(0).Enabled = True Then BUTTON(0).SetFocus
    Case 5
      'LAST
      desc.Caption = "Query"
      adoPrimaryRS.MoveFirst
      
      BUTTON(5).Enabled = False
      BUTTON(6).Enabled = True
      BUTTON(7).Enabled = False
      BUTTON(8).Enabled = True
     If BUTTON(0).Enabled = True Then BUTTON(0).SetFocus
      
    Case 8
      'LAST
      desc.Caption = "Query"
      adoPrimaryRS.MoveLast
      
      BUTTON(5).Enabled = True
      BUTTON(6).Enabled = False
      BUTTON(7).Enabled = True
      BUTTON(8).Enabled = False
     If BUTTON(0).Enabled = True Then BUTTON(0).SetFocus
  Case 10
   
      'CANCEL
      Opt = "qry"
      desc.Caption = "Query"
      Screen.MousePointer = 11
      Call querymode
      SSTab2.ZOrder
      If BUTTON(0).Enabled Then BUTTON(0).SetFocus
      Screen.MousePointer = 0
      If BUTTON(0).Enabled = True Then BUTTON(0).SetFocus
Case 11
      'EXIT
      Unload Me
    
End Select
End Sub
Private Sub Clear_controls()
    Dim txt As Control
    
    For Each txt In Me.Controls
        If TypeOf txt Is TextBox Then
            txt.Text = ""
        End If
    Next
End Sub

Private Function add()
    
    If Opt = "add" Then
        dtdocdate.MaxDate = yldate
        dtdocdate.MinDate = yfdate
        dtdocdate.value = pdate
        DTPJVDATE.value = pdate
        dtduedate.value = pdate
        dtdcdate.value = pdate
       
        Txt_DocNo.Text = GenNumber("docno", "ig_yarnbill_hd", " where divcode='" & divcode & "'", DB)
        
    End If
End Function

Private Sub CountDataGrid_AfterColUpdate(ByVal ColIndex As Integer)

If (Opt = "add" Or Opt = "mod") And SaveEnable = False Then
    
    With CountDataGrid
        
        AmountMDisc = Val(.Columns("value").Text) - Val(.Columns("disamt").Text)
        
        Select Case ColIndex
            
            Case .Columns("disPER").ColIndex
                    If (Val(.Columns("disPER").Text)) > 0 And Val(.Columns("value").Text) > 0 Then
                        .Columns("disamt").Text = (Val(.Columns("disPER").Text) / 100) * Val(.Columns("value").Text)
                        total
                    Else
                        .Columns("disamt").Text = 0
                    End If
            Case .Columns("bedPER").ColIndex
                     If (Val(.Columns("bedPER").Text)) > 0 And AmountMDisc > 0 Then
                       .Columns("bedamt").Text = (Val(.Columns("bedPER").Text) / 100) * AmountMDisc
                        total
                     Else
                        .Columns("bedamt").Text = 0
                     End If
            Case .Columns("EducessPER").ColIndex
                    If (Val(.Columns("bedamt").Text)) > 0 And (Val(.Columns("EducessPER").Text)) > 0 Then
                        .Columns("educessamt").Text = (Val(.Columns("EducessPER").Text) / 100) * Val(.Columns("bedamt").Text)
                        total
                    Else
                        .Columns("educessamt").Text = 0
                    End If
            Case .Columns("hscessPER").ColIndex
                    If (Val(.Columns("educessamt").Text)) > 0 And (Val(.Columns("hscessPER").Text)) > 0 Then
                        .Columns("hscessAmount").Text = (Val(.Columns("hscessPER").Text) / 100) * Val(.Columns("educessamt").Text)
                        total
                    Else
                        .Columns("hscessamount").Text = 0
                    End If
            Case .Columns("cess_PER").ColIndex
                    If (Val(.Columns("cess_PER").Text)) > 0 And AmountMDisc > 0 Then
                        .Columns("cess_amt").Text = (Val(.Columns("cess_PER").Text) / 100) * AmountMDisc
                        total
                    Else
                        .Columns("cess_amt").Text = 0
                    End If
            Case .Columns("taxPER").ColIndex
                    If (Val(.Columns("taxPER").Text)) > 0 And AmountMDisc > 0 Then
                        .Columns("taxamt").Text = (Val(.Columns("taxPER").Text) / 100) * AmountMDisc
                        total
                    Else
                        .Columns("taxamt").Text = 0
                    End If
            Case .Columns("surPER").ColIndex
                    If (Val(.Columns("surPER").Text)) > 0 And AmountMDisc > 0 Then
                        .Columns("suramt").Text = (Val(.Columns("surPER").Text) / 100) * AmountMDisc
                        total
                    Else
                        .Columns("suramt").Text = 0
                    End If
            Case .Columns("FrgPER").ColIndex
                    If (Val(.Columns("FrgPER").Text)) > 0 And AmountMDisc > 0 Then
                        .Columns("FrgAmt").Text = (Val(.Columns("FrgPER").Text) / 100) * AmountMDisc
                        total
                     End If
             Case .Columns("INSPER").ColIndex
                     If (Val(.Columns("INSPER").Text)) > 0 And AmountMDisc > 0 Then
                       .Columns("INSamt").Text = (Val(.Columns("INSPER").Text) / 100) * AmountMDisc
                        total
                     Else
                        .Columns("INSamt").Text = 0
                     End If
            Case .Columns("PACKPER").ColIndex
                    If (Val(.Columns("PACKPER").Text)) > 0 And AmountMDisc > 0 Then
                        .Columns("PACKAmt").Text = (Val(.Columns("PACKPER").Text) / 100) * AmountMDisc
                        total
                     End If
            Case .Columns("othercharges").ColIndex
                    .Columns("TotalAmt").Text = Val(.Columns("value").Text) - Val(.Columns("disamt").Text) + Val(.Columns("bedamt").Text) + Val(.Columns("educessamt").Text) + Val(.Columns("hscessamount").Text) + Val(.Columns("cess_amt").Text) + Val(.Columns("taxamt").Text) + Val(.Columns("suramt").Text) + Val(.Columns("FrgAmt").Text) + Val(.Columns("insAmt").Text) + Val(.Columns("PACKAmt").Text) + Val(.Columns("othercharges").Text)
                    total
        End Select
                    
    End With
End If
    
End Sub
Private Sub total()
With CountDataGrid
    .Columns("TotalAmt").Text = Val(.Columns("value").Text) - Val(.Columns("disamt").Text) + Val(.Columns("bedamt").Text) + Val(.Columns("educessamt").Text) + Val(.Columns("hscessamount").Text) + Val(.Columns("cess_amt").Text) + Val(.Columns("taxamt").Text) + Val(.Columns("suramt").Text) + Val(.Columns("FrgAmt").Text) + Val(.Columns("insAmt").Text) + Val(.Columns("PACKAmt").Text) + Val(.Columns("othercharges").Text)
    txttax.Text = Val(.Columns("bedamt").Text) + Val(.Columns("educessamt").Text) + Val(.Columns("hscessamount").Text) + Val(.Columns("cess_amt").Text) + Val(.Columns("taxamt").Text)
    txttotalamount.Text = Format(.Columns("totalamt").Text, "#.00")
End With
End Sub

Private Sub CountDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

Dim rs As Recordset

If (Opt = "add" Or Opt = "mod") And SaveEnable = False Then

  Select Case LastCol

    Case CountDataGrid.Columns("taxcode").ColIndex
           
           Set rs = New Recordset
        
            If rs.State = 1 Then rs.Close
               rs.Open " select tax_code,description [Tax Desc],st_per from ig_tax where tax_code='" & CountDataGrid.Columns("taxcode").Text & "'", DB
            
        If rs.EOF = False Then
                 CountDataGrid.Columns("taxcode").Text = rs!tax_code & ""
        Else
            LookUp.clear = True
            LookUp.query = " select tax_code [Tax Code],description [Tax Desc],st_per from ig_tax "
            LookUp.DefCol = "tax code,st_per"
            LookUp.Caption = "Tax List"
            LookUp.ALIGN = "1000,5000"
            LookUp.Show vbModal
            
            If LookUp.Cancel = False Then
                CountDataGrid.Columns("taxcode").Text = LookUp.Fields("tax code")
                'adoSecondaryRS("tax %") = LookUp.Fields("st_per")
                CountDataGrid.Columns("taxper").Text = LookUp.Fields("st_per")
                CountDataGrid_AfterColUpdate CountDataGrid.Columns("taxper").ColIndex
                            
                CountDataGrid.Col = CountDataGrid.Columns("surper").ColIndex
                CountDataGrid.SetFocus
            Else
                CountDataGrid.Columns("taxcode").Text = ""
                CountDataGrid.SetFocus
            End If
        End If
End Select
End If
End Sub

Private Sub Form_Load()

  DATLAB.Caption = Format(Date, "dd/mm/yyyy")
  
  stbar.Panels(1).Text = SbMsg
  Set DB = New Connection
  dtdocdate.MinDate = yfdate
  dtdocdate.MaxDate = yldate
  dtdocdate.value = pdate
  DTRECIPTDATE.value = pdate
  dtduedate.value = pdate
  dtdcdate.value = pdate
  DTPJVDATE.value = pdate
  DB.CursorLocation = adUseClient
  DB.Open "PROVIDER=MSDataShape;" + connectstring
  
  Opt = "qry"
  desc.Caption = "Query"
  
  CountDataGrid.ScrollBars = dbgAutomatic
    
  Call querymode
  SSTab2.Tab = 0
    
  Sno = 0

    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Modify (Ctrl M)"
    BUTTON(2).ToolTipText = "Delete (Ctrl D)"
   ' BUTTON(3).ToolTipText = "List (Ctrl L)"
    BUTTON(4).ToolTipText = "Find (Ctrl F)"
    BUTTON(5).ToolTipText = "Move First (Ctrl Left)"
    BUTTON(6).ToolTipText = "Move Next (Ctrl Down)"
    BUTTON(7).ToolTipText = "Move Previous (Ctrl Up)"
    BUTTON(8).ToolTipText = "Move Last (Ctrl Right)"
    BUTTON(9).ToolTipText = "Save (Ctrl S)"
    BUTTON(10).ToolTipText = "Cancel (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
   ' BUTTON(12).ToolTipText = "Add (Ctrl P)"
    ''BUTTON(13).ToolTipText = "Add (Ctrl Y)"

End Sub

Private Sub txtpurtype_Change()
Dim rsCodeName As Recordset
  Set rsCodeName = New ADODB.Recordset
        With rsCodeName
            .Open " select purtype,purdesc from rm_purtype where purtype = '" & Trim(txtpurtype.Text) & "'", DB
            If .RecordCount > 0 Then
               txtpurname.Text = !purdesc
            End If
        End With
End Sub

Private Sub txtpurtype_Validate(Cancel As Boolean)
  Dim rsCodeName As Recordset
  Set rsCodeName = New ADODB.Recordset
        With rsCodeName
            .Open " select purtype,purdesc from rm_purtype where purtype = '" & Trim(txtpurtype.Text) & "'", DB
            If .RecordCount > 0 Then
                  txtpurname.Text = !purdesc
            Else
                
                If Opt <> "qry" Then
                    LookUp.clear = True
                    LookUp.query = "select purtype,purdesc from rm_purtype"
                    LookUp.Caption = "Purchase Type Listing"
                    LookUp.DefCol = "Purtype, Purdesc"
                    LookUp.ALIGN = "1000,5500"
                    LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            txtpurtype.Text = LookUp.Fields("purtype")
                            txtpurname.Text = LookUp.Fields("purdesc")
                            LookUp.clear = True
                            
                        Else
                            txtpurtype.Text = ""
                            txtpurname.Text = ""
                            txtpurtype.SetFocus
                        End If
                End If
              End If
           End With
End Sub

Private Sub Txt_depCode_Change()
    
If Trim(Txt_depCode.Text) <> "" And (Opt = "add" Or Opt = "mod") Then
    If rs.State = 1 Then rs.Close
       rs.Open " select depcode,depname from In_dep where divcode='" & divcode & "' and depcode='" & Txt_depCode.Text & "'", DB, adOpenKeyset, adLockReadOnly
        
        If rs.EOF = False Then
           Txt_depName.Text = rs!depname
           
        End If
End If
End Sub

Private Sub Txt_depCode_Validate(Cancel As Boolean)
If Opt = "add" Or Opt = "mod" Then
    If rs.State = 1 Then rs.Close
        rs.Open " select depcode,depname from In_dep where divcode='" & divcode & "' and depcode='" & Txt_depCode.Text & "'", DB, adOpenKeyset, adLockReadOnly
        
        If rs.EOF = False Then
            Txt_depName.Text = rs!depname
        Else
            LookUp.query = " select depcode,depname from In_dep where divcode='" & divcode & "' and depcode like '" & Txt_depCode.Text & "'%"
            LookUp.DefCol = "depcode,depname"
            LookUp.ALIGN = "1000,2000"
            LookUp.Show vbModal
            If LookUp.Cancel = False Then
                Txt_depCode.Text = LookUp.Fields("depcode")
                Txt_depName.Text = LookUp.Fields("depname")
            Else
                Txt_depCode.Text = ""
                Txt_depCode.SetFocus
            End If
        End If
End If
End Sub

Private Sub TxtRECIPTNO_Validate(Cancel As Boolean)

If Opt = "add" Then

    QueryCat " SELECT INVOICENO,INVOICEDATE,F.SLNAME,RECIPTNO,RECIPTDATE FROM IG_YARNRECIPT_HD H "
    QueryCat " LEFT OUTER JOIN  FA_SLMAS F ON F.SLCODE=H.SLCODE where h.reciptno not in( select reciptno from ig_yarnbill_hd) ", Sql
    
    If rs.State = 1 Then rs.Close
        rs.Open Sql & " and reciptno='" & TxtRECIPTNO.Text & "'", DB, adOpenKeyset, adLockReadOnly
    
    If rs.EOF = False Then
       TxtRECIPTNO.Text = rs("reciptno")
       DTRECIPTDATE.value = rs("reciptdate")
    
    Else
        
        LookUp.clear = True
        LookUp.query = Sql
        LookUp.DefCol = "INVOICENO,SLNAME,RECIPTNO"
        LookUp.ALIGN = "1000,1000,3000,1000"
        LookUp.Caption = "Yarn ReciptPurchase List"
        LookUp.Show vbModal
    
        If LookUp.Cancel = False Then
            TxtRECIPTNO.Text = LookUp.Fields("reciptno")
            DTRECIPTDATE.value = LookUp.Fields("reciptdate")
            disp_values
        Else
            TxtRECIPTNO.Text = ""
            TxtRECIPTNO.SetFocus
        End If
    End If

End If

End Sub
Private Sub querymode()

If Opt = "mod" Or Opt = "del" Or Opt = "fnd" Then

    QueryCat " select MAS.TOTALAMOUNT,DOCNO,isnull(DOCDT,'') docdt, reciptno,vehicleno,isnull(reciptdate,'') reciptdate,divcode,mas.agentcommis, mas.INSPECT,yarntype,invoiceno,invoicedate,pjvno,isnull(pjvdate,'') pjvdate,transtype,taxamount,"
    QueryCat "A.slcode , B.SLCODE AGENTCODE,vehicleno,A.SLNAME SUPPLIER,B.SLNAME AGENT,deliverymode,c.name delivery, vehicleno,paytype,d.description pay,duedate,MAS.PURTYPE,RM.purdesc PURNAME from ig_yarnBILL_hd mas"
    QueryCat "left outer join fa_slmas a on a.slcode=mas.slcode"
    QueryCat "left outer join fa_slmas B on B.SLCODE=MAS.AGENTcode"
    QueryCat "left outer join ig_carrier c on c.carrier_code=mas.deliverymode"
    QueryCat "LEFT OUTER JOIN rm_purtype RM ON RM.PURTYPE=MAS.PURTYPE "
    QueryCat "left outer join ig_paytype d on d.code=mas.paytype where docdt>='" & Format(yfdate, "DD-MMM-YYYY") & "' AND docDT<='" & Format(yldate, "DD-MMM-YYYY") & "' and docno='" & Txt_DocNo.Text & "' ", Sql
    
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open Sql, con, adOpenKeyset, adLockReadOnly
    BindControls
        
    If adoPrimaryRS("inspect") = "Y" Then
             cmbinspect.Text = "YES"
    ElseIf adoPrimaryRS("inspect") = "N" Then
           cmbinspect.Text = "NO"
    End If
   
    If adoPrimaryRS("YARNTYPE") = "R" Then
       Cmb_OJwyn.Text = "R - Own Yarn Reciept"
    Else
        Cmb_OJwyn.Text = ""
    End If
    

ElseIf Opt = "qry" Then

    QueryCat " select MAS.TOTALAMOUNT,DOCNO,DOCDT, reciptno,vehicleno,reciptdate,divcode,mas.agentcommis, mas.INSPECT,yarntype,invoiceno,invoicedate,pjvno,ISNULL(pjvdate,'') PJVDATE,transtype,taxamount,"
    QueryCat "A.slcode , B.SLCODE AGENTCODE,vehicleno,A.SLNAME SUPPLIER,B.SLNAME AGENT,deliverymode,c.name delivery, vehicleno,paytype,d.description pay,duedate,MAS.PURTYPE,RM.purdesc PURNAME from ig_yarnBILL_hd mas"
    QueryCat "left outer join fa_slmas a on a.slcode=mas.slcode"
    QueryCat "left outer join fa_slmas B on B.SLCODE=MAS.AGENTcode"
    QueryCat "left outer join ig_carrier c on c.carrier_code=mas.deliverymode"
    QueryCat "LEFT OUTER JOIN rm_purtype RM ON RM.PURTYPE=MAS.PURTYPE "
    QueryCat "left outer join ig_paytype d on d.code=mas.paytype where docdt>='" & Format(yfdate, "DD-MMM-YYYY") & "' AND docDT<='" & Format(yldate, "DD-MMM-YYYY") & "' ", Sql
    
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open Sql, con, adOpenKeyset, adLockReadOnly
    BindControls

If adoPrimaryRS.EOF = False Then
    If adoPrimaryRS("inspect") = "Y" Then
             cmbinspect.Text = "YES"
    ElseIf adoPrimaryRS("inspect") = "N" Then
           cmbinspect.Text = "NO"
    End If
   
    If adoPrimaryRS("YARNTYPE") = "R" Then
       Cmb_OJwyn.Text = "R - Own Yarn Reciept"
    Else
        Cmb_OJwyn.Text = ""
    End If
End If
End If
End Sub
Private Sub disp_values()
Dim rsmas As New Recordset
Dim Sno As Integer
    QueryCat " select reciptno,vehicleno,reciptdate,divcode,mas.agentcommis, mas.INSPECT,yarntype,invoiceno,invoicedate,"
    QueryCat "A.slcode SUPCODE, B.SLCODE AGENTCODE,vehicleno,A.SLNAME SUPPLIER,B.SLNAME AGENT,deliverymode,c.name delivery, vehicleno,paytype,d.description pay,duedate from ig_yarnrecipt_hd mas"
    QueryCat "left outer join fa_slmas a on a.slcode=mas.slcode"
    QueryCat "left outer join fa_slmas B on B.SLCODE=MAS.AGENTcode"
    QueryCat "left outer join ig_carrier c on c.carrier_code=mas.deliverymode"
    QueryCat "left outer join ig_paytype d on d.code=mas.paytype where reciptno='" & TxtRECIPTNO.Text & "' and reciptdate='" & Format(DTRECIPTDATE.value, "DD-MMM-YYYY") & "'  ", Sql

    If rsmas.State = 1 Then rsmas.Close
        rsmas.Open Sql, DB, adOpenKeyset, adLockReadOnly
        
    If rsmas.EOF = False Then
            
            Txt_SLCode.Text = rsmas!supcode
            Txt_SLName.Text = rsmas!SUPPLIER
            Txt_BrkrCode.Text = rsmas!AgentCode
            Txt_BrkrName.Text = rsmas!AGENT
            Txt_CommPer.Text = Val(rsmas!AGENTCOMMIS & "")
            If rsmas!INSPECT = "Y" Then
                cmbinspect = "YES"
            Else
                cmbinspect = "NO"
            End If
            txtdeliverydesc.Text = rsmas!Delivery & ""
            Txt_Delivery.Text = rsmas!DELIVERYMODE & ""
            Txt_PayType.Text = rsmas!paytype & ""
            Txt_payname.Text = rsmas!PAY & ""
            dtduedate.value = Format(rsmas!DUEDATE, "DD/MM/YYYY")
            Txt_DcNo.Text = rsmas!invoiceno
            dtdcdate.value = Format(rsmas!INVOICEDATE, "DD/MM/YYYY")
            If rsmas!YarnType = "R" Then
                Cmb_OJwyn.Text = "R - Own Yarn Reciept"
            Else
                Cmb_OJwyn.Text = ""
            End If
            Txt_VhNo.Text = rsmas!VehicleNo & ""
    End If
    
       
        QueryCat " SELECT A.DIVCODE,A.COUNTCODE,A.MILLCODE,A.GODOWNCODE,B.DESCRIPTION [PACK_TYPE],A.PACKTYPE ,A.LOTNO,"
        QueryCat " A.NOOFPACKS,A.TOTALKGS,A.RATEFLAG,A.RATE,A.RATEPER,A.VALUE "
        QueryCat " FROM IG_YARNRECIPT_DT1 A,IG_PACKTYPE B WHERE A.PACKTYPE=B.PACK_TYPE AND reciptno='" & TxtRECIPTNO.Text & "' and reciptdate='" & Format(DTRECIPTDATE.value, "DD-MMM-YYYY") & "' and divcode='" & divcode & "'", Sql
    
    If rsmas.State = 1 Then rsmas.Close
        rsmas.Open Sql, DB, adOpenKeyset, adLockReadOnly
    Sno = 0
    
    While Not rsmas.EOF
            adoSecRS.AddNew
        Sno = Sno + 1
        adoSecRS("sno") = Sno
        adoSecRS("countcode") = rsmas("countcode")
        adoSecRS("millcode") = rsmas("millcode")
        adoSecRS("godowncode") = rsmas("godowncode")
        adoSecRS("packtype") = rsmas("packtype")
        adoSecRS("pack_type") = rsmas("pack_type")
        adoSecRS("lotno") = rsmas("lotno")
        adoSecRS("noofpacks") = rsmas("noofpacks")
        adoSecRS("totalkgs") = rsmas("totalkgs")
        adoSecRS("rateflag") = rsmas("rateflag")
        adoSecRS("rate") = rsmas("rate")
        adoSecRS("rateper") = rsmas("rateper")
        adoSecRS("value") = rsmas("value")
        
        rsmas.MoveNext
    Wend
    Grid_Align
    
    CountDataGrid.Col = CountDataGrid.Columns("DISPER").ColIndex
    CountDataGrid.SetFocus

End Sub
Private Sub Grid_Align()
Dim I As Integer

adoSecRS.Open " SELECT divcode,tc, recptno,recptdt, sno, scrtyp [Scarp Name], Qty, Uom ,balqty FROM ig_wrecdt WHERE 1=2", DB, adOpenStatic, adLockBatchOptimistic
With CountDataGrid
        .Columns("divcode").Width = 0
        .Columns("divcode").Visible = False
         .Columns("tc").Visible = False
         .Columns("recptno").Visible = False
        .Columns("sno").Visible = False
        
        .Columns("scrap name").Width = 2500
            
        .Columns("noofpacks").Locked = True
        .Columns("totalkgs").Locked = True
        .Columns("rateflag").Locked = True
        .Columns("rate").Locked = True
        .Columns("rateper").Locked = True
        .Columns("value").Locked = True
        
        .Columns("packtype").Visible = False
        .Columns("divcode").Visible = False
        .Columns("docno").Visible = False
        .Columns("docdt").Visible = False
        .Columns("sno").Visible = False
        
        .Columns("totalkgs").NumberFormat = "#.000"
        
        .Columns("countcode").Width = 1000
        .Columns("millcode").Width = 1000
        .Columns("godowncode").Width = 1000
        .Columns("pack_type").Width = 700
        .Columns("lotno").Width = 700
        .Columns("noofpacks").Width = 1000
        .Columns("totalkgs").Width = 1000
        .Columns("rateflag").Width = 700
        .Columns("rate").Width = 700
        .Columns("rateper").Width = 800
        .Columns("value").Width = 800
        .Columns("DIVCODE").Width = 0
        .Columns("totalkgs").NumberFormat = "#.000"
        
        For I = 12 To .Columns.count - 1
            .Columns(I).NumberFormat = "#.00"
            If I >= 16 Then
            .Columns(I).Width = 1000
            End If
        Next
        
        For I = 13 To .Columns.count - 6 Step 2
            If I = .Columns("TAXPER").ColIndex Then I = I - 1
            .Columns(I).Locked = True
        Next
            .Columns("TAXPER").Locked = True
            .Columns("TAXCODE").Locked = True
            .Columns("TAXAMT").Locked = True
End With
End Sub
Private Sub Enabled_controls()
    Dim txt As Control
    
    Frame2.Enabled = True
    For Each txt In Me.Controls
        If TypeOf txt Is TextBox Then
            txt.Locked = True
        End If
    Next
Txt_depName.Locked = False
End Sub
Private Sub Disabled_controls()
    Dim txt As Control
    
    For Each txt In Me.Controls
        If TypeOf txt Is TextBox Then
            txt.Locked = True
        End If
    Next
Frame2.Enabled = False

End Sub

Private Sub txttrans_Change()
   
  If rs.State = 1 Then rs.Close
    rs.Open "select a.tc,a.tchead from fa_tcmas a,fa_param b where a.tc = " & Val(txttrans.Text) & " and a.tc between b.frompurtc and b.topurtc", DB, adOpenStatic
   
   If rs.RecordCount <> 0 Then
     txttrans.Text = rs(0)
     txttransname.Text = rs(1)
   Else
     txttrans.Text = ""
     txttransname.Text = ""
   End If

End Sub

Private Sub txtTrans_Validate(Cancel As Boolean)
Dim RstTemp As Recordset

If Opt = "add" Then


    Set RstTemp = New Recordset

    RstTemp.Open "select a.tc as TC,a.tchead from fa_tcmas a,fa_param b where a.tc between b.frompurtc and b.topurtc and tc=" & Val(txttrans.Text), DB

    If RstTemp.RecordCount > 0 Then
        txttransname.Text = RstTemp(1)
    Else
        LookUp.clear = True
        LookUp.query = "select a.tc as TC,a.tchead from fa_tcmas a,fa_param b where a.tc between b.frompurtc and b.topurtc"
        LookUp.Caption = "TC Listing"
        LookUp.DefCol = "Tc"
        LookUp.ALIGN = "1500,2500"
        LookUp.Show vbModal
        If LookUp.Cancel = False Then
           txttrans.Text = LookUp.Fields(0)
           txttransname.Text = LookUp.Fields(1)
           LookUp.clear = True
        Else
        End If
        
        If Len(txttrans.Text) = 0 Then
           MsgBox "Ivalid Transaction Type", vbInformation
           Cancel = True
        End If
    End If
End If


End Sub
