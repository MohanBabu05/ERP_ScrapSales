VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CFC4C9B4-8AE8-11D3-A1A8-008048DB5FA9}#1.1#0"; "listacx.ocx"
Begin VB.Form Frmrecpt 
   Caption         =   "Receipt entry"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10680
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   7650
   ScaleWidth      =   10680
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   800
      Left            =   7680
      Top             =   6960
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   0
      TabIndex        =   17
      Top             =   -120
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":0000
         Height          =   550
         Index           =   8
         Left            =   3210
         Picture         =   "frmRecpt.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         DownPicture     =   "frmRecpt.frx":07AC
         Height          =   550
         Index           =   10
         Left            =   4260
         Picture         =   "frmRecpt.frx":0AB6
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":0E32
         Height          =   550
         Index           =   9
         Left            =   3735
         Picture         =   "frmRecpt.frx":113C
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         CausesValidation=   0   'False
         DownPicture     =   "frmRecpt.frx":14DE
         Height          =   550
         Index           =   11
         Left            =   4785
         Picture         =   "frmRecpt.frx":1928
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":1CBD
         Height          =   550
         Index           =   7
         Left            =   2685
         Picture         =   "frmRecpt.frx":2107
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":2457
         Enabled         =   0   'False
         Height          =   550
         Index           =   1
         Left            =   8865
         Picture         =   "frmRecpt.frx":2761
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   135
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":2ADB
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   550
         Index           =   2
         Left            =   570
         Picture         =   "frmRecpt.frx":2DE5
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":3181
         Height          =   550
         Index           =   5
         Left            =   1635
         Picture         =   "frmRecpt.frx":35CB
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":3930
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "frmRecpt.frx":3C3A
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":3FCD
         Height          =   550
         Index           =   6
         Left            =   2160
         Picture         =   "frmRecpt.frx":4417
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Next Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmRecpt.frx":4764
         Height          =   550
         Index           =   4
         Left            =   1110
         Picture         =   "frmRecpt.frx":4A6E
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Find"
         Top             =   120
         Width           =   520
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
         Left            =   6195
         TabIndex        =   19
         Top             =   268
         Width           =   840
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
         Left            =   7725
         TabIndex        =   18
         Top             =   268
         Width           =   630
      End
   End
   Begin VB.Frame Frame4 
      BorderStyle     =   0  'None
      Height          =   1845
      Left            =   120
      TabIndex        =   16
      Top             =   960
      Width           =   9255
      Begin TabDlg.SSTab SSTab1 
         Height          =   2415
         Left            =   150
         TabIndex        =   15
         Top             =   150
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   4260
         _Version        =   393216
         Tabs            =   1
         TabsPerRow      =   1
         TabHeight       =   520
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "frmRecpt.frx":4E03
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         Begin VB.Frame Frame1 
            Height          =   1545
            Left            =   120
            TabIndex        =   28
            Top             =   90
            Width           =   8895
            Begin VB.TextBox TXTFIELDS 
               BackColor       =   &H8000000A&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   2
               Left            =   2610
               Locked          =   -1  'True
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   840
               Width           =   5415
            End
            Begin VB.TextBox TXTFIELDS 
               DataField       =   "depcode"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   1
               Left            =   1590
               TabIndex        =   12
               Top             =   840
               Width           =   975
            End
            Begin MSMask.MaskEdBox MaskEdBox1 
               DataField       =   "recptdt"
               Height          =   345
               Index           =   0
               Left            =   6840
               TabIndex        =   31
               TabStop         =   0   'False
               Top             =   330
               Width           =   1065
               _ExtentX        =   1879
               _ExtentY        =   609
               _Version        =   393216
               Enabled         =   0   'False
               MaxLength       =   10
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSComCtl2.DTPicker DTPicker1 
               Height          =   345
               Index           =   0
               Left            =   6840
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   330
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   609
               _Version        =   393216
               Enabled         =   0   'False
               Format          =   230752257
               CurrentDate     =   39684
            End
            Begin VB.TextBox TXTFIELDS 
               DataField       =   "recptno"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   0
               Left            =   1590
               Locked          =   -1  'True
               TabIndex        =   11
               TabStop         =   0   'False
               Top             =   360
               Width           =   975
            End
            Begin VB.Label Label3 
               Caption         =   "Receipt Date"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   5280
               TabIndex        =   33
               Top             =   360
               Width           =   1545
            End
            Begin VB.Label Label2 
               Caption         =   "Department"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   120
               TabIndex        =   32
               Top             =   880
               Width           =   1455
            End
            Begin VB.Label Label1 
               Caption         =   "Receipt No."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   120
               TabIndex        =   29
               Top             =   440
               Width           =   1215
            End
         End
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   20
      Top             =   7350
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1923
            MinWidth        =   1923
            Text            =   "KSL"
            TextSave        =   "KSL"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   11201
            MinWidth        =   11201
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "03/07/2026"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "01:04 PM"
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
   Begin TabDlg.SSTab SSTab2 
      Height          =   3840
      Left            =   270
      TabIndex        =   21
      Top             =   2790
      Width           =   9120
      _ExtentX        =   16087
      _ExtentY        =   6773
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      TabCaption(0)   =   " "
      TabPicture(0)   =   "frmRecpt.frx":4E1F
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "grddatagrid"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin MSDataGridLib.DataGrid grddatagrid 
         Height          =   3615
         Left            =   120
         TabIndex        =   14
         Top             =   120
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   6376
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         BackColor       =   16777215
         Enabled         =   -1  'True
         HeadLines       =   1
         RowHeight       =   19
         TabAcrossSplits =   -1  'True
         TabAction       =   2
         WrapCellPointer =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
   Begin VB.Frame Frame6 
      Height          =   5760
      Left            =   240
      TabIndex        =   22
      Top             =   960
      Visible         =   0   'False
      Width           =   9270
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "frmRecpt.frx":4E3B
         Height          =   615
         Left            =   4740
         Picture         =   "frmRecpt.frx":521D
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   3630
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "frmRecpt.frx":55F0
         Height          =   660
         Left            =   3075
         Picture         =   "frmRecpt.frx":59D6
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   3630
         Width           =   1185
      End
      Begin listacx.codelist Ksldesc1 
         Height          =   2385
         Left            =   780
         TabIndex        =   23
         Top             =   120
         Width           =   7275
         _ExtentX        =   12832
         _ExtentY        =   4207
         caption         =   ""
      End
      Begin VB.Label listlb 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Caption"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   315
         Left            =   45
         TabIndex        =   26
         Top             =   120
         Width           =   9105
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Receipt Entry"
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
      Left            =   180
      TabIndex        =   27
      Top             =   620
      Width           =   1725
   End
End
Attribute VB_Name = "Frmrecpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ROWID As Integer
Dim ITamt As Double
Dim ITSCamt As Double
Dim SLNO As Integer
Dim bank As String
Dim tot As Double
Dim totass, totbed, tottax, totsc, totinvamt As Double
Dim AssValue, BedAmt, AedAmt, TaxAmt, ScAmt As Double
Dim EduAmt As Double
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim QryRS As Recordset
Dim WithEvents ADOSECONDARYRS As Recordset
Attribute ADOSECONDARYRS.VB_VarHelpID = -1
Dim Rsrec As Recordset


Dim rate As Double
Dim Rs, rs1, RS2 As Recordset
Dim rs3 As Recordset
Dim DB As Connection
Dim Opt, STFLAG As String
Dim st, ST1, st2 As String
Dim ITARY() As String
Dim cou, Col As Integer
Dim cou1, c As Integer
Dim FLG As String
Dim rep As Report.ReportView
Dim a, B As Integer
Dim ex1 As Double
Dim xx As Integer
Dim cess_amt As Double
Dim Str As String
Dim docno As String
Dim SCPer, STPer, AEDPer, BEDPer, CESSPer, CHARPer, INVSNO As Integer
Dim errflg, CHFLG, CESSFLG, DUTYFLG, TAXFLG As Boolean
Dim NettRExR, NettR, ExR, PackNo, invamt, DBED, DAED, Charity, cess, Bed, Aed, Tax, SurCharge, Insur, Rndoff, Assval, TotAmt As Double
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If adoPrimaryRS.RecordCount > 0 Then
    If Not (adoPrimaryRS.BOF Or adoPrimaryRS.EOF) Then
        
'        If IsNull(adoPrimaryRS(1)) = False Then
'            TXTFIELDS(1).Text = Mid$(adoPrimaryRS(1), 2, 8)
'        End If
'
'        If adoPrimaryRS("pay_mode") = "D" Then
'            Combo1(0).Text = "D-Direct"
'        ElseIf adoPrimaryRS("pay_mode") = "A" Then
'            Combo1(0).Text = "A-Demand Acceptence"
'        ElseIf adoPrimaryRS("pay_mode") = "P" Then
'            Combo1(0).Text = "P-Demand Payment"
'        End If
'        If adoPrimaryRS!LESS_DUTY = "Y" Then
'            chk_duty.value = 1
'        Else
'            chk_duty.value = 0
'        End If
        
        
        MaskEdBox1(0).Text = IIf(IsNull(adoPrimaryRS("recptdt")), "__/__/____", Format(adoPrimaryRS("recptdt"), "dd/mm/yyyy"))
        'MaskEdBox1(2).Text = IIf(IsNull(adoPrimaryRS("del_date")), "__/__/____", Format(adoPrimaryRS("del_date"), "dd/mm/yyyy"))
        'MaskEdBox1(3).Text = IIf(IsNull(adoPrimaryRS("lrdate")), "__/__/____", Format(adoPrimaryRS("lrdate"), "dd/mm/yyyy"))
    End If
    End If
End Sub

Private Sub BUTTON_Click(Index As Integer)
    Select Case Index
        Case 0  'Addition
            Opt = "add"
            If Record_Exists("ig_scraptype where divcode='" & Divcode & "'", "Please Define the Scrap type") = False Then Exit Sub
            Set adoPrimaryRS = New Recordset
            'adoPrimaryRS.Open "select divcode,invono,invdt,party_code,party_name,pay_mode,del_date,credit_day,bank,carr_code,lr_number,lrdate,cons_add1,cons_add2,cons_add3,cons_add4,prep_time,rem_time,matl_value,bed_amt,aed_amt,tax,sc_amt,totalamt,vehicleno,EDU_CESSAMT,less_duty,Cess_amt,ITAMT,ITSCAMT,DESPATCH_TO,inv_type,cex_inv_type,cex_inv_no,roundoff from ig_WRECHD where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            
            adoPrimaryRS.Open "select divcode,tc,recptno,recptdt,depcode from ig_wrechd where divcode = '" & Divcode & "' and  1=2", DB, adOpenStatic, adLockBatchOptimistic
            
            Set ADOSECONDARYRS = New Recordset
            'adoSecondaryRs.Open "select divcode,invono,prod_code,prod_desc,rate,qty,amount,bed_per,bed_amt,aed_per,aed_amt,st_per,st_amt,sc_per,sc_amt,IT_PER,IT_AMT,ITSC_PER,ITSC_AMT,totalamt,INVSNO,EDU_CESSPER,EDU_CESSAMT,Cess_per,Cess_amt,inv_type from ig_winvdt where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            
            ADOSECONDARYRS.Open "select divcode,tc,recptno,recptdt,sno,scrtyp,scrdesc,uom,qty from ig_wrecdt where divcode = '" & Divcode & "' and 1=2", DB, adOpenStatic, adLockBatchOptimistic
            adoPrimaryRS.AddNew
            ADOSECONDARYRS.AddNew
            Set grdDataGrid.DataSource = ADOSECONDARYRS

            Call bindcontls
            Call ENABLCONTLS
            Call gridalign
            
            grdDataGrid.EditActive = True
            grdDataGrid.AllowAddNew = True
            grdDataGrid.AllowUpdate = True
            
            Call adddelmod(BUTTON)
            txtfields(1).Locked = False
            txtfields(0).Locked = True
            MaskEdBox1(0).Text = Format(pdate, "dd/mm/yyyy")
            SSTab1.Tab = 0

            If Record_Exists("ig_invtype where divcode='" & Divcode & "'", "Please Define Invoice Type") = False Then
                Call BUTTON_Click(10)
                Exit Sub
            End If
            
            stbar.Panels(2).Text = "Select the Receipt From Listing"
            
'            LookUp.CLEAR = True
'            LookUp.query = "select inv_type""InoviceType"",Description from ig_invtype where divcode='" & divcode & "' and DESCRIPTIoN  like '%SCRAP%' "
'            LookUp.DefCol = "Description"
'            LookUp.ALIGN = "1500,4500"
'            LookUp.Caption = "Invoice Type Listing"
'            LookUp.Show vbModal
            
        
              Set Rs = New Recordset
              Rs.Open "Select ISNULL(max(RECPTNO),0) from ig_WRECHD where divcode='" & Divcode & "' and RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'", DB
              
              txtfields(2).Text = ""

              docno = Rs(0) + 1
              txtfields(0).Text = docno
                
              txtfields(1).SetFocus
              txtFields_Validate 1, False
'
'            If LookUp.Cancel = False Then
'                  TXTFIELDS(5).Text = LookUp.Fields(0)
'                  DOCNOGRP = 0
'                  divgrp = ""
'                  Set rsg = New Recordset
'                  rsg.Open "SELECT DocNoGrp,ISNULL(DIVGRP,'')DIVGRP from ig_doccontrol where DOC_REF='" & TXTFIELDS(5).Text & "' AND  doc_type='I' and divcode = '" & divcode & "' AND YEAR_NO='" & YearNo & "'", DB, adOpenStatic
'                  If rsg.RecordCount > 0 Then
'                      DOCNOGRP = rsg("DOCNOGRP")
'                      divgrp = rsg("DIVGRP")
'                  End If
'                  Set Rs = New Recordset
'                  Rs.Open "Select ISNULL(max(LAST_NO),0) from ig_doccontrol where divcode='" & divcode & "' and  DOC_TYPE='I'  AND DOCNOGRP=" & DOCNOGRP & " AND YEAR_NO='" & Right(Year(yfdate), 2) & "'", DB
'
'                  DocNo = YearNo & Padl(CStr(Rs(0) + 1), 6, "0")
'                  TXTFIELDS(1).Text = DocNo
'
'                  Set rsgg = New Recordset
'                  rsgg.Open "SELECT isnull(CEX_LASTNO,0)""CEX_LASTNO"",ISNULL(CEXNOGRP,0)""CEXNOGRP"",isnull(divgrp,'')divgrp FROM IG_DOCCONTROL WHERE DOC_REF='" & TXTFIELDS(5).Text & "' AND DOC_TYPE='I' AND DIVCODE='" & divcode & "' AND YEAR_NO='" & Right(yfdate, 2) & "'", DB, adOpenStatic
'
'                  If rsgg.RecordCount > 0 Then
'                      If rsgg(1) = 0 Then
'                            TXTFIELDS(9).Text = TXTFIELDS(5).Text
'                            TXTFIELDS(8).Text = TXTFIELDS(1).Text
'                      Else
'                            TXTFIELDS(9).Text = TXTFIELDS(5).Text
'                            DOCNOGRP = YearNo & Padl(CStr(rsgg(0) + 1), 6, "0")
'                            TXTFIELDS(8).Text = DOCNOGRP
'                      End If
'                  Else
'                      TXTFIELDS(9).Text = TXTFIELDS(5).Text
'                      TXTFIELDS(8).Text = TXTFIELDS(1).Text
'                  End If
'                  LookUp.CLEAR = True
'                  MaskEdBox1(0).SetFocus
'            Else
'                   Call BUTTON_Click(10)
'                   Exit Sub
'            End If
            
            
            Exit Sub
            
            
            
    Case 1  'modification
            If Record_Exists("IG_WRECHD  where divcode ='" & Divcode & "' and RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'") = False Then Exit Sub
            Opt = "mod"


              LookUp.clear = True
              LookUp.query = "SELECT [RECPTNO]""RECPTNO"",RECPTDT""Date"",Depname""Dept. Name"" from ig_WRECHD a Inner join in_dep b on a.divcode = b.divcode  and a.depcode = b.depcode where A.DIVCODE='" & Divcode & "' and a.RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'"
              LookUp.DefCol = "RECPTNO"
              LookUp.ALIGN = "1000,1500,1500"
              LookUp.Caption = "Receipt Detail Listing"
              LookUp.Show vbModal

              If LookUp.Cancel = False Then
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
                    Exit Sub
              Else
                    Call BUTTON_Click(10)
                    Exit Sub
              End If
'
    Case 2  'deletion
            If Record_Exists("IG_WRECHD  where divcode ='" & Divcode & "' and RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'") = False Then Exit Sub
            Opt = "del"
              
              LookUp.clear = True
              LookUp.query = "SELECT [RECPTNO]""RECPTNO"",RECPTDT""Date"",Depname""Dept. Name"" from ig_WRECHD a Inner join in_dep b on a.divcode = b.divcode  and a.depcode = b.depcode where A.DIVCODE='" & Divcode & "' and a.RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'"
              LookUp.DefCol = "RECPTNO"
              LookUp.ALIGN = "1000,1500,1500"
              LookUp.Caption = "Receipt Detail Listing"
              LookUp.Show vbModal

              If LookUp.Cancel = False Then
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
                    Exit Sub
              Else
                    Call BUTTON_Click(10)
                    Exit Sub
              End If



   Case 4  'Find
            If Record_Exists("IG_WRECHD  where divcode ='" & Divcode & "' and RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'") = False Then Exit Sub
            Opt = "find"
              LookUp.clear = True
              LookUp.query = "SELECT [RECPTNO]""RECPTNO"",RECPTDT""Date"",Depname""Dept. Name"" from ig_WRECHD a Inner join in_dep b on a.divcode = b.divcode  and a.depcode = b.depcode where A.DIVCODE='" & Divcode & "' and a.RECPTDT between '" & Format(yfdate, "yyyy-MM-dd") & "' and '" & Format(yldate, "yyyy-MM-dd") & "'"
              LookUp.DefCol = "RECPTNO"
              LookUp.ALIGN = "1000,1500,1500"
              LookUp.Caption = "Receipt Detail Listing"
              LookUp.Show vbModal

              If LookUp.Cancel = False Then
                    Call moddel(LookUp.Fields(1), LookUp.Fields(2), LookUp.Fields(0))
                    LookUp.clear = True
                    Exit Sub
              Else
                    Call BUTTON_Click(10)
                    Exit Sub
              End If

            
   Case 5
       'First
       desc.Caption = "Query"
        On Error GoTo GoFirstError
        adoPrimaryRS.MoveFirst
        stbar.Panels(2).Text = "First Record"
        Call FIR(BUTTON)
        Exit Sub
        Call disablcontls

GoFirstError:
        If err = 3021 Then
            MsgBox " No Records Found", vbInformation, head
        End If

Case 6
        'Next
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoNextError
        If Not adoPrimaryRS.EOF Then
            adoPrimaryRS.MoveNext
            stbar.Panels(2).Text = "Record  " & adoPrimaryRS.AbsolutePosition & " of " & adoPrimaryRS.RecordCount
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
        End If
      If adoPrimaryRS.EOF And adoPrimaryRS.RecordCount > 0 Then
            Beep
            BUTTON(6).Enabled = False
            BUTTON(8).Enabled = False
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            Call NEX(BUTTON)
            adoPrimaryRS.MoveLast
            stbar.Panels(2).Text = "Last Record"
       End If
      Exit Sub
GoNextError:
        If err = 3021 Then
            MsgBox " No Records Found", vbCritical, head
        End If

Case 7
        'Previous
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoPrevError
        If Not adoPrimaryRS.BOF Then
            adoPrimaryRS.MovePrevious
            stbar.Panels(2).Text = "Record  " & adoPrimaryRS.AbsolutePosition & " of " & adoPrimaryRS.RecordCount
            BUTTON(5).Enabled = True
            BUTTON(7).Enabled = True
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
        End If

        If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
            Beep
            BUTTON(5).Enabled = False
            BUTTON(7).Enabled = False
            BUTTON(6).Enabled = True
            BUTTON(8).Enabled = True
            adoPrimaryRS.MoveFirst
            stbar.Panels(2).Text = "First Record"
        End If
        Exit Sub
GoPrevError:
        If err = 3021 Then
            MsgBox " No Records Found", vbCritical, head
        End If
Case 8
        desc.Caption = "Query"
        Call disablcontls
        On Error GoTo GoLastError
        adoPrimaryRS.MoveLast
        stbar.Panels(2).Text = "Last Record"
        Call las(BUTTON)
        Exit Sub
GoLastError:
        If err = 3021 Then
            MsgBox " No Records Found", vbInformation, head
        End If
    Case 9
        On Error Resume Next
        Dim sd As String
        If Opt = "add" Then
            'adoprimaryrs("aed_amt") = Val(adoprimaryrs("aed_amt") & "")
            adoPrimaryRS(0) = Divcode
            'adoPrimaryRS(1) = CStr("S" & txtFields(1).Text)
            adoPrimaryRS(1) = 1
            
            adoPrimaryRS(2) = txtfields(0).Text
            adoPrimaryRS(3) = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
            adoPrimaryRS("Depcode") = txtfields(1).Text
                        If ADOSECONDARYRS.RecordCount > 0 Then
                SLNO = 0
                'Call INVCALC
                ADOSECONDARYRS.MoveFirst
                Do While Not ADOSECONDARYRS.EOF
                If Val(IIf(IsNull(ADOSECONDARYRS(8)), "0", ADOSECONDARYRS(8))) = 0 Or Trim(IIf(IsNull(ADOSECONDARYRS(5)), "", ADOSECONDARYRS(5))) = "" Or Trim(IIf(IsNull(ADOSECONDARYRS(7)), "", ADOSECONDARYRS(7))) = "" Then
                        ADOSECONDARYRS.Delete
                End If
                ' adoSecondaryRs(5).value = GrdDatagrid.Columns(5).Text
                ' adoSecondaryRs(6).value = GrdDatagrid.Columns(6).Text
                ' adoSecondaryRs(7).value = GrdDatagrid.Columns(7).Text
                ' adoSecondaryRs(8).value = GrdDatagrid.Columns(8).Text
                ' adoSecondaryRS(8).value = Val(grddatagrid.Columns(7).Text)
                        
                ' End If
                    ADOSECONDARYRS.MoveNext
                Loop
                
                ADOSECONDARYRS.MoveFirst
                Do While Not ADOSECONDARYRS.EOF
                    
                        SLNO = SLNO + 1
                        ADOSECONDARYRS(0).value = Divcode
                        ADOSECONDARYRS(1).value = 1
                        ADOSECONDARYRS(2) = txtfields(0).Text
                        ADOSECONDARYRS(3) = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
                        ADOSECONDARYRS(4) = SLNO
                        ADOSECONDARYRS(5).value = grdDataGrid.Columns(5).Text
                        ADOSECONDARYRS(6).value = grdDataGrid.Columns(6).Text
                        ADOSECONDARYRS(7).value = grdDataGrid.Columns(7).Text
                        ADOSECONDARYRS(8).value = Val(grdDataGrid.Columns(8).Text)
                        'adoSecondaryRS(8).value = Val(grddatagrid.Columns(7).Text)
                    'End If
                    ADOSECONDARYRS.MoveNext
                Loop
            End If
            
            

'            adoSecondaryRS.MoveFirst
'            Do While Not adoSecondaryRS.EOF
'                sd = IIf(IsNull(adoSecondaryRS(3)), "", adoSecondaryRS(3))
'                If sd = "" Then
'                    adoSecondaryRS.Delete
'                End If
'                adoSecondaryRS.MoveNext
'            Loop
            
            
            
            DB.BeginTrans
            adoPrimaryRS.UpdateBatch adAffectAllChapters
            ADOSECONDARYRS.UpdateBatch adAffectAllChapters

            ''ig_doccontrol
            DocNoGrp = 0
            CEXNOGRP = 0
            divgrp = ""
            



            DB.CommitTrans


            MsgBox ("Records Saved Successfully"), vbInformation, head
            Opt = " "
            Call QUERY_MODE
        End If



'        If Opt = "mod" Then
'            db.BeginTrans
'            Call INVCALC
'            adoprimaryrs("matl_value") = Val(TXTFIELDS(40).Text)
'            adoprimaryrs("bed_amt") = Val(TXTFIELDS(43).Text)
'            adoprimaryrs("tax") = Val(TXTFIELDS(44).Text)
'            adoprimaryrs("sc_amt") = Val(TXTFIELDS(45).Text)
'            adoprimaryrs("totalamt") = Val(TXTFIELDS(47).Text)
'            adoprimaryrs("edu_cessamt") = Val(TXTFIELDS(0).Text)
'            adoprimaryrs("cess_amt") = Val(TXTFIELDS(2).Text)
'            adoprimaryrs("ITamt") = Val(TXTFIELDS(3).Text)
'            adoprimaryrs("ITSCamt") = Val(TXTFIELDS(4).Text)
'
'            If chk_duty.value = 1 Then
'                adoprimaryrs!LESS_DUTY = "Y"
'            Else
'                adoprimaryrs!LESS_DUTY = "N"
'            End If
'            adoprimaryrs.UpdateBatch adAffectAllChapters
'            adoSecondaryRS.UpdateBatch adAffectAllChapters
'            db.CommitTrans
'            MsgBox ("Records Modified"), vbInformation, head
'            Call BUTTON_Click(10)
'            Opt = " "
'            Call Query_mode
'        End If
        
        
        If Opt = "del" Then
            I = MsgBox("Are you Sure Delete?", vbCritical + vbYesNo, head)
            If I = vbYes Then
                ADOSECONDARYRS.MoveFirst
                Dim mdel As Boolean
                mdel = True
                Do While Not ADOSECONDARYRS.EOF
                    Set Rs = New Recordset
                      Rs.Open "Exec sp_ScrapStock  '" & Divcode & "' , '" & ADOSECONDARYRS(5) & "'", DB, adOpenStatic
                  
                     'SELECT  scrtype, sum(rec)AS Recqty ,sum(isu) as Issueqty, sum(rec -isu )AS closeqty
                     If Not Rs.EOF Then
                        If Rs!Recqty - Rs!issueqty - ADOSECONDARYRS(8) < 0 Then
                            mdel = False
                            Exit Do
                        End If
                     End If
                     ADOSECONDARYRS.MoveNext
                Loop
                If mdel = True Then
                     DB.BeginTrans
                    DB.Execute ("delete from ig_wrecdt where divcode='" & Divcode & "' and recptno = '" & txtfields(0).Text & "' and recptdt = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'")
                    DB.Execute ("delete from ig_wrechd where divcode='" & Divcode & "' and recptno = '" & txtfields(0).Text & "' and recptdt = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'")
                    DB.CommitTrans
                    MsgBox ("Records Deleted"), vbInformation, head
                Else
                    MsgBox "Already Sales Issued ", vbCritical, head
                End If
            End If
            Call BUTTON_Click(10)
            Opt = " "
            Call QUERY_MODE
        End If
    Case 10
        Opt = " "
        Call QUERY_MODE
'        Frame6.Visible = False
    Case 11
        Unload Me
        
        
'    Case 12
'            Screen.MousePointer = 11
'            INVOICEPRN.DataCombo1.Text = TXTFIELDS(1).Text
'            Screen.MousePointer = 0
'    Case 13
'                Set rs3 = New Recordset
'                rs3.Open "select * from pp_divmas", DB, adOpenDynamic, adLockOptimistic
'                CrystalReport1.ReportFileName = "C:\kalsofte\Report\SALES\ScrapINVOICE.rpt"
'                'CrystalReport1.Formulas(0) = "divname='" & rs3(1).Value & "'"
'                'CrystalReport1.Formulas(1) = "GRANDVALUE='" & Num_To_Word(Val(txtFields(47).Text)) & "'"
'                'CrystalReport1.ParameterFields(0) = "@DIVCODE;" & divcode & ""
'                'CrystalReport1.ParameterFields(1) = "@INV_TYPE;" & txtFields(5).Text & ""
'                'CrystalReport1.ParameterFields(2) = "@INV_NO;" & txtFields(1).Text & ""
'                CrystalReport1.SelectionFormula = "{IG_WRECHD.Invono}='" & TXTFIELDS(1).Text & "' and {IG_WRECHD.Inv_Type}='" & TXTFIELDS(5).Text & "'"
'                CrystalReport1.WindowState = crptMaximized
'                CrystalReport1.WindowShowPrintSetupBtn = True
'                CrystalReport1.WindowShowPrintBtn = True
'                SendKeys "{Enter}"
'                CrystalReport1.Action = 1
'                CrystalReport1.PrinterCopies = 1
    End Select
End Sub

Private Sub BUTTON_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)


    If KeyCode = vbKeyA And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        ''Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
        Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
      ''Call BUTTON_Click(13)
    End If
End Sub

Private Sub DTPicker1_CloseUp(Index As Integer)
Select Case Index
        Case 0
            MaskEdBox1(0).Text = DTPicker1(0).value
        Case 2
            MaskEdBox1(2).Text = DTPicker1(2).value
        Case 3
            MaskEdBox1(3).Text = DTPicker1(3).value
    End Select
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
On Error GoTo Form_KeyDown_Error
    If KeyCode = vbKeyA And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        ''Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
        Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
      ''Call BUTTON_Click(13)
    End If


Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form Invoice", vbInformation, head
   
End Sub

Private Sub Form_Load()
    Opt = "qry"
    B = 0
    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open "PROVIDER=MSDataShape;" & connectstring
    'db.Open connectstring
    desc.Caption = "Query"
    DATLAB.Caption = Date
    stbar.Panels(1).Text = head
    'TXTFIELDS(47).FontBold = True
    DTPicker1(0).value = pdate
    'DTPicker1(1).Value = pdate
    'DTPicker1(2).value = pdate
    Call QUERY_MODE
    SSTab1.Tab = 0
    
    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Add (Ctrl M)"
    BUTTON(2).ToolTipText = "Add (Ctrl D)"
''    BUTTON(3).ToolTipText = "Add (Ctrl L)"
    BUTTON(4).ToolTipText = "Add (Ctrl F)"
    BUTTON(5).ToolTipText = "Add (Ctrl Left)"
    BUTTON(6).ToolTipText = "Add (Ctrl Down)"
    BUTTON(7).ToolTipText = "Add (Ctrl Up)"
    BUTTON(8).ToolTipText = "Add (Ctrl Right)"
    BUTTON(9).ToolTipText = "Add (Ctrl S)"
    BUTTON(10).ToolTipText = "Add (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Add (Ctrl Q)"
    'BUTTON(12).ToolTipText = "Add (Ctrl P)"
  ''  BUTTON(13).ToolTipText = "Add (Ctrl Y)"

End Sub

Public Sub QUERY_MODE()
    If Opt = " " Or Opt = "qry" Then
        Set adoPrimaryRS = New Recordset
        'adoPrimaryRS.Open "SHAPE {select divcode,invono,invdt,party_code,party_name,pay_mode,del_date,credit_day,bank,carr_code,lr_number,lrdate,cons_add1,cons_add2,cons_add3,cons_add4,prep_time,rem_time,matl_value,bed_amt,aed_amt,tax,sc_amt,totalamt,vehicleno,EDU_CESSAMT,less_duty,cess_amt,ITAMT,ITSCAMT,DESPATCH_TO,inv_type,cex_inv_type,cex_inv_no,roundoff from ig_WRECHD where divcode='" & divcode & "' order by invono} AS ParentCMD APPEND " & _
                "({select divcode,invono,prod_code,prod_desc,rate,qty,amount,bed_per,bed_amt,aed_per,aed_amt,st_per,st_amt,sc_per,sc_amt,IT_PER,IT_AMT,ITSC_PER,ITSC_AMT,totalamt,INVSNO,EDU_CESSPER,EDU_CESSAMT,Cess_per,Cess_amt,inv_type from ig_winvdt where divcode='" & divcode & "' order by invono} AS ChildCMD  RELATE 'DIVCODE' TO 'DIVCODE','invono' TO 'invono') AS ChildCMD ", DB, adOpenStatic, adLockBatchOptimistic
                
                
                
        adoPrimaryRS.Open "SHAPE {select divcode,TC,recptno,recptdt,depcode from ig_wrechd where divcode='" & Divcode & "'  and recptdt between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' order by recptno asc} AS ParentCMD APPEND " & _
                "({select divcode,tc,recptno,recptdt,sno,scrtyp,scrdesc,uom,qty from ig_wrecdt where divcode='" & Divcode & "' order by recptno} AS ChildCMD  RELATE 'DIVCODE' TO 'DIVCODE','recptno' TO 'recptno','recptdt' TO 'recptdt') AS ChildCMD ", DB, adOpenStatic, adLockBatchOptimistic
                
        If adoPrimaryRS.RecordCount > 0 Then
        Else
            MsgBox ("No Records Found"), vbInformation, head
'            TXTFIELDS(40).Text = "" 'ass.value
'            TXTFIELDS(43).Text = "" 'bed
'            TXTFIELDS(45).Text = "" 'tax
'            TXTFIELDS(46).Text = "" 'surcharge
'            TXTFIELDS(47).Text = "" 'Invoice
'            TXTFIELDS(0).Text = "" 'EDU CESS
'            Set grddatagrid.DataSource = Nothing
            Call NEWFORM(BUTTON, 1)
            Exit Sub
        End If
        
        If adoPrimaryRS.RecordCount > 0 Then
            adoPrimaryRS.MoveLast
            Set ADOSECONDARYRS = New Recordset
            Set ADOSECONDARYRS.DataSource = adoPrimaryRS("ChildCMD").UnderlyingValue
            If ADOSECONDARYRS.RecordCount > 0 Then
                Set grdDataGrid.DataSource = ADOSECONDARYRS.DataSource
            End If
            
          
          
            
            Call ENABLCONTLS
            Call gridalign
            Call NEWFORM(BUTTON, 1)
            Call disablcontls
            grdDataGrid.AllowAddNew = False
            grdDataGrid.AllowUpdate = False
        End If
        Call bindcontls
        
          Set Rsrec = New Recordset
          Rsrec.Open "select * from in_dep where divcode='" & Divcode & "' and depcode='" & Trim(txtfields(1).Text) & "'", DB, adOpenStatic
          
          If Rsrec.RecordCount > 0 Then
            txtfields(2).Text = Rsrec("depname").value
          End If
          
        
    End If
End Sub
Public Sub bindcontls()
On Error Resume Next
Dim c As Control
For Each c In Me.Controls
 If TypeOf c Is TextBox Then
    Set c.DataSource = adoPrimaryRS
 End If
Next
End Sub

Public Sub disablcontls()
    Dim c As Control
    For Each c In Me.Controls
     If TypeOf c Is TextBox Or TypeOf c Is ComboBox Then c.Locked = True
    Next
End Sub
Public Sub ENABLCONTLS()
    Dim c As Control
    For Each c In Me.Controls
     If TypeOf c Is TextBox Or TypeOf c Is ComboBox Then c.Locked = False
    Next
    'For i = 6 To 28
    'txtFields(i).Locked = True
    'Next
    'TXTFIELDS(30).Locked = False
End Sub


Public Sub gridalign()
    On Error Resume Next
With grdDataGrid
    .Columns(0).Visible = False
    .Columns(1).Visible = False
    .Columns(2).Visible = False
    .Columns(3).Visible = False
    .Columns(4).Visible = False
    
    '.Columns(9).Visible = False
    '.Columns(10).Visible = False
    '.Columns(25).Visible = False
    
    .Columns(5).Caption = "Scrap Code"
    .Columns(5).Width = 1500
    
    .Columns(6).Caption = "Scrap Name"
    .Columns(6).Width = 2000
    
    
    .Columns(7).Caption = " Uom"
    .Columns(7).Width = 800  'rate
    '.Columns(6).NumberFormat = "#0.00"
    
    .Columns(8).Caption = "Qty."
    .Columns(8).Width = 800  'qty
    .Columns(8).NumberFormat = "#0.000"
    
'    .Columns(6).Caption = "Amt"
'    .Columns(6).Width = 800  'amount
'    .Columns(6).NumberFormat = "#0.00"
'
'    .Columns(7).Caption = "Bed %"
'    .Columns(7).Width = 675.2126   'bed %
'    .Columns(7).NumberFormat = "#0.00"
'
'    .Columns(8).Caption = "Bed Amt"
'    .Columns(8).Width = 800  'bed amt
'    .Columns(8).NumberFormat = "#0.00"
'
'    .Columns(11).Caption = "St %"
'    .Columns(11).Width = 500  'St %
'    .Columns(11).NumberFormat = "#0.00"
'
'    .Columns(12).Caption = "St Amt."
'    .Columns(12).Width = 800  'St_amt
'    .Columns(12).NumberFormat = "#0.00"
'
'    .Columns(13).Caption = "SC %"
'    .Columns(13).Width = 800  'Totalamt
'    .Columns(13).NumberFormat = "#0.00"
'
'    .Columns(14).Caption = "SC Amt."
'    .Columns(14).Width = 800  'sc amt
'    .Columns(14).NumberFormat = "#0.00"
'
'    .Columns(15).Caption = "IT %."
'    .Columns(15).Width = 800  'incometax %
'    .Columns(15).NumberFormat = "#0.000"
'
'    .Columns(16).Caption = "IT Amt."
'    .Columns(16).Width = 800  'incometax amt
'    .Columns(16).NumberFormat = "#0.00"
'
'    .Columns(17).Caption = "ITSC %."
'    .Columns(17).Width = 800  'incometax surcharge
'    .Columns(17).NumberFormat = "#0.00"
'
'
'    .Columns(18).Caption = "ITSC Amt."
'    .Columns(18).Width = 800  'sc amt
'    .Columns(18).NumberFormat = "#0.00"
'
'
'    .Columns(19).Caption = "Total"
'    .Columns(19).Width = 800  'Total amt
'    .Columns(19).NumberFormat = "#0.00"
'    .Columns(20).Visible = False
'    .Columns(21).Width = 1800
'    .Columns(22).Width = 1800
End With

End Sub

Private Sub grddatagrid_AfterColUpdate(ByVal ColIndex As Integer)

Dim row As Integer

    If Opt = "add" Or Opt = "mod" Then
    'If (grddatagrid.COL = 15) Or (grddatagrid.COL = 4) Or (grddatagrid.COL = 5) Or (grddatagrid.COL = 7) Or (grddatagrid.COL = 12) Or (grddatagrid.COL = 11) Then Call INVCALC
    
    If grdDataGrid.Col = 8 And (ADOSECONDARYRS.RecordCount = ADOSECONDARYRS.AbsolutePosition) And grdDataGrid.Columns(8).Text <> "" Then
        If Opt = "add" Then
            ADOSECONDARYRS.AddNew
            grdDataGrid.Col = 4
            grdDataGrid.SetFocus
        End If
    End If
    
    End If
    
'        tot = 0
'        row = grdDataGrid.row
'        'assesable value
'        If grdDataGrid.COL = 5 Then
'            If ((Val(grdDataGrid.Columns(4).Text) <> 0) And (Val(grdDataGrid.Columns(5).Text) <> 0)) Then
'                grdDataGrid.Columns(6).Text = Round((Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text)), 2)
'                txtFields(40).Text = Val(txtFields(40).Text) + Round((Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text)), 2)
'                grdDataGrid.row = adoSecondaryRS.RecordCount - 1
'                grdDataGrid.COL = 6
'                grdDataGrid.SetFocus
'                Exit Sub
'            End If
'        End If
'
'        'BED
'        If grdDataGrid.COL = 7 Then
'            If ((Val(grdDataGrid.Columns(6).Text) <> 0) And (Val(grdDataGrid.Columns(7).Text) <> 0)) Then
'                grdDataGrid.Columns(8).Text = Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(7).Text) / 100), 2)
'                txtFields(43).Text = Val(txtFields(43).Text) + Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(7).Text) / 100), 2)
'                grdDataGrid.row = adoSecondaryRS.RecordCount - 1
'                grdDataGrid.COL = 9
'                grdDataGrid.SetFocus
'            End If
'        End If
'
'        If grdDataGrid.COL = 9 Then
'            grdDataGrid.Columns(10).Text = Round((Val(grdDataGrid.Columns(8).Text) * Val(grdDataGrid.Columns(9).Text) / 100), 2)
'            'txtfields(44).Text = Val(txtfields(44).Text) + Val(grddatagrid.Columns(10).Text)
'            grdDataGrid.row = adoSecondaryRS.RecordCount - 1
'            grdDataGrid.COL = 11
'            grdDataGrid.SetFocus
'        End If
'
'        'Sales tax
'
'            If ((Val(grdDataGrid.Columns(6).Text) <> 0) And (Val(grdDataGrid.Columns(11).Text) <> 0)) Then
'                grdDataGrid.Columns(12).Text = Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(11).Text) / 100), 2)
'                txtFields(44).Text = Val(txtFields(44).Text) + Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(11).Text) / 100), 2)
'                'txtfields(45).Text = Val(txtfields(45).Text) + Val(grddatagrid.Columns(12).Text)
'                grdDataGrid.row = adoSecondaryRS.RecordCount - 1
'                grdDataGrid.COL = 13
'                grdDataGrid.SetFocus
'            End If
'        End If
'
''        'surcharge tax and total amount
'        If grdDataGrid.COL = 13 Then
'            If ((Val(grdDataGrid.Columns(12).Text) <> 0) And (Val(grdDataGrid.Columns(13).Text) <> 0)) Then
'                grdDataGrid.Columns(14).Text = Round((Val(grdDataGrid.Columns(12).Text) * Val(grdDataGrid.Columns(13).Text) / 100), 2)
'                grdDataGrid.Columns(15).Text = Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(10).Text) + Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text)
'                txtFields(45).Text = Val(txtFields(45).Text) + Round((Val(grdDataGrid.Columns(12).Text) * Val(grdDataGrid.Columns(13).Text) / 100), 2)
'                txtFields(47).Text = Val(txtFields(47).Text) + Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(10).Text) + Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text)
'            If (adoSecondaryRS.AbsolutePosition = adoSecondaryRS.RecordCount) And grdDataGrid.COL = 15 And grdDataGrid.Columns(15).Text <> "" Then
'                If Opt = "add" Then
'                    adoSecondaryRS.AddNew
'                    grdDataGrid.COL = 3
'                    grdDataGrid.SetFocus
'                End If
'            End If
'            End If
'        End If
'        'txtFields(47).Text = Val(txtFields(47).Text) + Val(GRDDATAGRID.Columns(6).Text) + Val(GRDDATAGRID.Columns(8).Text) + Val(GRDDATAGRID.Columns(10).Text) + Val(GRDDATAGRID.Columns(12).Text) + Val(GRDDATAGRID.Columns(14).Text)
'
'
'        If Opt = "add" Or Opt = "mod" Then
'            txtFields(40).Text = 0
'            txtFields(43).Text = 0
'            txtFields(44).Text = 0
'            txtFields(45).Text = 0
'            txtFields(46).Text = 0
'            txtFields(47).Text = 0
'            adoSecondaryRS.MoveFirst
'
'            Do While Not adoSecondaryRS.EOF
'                If Not IsNull(adoSecondaryRS(6)) = True Then
'                    If (Val(adoSecondaryRS(6).Value) <> 0) Or (IsNull(adoSecondaryRS(6)) = False) Then
'                        'ass.value
'                        txtFields(40).Text = Val(txtFields(40).Text) + Round((Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text)), 2)
'                        'bed
'                        txtFields(43).Text = Val(txtFields(43).Text) + Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(7).Text) / 100), 2)
'                        'tax
'                        txtFields(44).Text = Val(txtFields(44).Text) + Round((Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(11).Text) / 100), 2)
'                        'surcharge
'                        txtFields(45).Text = Val(txtFields(45).Text) + Round((Val(grdDataGrid.Columns(12).Text) * Val(grdDataGrid.Columns(13).Text) / 100), 2)
'                        'Invoice Amt
'                        txtFields(47).Text = Val(txtFields(47).Text) + Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(10).Text) + Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text)
'                    End If
'                End If
'            adoSecondaryRS.MoveNext
'            Loop
'        End If
'        grdDataGrid.row = row
'    'End If
End Sub

Private Sub grddatagrid_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyA And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        ''Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
        Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
      ''Call BUTTON_Click(13)
    End If

'    If grddatagrid.Col = 7 And (adoSecondaryRS.RecordCount = adoSecondaryRS.AbsolutePosition) And grddatagrid.Columns(7).Text <> "" Then
'        If Opt = "add" Then
'            adoSecondaryRS.AddNew
'            grddatagrid.Col = 4
'            grddatagrid.SetFocus
'        End If
'    End If
    
    
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
    If Not KeyAscii = 9 Then
        Call ToUpCase(grdDataGrid, KeyAscii)
    End If
End Sub

Private Sub grdDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error Resume Next

If Opt = "add" Then

    Select Case LastCol
        Case 5
        
            Set Rs = New Recordset
            Rs.Open "Select scrdesc from ig_scraptype where divcode='" & Divcode & "' and scrdesc='" & grdDataGrid.Columns(-1).Text & "'", DB, adOpenStatic
            
            If Rs.RecordCount = 0 Then
            
                    LookUp.clear = True
                    'LookUp.query = "select a.scrtyp""Code"",b.scrdesc""Description"" from ig_scrapRATE A,IG_SCRAPTYPE B where A.DIVCODE=B.DIVCODE AND A.SCRTYP=B.SCRTYP AND A.divcode='" & divcode & "' and left(a.from_yearmon,4) between " & Format(Year(yfdate), "0000") & " and " & Format(Year(yldate), "0000") & " and right(a.from_yearmon,2)>= " & Format(Month(yfdate), "00") & " and left(a.to_yearmon,4) between " & Format(Year(yfdate), "0000") & " and " & Format(Year(yldate), "0000")
                    
                    LookUp.query = "select scrtyp""Code"",scrdesc""Description"",uom from IG_SCRAPTYPE where divcode='" & Divcode & "'"
                    
                    LookUp.DefCol = "Description"
                    LookUp.ALIGN = "1500,4500"
                    LookUp.Caption = "Scrap Detail Listing"
                    LookUp.Show vbModal
                    
                    If LookUp.Cancel = False Then
                            grdDataGrid.Columns(5).Text = LookUp.Fields(0)
                            grdDataGrid.Columns(6).Text = LookUp.Fields(1)
                            grdDataGrid.Columns(7).Text = LookUp.Fields(2)
                            
'                            Set rs = New Recordset
'                            rs.Open "select isnull(rate,0) AS RATE,isnull(st_per,0) st_per ,isnull(sc_per,0) sc_per,isnull(IT_PER,0) AS IT_PER,isnull(ITSC_PER,0) AS ITSC_PER,isnull(BED_PER,0) AS BED_PER,isnull(edu_cessper,0)edu_cessper,isnull(cess_per,0) as cess_per from ig_scrapRATE a WHERE A.scrtyp='" & LookUp.Fields(0) & "' and divcode='" & divcode & "' and " & Format(MaskEdBox1(0).Text, "yyyymm") & "  between from_yearmon and to_yearmon ", db, adOpenStatic
                            
                     
                            
'                            If Not rs.EOF Then
'                                grddatagrid.Columns(4).Text = rs("RATE")
'                                grddatagrid.Columns(7).Text = rs("BED_PER")
'                                grddatagrid.Columns(11).Text = rs("st_per")
'                                grddatagrid.Columns(13).Text = rs("sc_per")
'                                grddatagrid.Columns(15).Text = rs("IT_PER")
'                                grddatagrid.Columns(17).Text = rs("ITSC_PER")
'                                grddatagrid.Columns(21).Text = rs("EDU_CESSPER")
'                                grddatagrid.Columns(23).Text = rs("CESS_PER")
'                            End If
                            
                            
                           'grddatagrid.Col = 8
                            grdDataGrid.SetFocus
                            SendKeys "{tab}"
                            SendKeys "{tab}"
                    Else
                            grdDataGrid.Col = 4 '2
                            grdDataGrid.SetFocus
                            Exit Sub
                    End If
               
            End If
                
    Case 6
            grdDataGrid.Columns(6).Text = LookUp.Fields(1)
    Case 8

    If grdDataGrid.Col = 8 And (ADOSECONDARYRS.RecordCount = ADOSECONDARYRS.AbsolutePosition) And grdDataGrid.Columns(8).Text <> "" Then
        If Opt = "add" Then
            ADOSECONDARYRS.AddNew
            grdDataGrid.Col = 4
            grdDataGrid.SetFocus
        End If
    End If
            


    End Select
End If
End Sub


Private Sub lovcancel_Click()
    Frame6.Visible = False
End Sub

Private Sub lovok_Click()
'    Select Case Ksldesc1.listfield1
'        Case "a.INVONO"
'            If Opt = "mod" Or Opt = "del" Or Opt = "find" Then
'                ''Call moddel(ksldesc1.code, ksldesc1.Description)
'            End If
'        Case "AREA_CODE"
'            TXTFIELDS(13).Text = Ksldesc1.code
'            TXTFIELDS(14).Text = Ksldesc1.Description
'             SSTab1.Tab = 1
'            TXTFIELDS(29).SetFocus
'        Case "SLCODE"
'            TXTFIELDS(6).Text = Ksldesc1.code
'            TXTFIELDS(7).Text = Ksldesc1.Description
'            Combo1(0).SetFocus
'        Case "carrier_code"
'            TXTFIELDS(29).Text = Ksldesc1.code
'            TXTFIELDS(30).Text = Ksldesc1.Description
'            TXTFIELDS(34).SetFocus
'        Case "bank_code"
'            TXTFIELDS(12).Text = Ksldesc1.Description
'            bank = Ksldesc1.Description
'        Case "B.SCRDESC"
'            grddatagrid.Columns(2).Text = Ksldesc1.Description
'            grddatagrid.Columns(3).Text = Ksldesc1.code
'            Set rs = New Recordset
'            rs.Open "select isnull(rate,0) AS RATE,isnull(st_per,0) st_per ,isnull(sc_per,0) sc_per,isnull(IT_PER,0) AS IT_PER,isnull(ITSC_PER,0) AS ITSC_PER,isnull(BED_PER,0) AS BED_PER,isnull(edu_cessper,0)edu_cessper,isnull(cess_per,0) as cess_per from ig_scrapRATE a WHERE A.scrtyp='" & Ksldesc1.Description & "' and divcode='" & divcode & "' and " & Format(MaskEdBox1(0).Text, "yyyymm") & "  between from_yearmon and to_yearmon ", db, adOpenStatic
'            If Not rs.EOF Then
'                grddatagrid.Columns(4).Text = rs("RATE")
'                grddatagrid.Columns(7).Text = rs("BED_PER")
'                grddatagrid.Columns(11).Text = rs("st_per")
'                grddatagrid.Columns(13).Text = rs("sc_per")
'                grddatagrid.Columns(15).Text = rs("IT_PER")
'                grddatagrid.Columns(17).Text = rs("ITSC_PER")
'                grddatagrid.Columns(21).Text = rs("EDU_CESSPER")
'                grddatagrid.Columns(23).Text = rs("CESS_PER")
'            End If
'            grddatagrid.COL = 5
'            grddatagrid.SetFocus
'    End Select
'    Buttonframe.Enabled = True
'    Frame6.Visible = False
End Sub

Private Sub txtfields_Change(Index As Integer)
If Opt <> "add" And Opt <> "mod" Then
    If Index = 13 Then
           Set RS2 = New Recordset
           RS2.Open "select name from ig_area where area_code= '" & txtfields(13).Text & "'", DB, adOpenStatic
           If RS2.RecordCount > 0 Then
            txtfields(14).Text = RS2("name")
           Else
            txtfields(14).Text = ""
           End If
    End If
    
    If Index = 29 Then
           Set RS2 = New Recordset
           RS2.Open "select name from ig_carrier where carrier_code= '" & txtfields(29).Text & "'", DB, adOpenStatic
           If RS2.RecordCount > 0 Then
                txtfields(30).Text = RS2("name")
           Else
                txtfields(30).Text = ""
           End If
    End If
End If
End Sub

Private Sub txtfields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyA And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        ''Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
        Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
      ''Call BUTTON_Click(13)
    End If
End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
    Call ToUpCase(txtfields(Index), KeyAscii)
End Sub

Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)

 Select Case Index
    
     Case 1
            Set rs1 = New Recordset
            rs1.Open "select count(*) from IN_DEP WHERE Divcode='" & Divcode & "' and DEPCODE='" & txtfields(1).Text & "'", DB, adOpenStatic
            
            If rs1(0) > 0 Then
                Set RS2 = New Recordset
                RS2.Open "select DEPname from IN_DEP where Divcode='" & Divcode & "' and DEPCODE= '" & txtfields(1).Text & "'", DB, adOpenStatic
                txtfields(2).Text = RS2("DEPname")
                'SSTab1.Tab = 1
                'TXTFIELDS(29).SetFocus
                Exit Sub
            Else
                  LookUp.clear = True
                  'LookUp.query = "select area_code""AreaCode"",Name from ig_area"
                  
                  LookUp.query = "select DEPCODE ""DEPCODE"",DEPName from IN_DEP where Divcode='" & Divcode & "' "
                  
                  LookUp.DefCol = "DEPName"
                  LookUp.ALIGN = "1500,4500"
                  LookUp.Caption = "DEPCODE Detail Listing"
                  LookUp.Show vbModal

                  If LookUp.Cancel = False Then
                      txtfields(1).Text = LookUp.Fields(0)
                      txtfields(2).Text = LookUp.Fields(1)
                      LookUp.clear = True
                      'SSTab1.Tab = 1
                      'TXTFIELDS(29).SetFocus
                  Else
                    txtfields(1).Text = ""
                    txtfields(2).Text = ""
                    LookUp.clear = True
                    'TXTFIELDS(13).SetFocus
                    Exit Sub
                  End If

            End If

   
    
    
    
    
    
    
    
    
    
'    Case 13
'            Set rs1 = New Recordset
'            rs1.Open "select count(*) from ig_AREA WHERE area_code='" & TXTFIELDS(13).Text & "'", DB, adOpenStatic
'            If rs1(0) > 0 Then
'                Set rs2 = New Recordset
'                rs2.Open "select name from ig_area where area_code= '" & TXTFIELDS(13).Text & "'", DB, adOpenStatic
'                TXTFIELDS(14).Text = rs2("name")
'                SSTab1.Tab = 1
'                TXTFIELDS(29).SetFocus
'                Exit Sub
'            Else
'                  LookUp.CLEAR = True
'                  LookUp.query = "select area_code""AreaCode"",Name from ig_area"
'                  LookUp.DefCol = "Name"
'                  LookUp.ALIGN = "1500,4500"
'                  LookUp.Caption = "Area Detail Listing"
'                  LookUp.Show vbModal
'
'                  If LookUp.Cancel = False Then
'                      TXTFIELDS(13).Text = LookUp.Fields(0)
'                      TXTFIELDS(14).Text = LookUp.Fields(1)
'                      LookUp.CLEAR = True
'                      SSTab1.Tab = 1
'                      TXTFIELDS(29).SetFocus
'                  Else
'                    TXTFIELDS(13).Text = ""
'                    TXTFIELDS(14).Text = ""
'                    LookUp.CLEAR = True
'                    TXTFIELDS(13).SetFocus
'                    Exit Sub
'                  End If
'
'            End If
'
'        Case 6
'
'             Set rs3 = New Recordset
'             rs3.Open "select slcode,slname from fa_slmas where slcode like 'D%' and slcode='" & Trim(TXTFIELDS(6).Text) & "'", DB, adOpenStatic
'''                    Frame6.Visible = True
'''                    Frame6.Enabled = True
'''                    Frame6.ZOrder
'''                    listlb.Caption = "Supplier List"
'''                    ksldesc1.conn = connectstring
'''                    ksldesc1.Table = "FA_SLMAS WHERE SLCODE LIKE 'D%'"
'''                    ksldesc1.listfield1 = "SLCODE"
'''                    ksldesc1.listfield2 = "SLNAME"
'''                    ksldesc1.SetFocus
'             If rs3.RecordCount = 0 Then
'
'                    LookUp.CLEAR = True
'                    LookUp.query = "select slcode""CustomerCode"",slname""CustomerName"" from fa_slmas where slcode like 'D%'"
'                    LookUp.DefCol = "CustomerName"
'                    LookUp.ALIGN = "1500,4500"
'                    LookUp.Caption = "Customer Listing"
'                    LookUp.Show vbModal
'
'                    If LookUp.Cancel = False Then
'                            TXTFIELDS(6).Text = LookUp.Fields(0)
'                            TXTFIELDS(7).Text = LookUp.Fields(1)
'                            LookUp.CLEAR = True
'                            'Combo1(0).SetFocus
'                    Else
'                            Call BUTTON_Click(10)
'                    End If
'                    Exit Sub
'             Else
'                 TXTFIELDS(7).Text = rs3("slname")
'                 Combo1(0).SetFocus
'                 Exit Sub
'             End If
'
'        Case 29
'            Set rs3 = New Recordset
'            rs3.Open "select carrier_code,name from ig_carrier where carrier_code='" & TXTFIELDS(29).Text & "'", DB, adOpenStatic, adLockBatchOptimistic
'            If rs3.RecordCount > 0 Then
'                TXTFIELDS(29).Text = rs3(0)
'                TXTFIELDS(30).Text = rs3(1)
'                    TXTFIELDS(34).SetFocus
'            Else
'''                Frame6.Visible = True
'''                Frame6.Enabled = True
'''                Frame6.ZOrder
'''                listlb.Caption = "Carrier List"
'''                ksldesc1.conn = connectstring
'''                ksldesc1.Table = "IG_CARRIER"
'''                ksldesc1.listfield1 = "carrier_code"
'''                ksldesc1.listfield2 = "name"
'''                ksldesc1.SetFocus
'
'                  LookUp.CLEAR = True
'                  LookUp.query = "select carrier_code""Code"",Name from  ig_carrier"
'                  LookUp.DefCol = "Name"
'                  LookUp.Caption = "Carrier Detail Listing"
'                  LookUp.Show vbModal
'
'                  If LookUp.Cancel = False Then
'                        TXTFIELDS(29).Text = LookUp.Fields(0)
'                        TXTFIELDS(30).Text = LookUp.Fields(1)
'                        LookUp.CLEAR = True
'                        TXTFIELDS(34).SetFocus
'                  Else
'                        TXTFIELDS(29).Text = ""
'                        TXTFIELDS(30).Text = ""
'                        LookUp.CLEAR = True
'                        TXTFIELDS(34).SetFocus
'                  End If
'
'            End If
'        Case 64
'            SSTab1.Tab = 0
'            grddatagrid.COL = 3
'            grddatagrid.SetFocus
'            Exit Sub
'        Case 65
'
'        Case 12
'            If Trim(TXTFIELDS(12).Text) <> "" Then
'''                Frame6.Visible = True
'''                Frame6.Enabled = True
'''                Frame6.ZOrder
'''                listlb.Caption = "Bank List"
'''                ksldesc1.conn = connectstring
'''                ksldesc1.Table = "IG_bank"
'''                ksldesc1.listfield1 = "bank_code"
'''                ksldesc1.listfield2 = "name"
'''                ksldesc1.SetFocus
'''                Exit Sub
'
'                  LookUp.CLEAR = True
'                  LookUp.query = "select bank_code""BankCode"",Name from ig_bank"
'                  LookUp.DefCol = "Name"
'                  LookUp.ALIGN = "1500,4500"
'                  LookUp.Show vbModal
'
'                  If LookUp.Cancel = False Then
'                        TXTFIELDS(12).Text = LookUp.Fields(1)
'                        bank = LookUp.Fields(1)
'                        LookUp.CLEAR = True
'                  Else
'                        TXTFIELDS(12).Text = ""
'                        Exit Sub
'                  End If
'
'            End If




    End Select
End Sub

Public Sub moddel(a As String, B As String, c As String)
    If Opt = "mod" Or Opt = "del" Or Opt = "find" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SHAPE {select DIVCODE,TC,RECPTNO,RECPTDT,DEPCODE from ig_WRECHD where divcode='" & Divcode & "' and  RECPTNo =  '" & c & "' and recptdt='" & Format(a, "yyyy-mm-dd") & "' and   recptdt between  '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' } AS ParentCMD APPEND " & _
                           "({select divcode,tc,recptno,recptdt,sno,scrtyp,scrdesc,Uom ,Qty from ig_WRECdt where divcode='" & Divcode & "' and RECPTNo = '" & c & "' and recptdt='" & Format(a, "yyyy-mm-dd") & "' and recptdt between  '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'  } AS ChildCMD  RELATE 'DIVCODE' TO 'DIVCODE','tc' to 'tc','recptno' to 'recptno','recptdt' to 'recptdt' ) AS ChildCMD ", DB, adOpenStatic, adLockBatchOptimistic
                              
        Set ADOSECONDARYRS = New Recordset
        Set ADOSECONDARYRS.DataSource = adoPrimaryRS("childCMD").UnderlyingValue
        Set grdDataGrid.DataSource = ADOSECONDARYRS
        Call bindcontls
        Call disablcontls
        Call gridalign
        Call adddelmod(BUTTON)
        If Opt = "mod" Then
        
            grdDataGrid.AllowUpdate = True
            grdDataGrid.AllowAddNew = True
        ElseIf Opt = "find" Then
            grdDataGrid.AllowUpdate = False
            BUTTON(9).Enabled = False
            BUTTON(10).SetFocus
        End If
    End If
End Sub
Public Sub INVCALC()
'Invoice calculation for Scrap Developed By Ravi.K
ROWID = grdDataGrid.row
Dim rs1 As New Recordset
If ADOSECONDARYRS.BOF Then ADOSECONDARYRS.MoveFirst
Assval = 0
BedAmt = 0
AedAmt = 0
TaxAmt = 0
ScAmt = 0
EduAmt = 0
TotAmt = 0
cess_amt = 0
ITamt = 0
ITSCamt = 0

ADOSECONDARYRS.MoveFirst

Do While Not ADOSECONDARYRS.EOF
        Set rs1 = New Recordset
        rs1.Open "select * from ig_scraprate where scrtyp = '" & grdDataGrid.Columns(2).Text & "'", DB, adOpenDynamic, adLockOptimistic
        'assvalue
        If rs1.RecordCount > 0 Then
            'If rs1("tax_incl") = "N" Then
                    grdDataGrid.Columns(6).Text = Round(Val(grdDataGrid.Columns(4).Text) * Val(grdDataGrid.Columns(5).Text), 2)
            'Else
             '      If Val(GRDDATAGRID.Columns(7).Text) = 0 Then
                '     GRDDATAGRID.Columns(6).Text = Round(Val(GRDDATAGRID.Columns(4).Text) * Val(GRDDATAGRID.Columns(5).Text), 2)
              '     Else
                    'GRDDATAGRID.Columns(6).Text = Round(Round(((100 * GRDDATAGRID.Columns(4).Text) / (100 + GRDDATAGRID.Columns(7).Text)), 2) * Val(GRDDATAGRID.Columns(5).Text), 2)
               '    End If
           ' End If
         End If
            Assval = Assval + Val(grdDataGrid.Columns(6).Text)
        'cess_amt
            
            grdDataGrid.Columns(24).Text = Round(Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(23).Text) / 100, 2)
            cess_amt = cess_amt + Val(grdDataGrid.Columns(24).Text)
            
        'bed_amt
            
            grdDataGrid.Columns(8).Text = Round(Val(grdDataGrid.Columns(6).Text) * Val(grdDataGrid.Columns(7).Text) / 100)
                      
            BedAmt = BedAmt + Val(grdDataGrid.Columns(8).Text)
            
         'tax_amt
            grdDataGrid.Columns(12).Text = Round((Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(24).Text) + Val(grdDataGrid.Columns(8).Text)) * Val(grdDataGrid.Columns(11).Text) / 100)
            TaxAmt = TaxAmt + Val(grdDataGrid.Columns(12).Text)
            
        'IT_amt
            grdDataGrid.Columns(16).Text = Round((Val(grdDataGrid.Columns(6).Text)) * Val(grdDataGrid.Columns(15).Text) / 100)
            ITamt = ITamt + Val(grdDataGrid.Columns(16).Text)
            
        'ITSC_amt
            grdDataGrid.Columns(18).Text = Round((Val(grdDataGrid.Columns(16).Text)) * Val(grdDataGrid.Columns(17).Text) / 100)
            ITSCamt = ITSCamt + Val(grdDataGrid.Columns(18).Text)
            
        'Education Cess
            grdDataGrid.Columns(22).Text = Round((Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(16).Text)) * Val(grdDataGrid.Columns(21).Text) / 100)
            EduAmt = EduAmt + Val(grdDataGrid.Columns(22).Text)
            
        'sc_amt
            grdDataGrid.Columns(14).Text = Round((Val(grdDataGrid.Columns(12).Text)) * Val(grdDataGrid.Columns(13).Text) / 100)
            ScAmt = ScAmt + Val(grdDataGrid.Columns(14).Text)
                            
        'TOTAL
            'less duty
            If chk_duty.value = 1 Then
                'TotAmt + Assval + TaxAmt + ScAmt - BedAmt - EDUAMT
                grdDataGrid.Columns(19).Text = Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text) + Val(grdDataGrid.Columns(16).Text) + Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(6).Text) - Val(grdDataGrid.Columns(8).Text) - Val(grdDataGrid.Columns(22).Text)
            Else
                'TotAmt + Assval + BedAmt + TaxAmt + ScAmt + EDUAMT
                grdDataGrid.Columns(19).Text = Val(grdDataGrid.Columns(8).Text) + Val(grdDataGrid.Columns(12).Text) + Val(grdDataGrid.Columns(14).Text) + Val(grdDataGrid.Columns(16).Text) + Val(grdDataGrid.Columns(18).Text) + Val(grdDataGrid.Columns(6).Text) + Val(grdDataGrid.Columns(22).Text) + Val(grdDataGrid.Columns(24).Text)
            End If
            
            
            TotAmt = grdDataGrid.Columns(19).Text + TotAmt
    ADOSECONDARYRS.MoveNext
    Loop
    
    txtfields(47).Text = Format(TotAmt, "#0.00")
    txtfields(40).Text = Format(Assval, "#0.00")
    txtfields(43).Text = Format(BedAmt, "#0.00")
    txtfields(44).Text = Format(TaxAmt, "#0.00")
    txtfields(45).Text = Format(ScAmt, "#0.00")
    txtfields(0).Text = Format(EduAmt, "#0.00")
    txtfields(2).Text = Format(cess_amt, "#0.00")
    txtfields(3).Text = Format(ITamt, "#0.00")
    txtfields(4).Text = Format(ITSCamt, "#0.00")
    grdDataGrid.row = ROWID
    txtfields(10).Text = Val(txtfields(10).Text)
    ' - round off total amount
    
            If InStr(CStr(TotAmt), ".") > 0 Then
                  tmprnd = Mid(CStr(TotAmt), InStr(CStr(TotAmt), "."), 4)
                    If Right(tmprnd, 1) >= 5 Then
                        TotAmt = Format(TotAmt, "#########0.00")
                    End If
                    Round1 = Mid(CStr(TotAmt), InStr(CStr(TotAmt), "."), 3)
                    If Round1 <= 0.5 Then
                        txtfields(10).Text = Format("-" & Round1, "#0.00")
                        txtfields(47).Text = Format(TotAmt - Round1, "#0.00")
                    Else
                        txtfields(10).Text = Format(1 - Round1, "#0.00")
                        txtfields(47).Text = Format(TotAmt + (1 - Round1), "#0.00")
                    End If
             End If
    
End Sub




