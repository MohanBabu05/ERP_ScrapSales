VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmParam 
   Caption         =   "Parameter"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   -60
      TabIndex        =   0
      Top             =   -75
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmParam.frx":0000
         Height          =   550
         Index           =   0
         Left            =   60
         Picture         =   "frmParam.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmParam.frx":069D
         Height          =   550
         Index           =   1
         Left            =   585
         Picture         =   "frmParam.frx":09A7
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmParam.frx":0D21
         Height          =   550
         Index           =   11
         Left            =   2160
         Picture         =   "frmParam.frx":116B
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmParam.frx":1500
         Height          =   550
         Index           =   9
         Left            =   1110
         Picture         =   "frmParam.frx":180A
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "frmParam.frx":1BAC
         Height          =   550
         Index           =   10
         Left            =   1635
         Picture         =   "frmParam.frx":1EB6
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Cancel "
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
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   4170
         TabIndex        =   7
         Top             =   225
         Width           =   750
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
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   7725
         TabIndex        =   6
         Top             =   255
         Width           =   630
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6645
      Left            =   750
      TabIndex        =   8
      Top             =   1575
      Width           =   9630
      _ExtentX        =   16986
      _ExtentY        =   11721
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "-"
      TabPicture(0)   =   "frmParam.frx":2232
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   6375
         Left            =   150
         TabIndex        =   9
         Top             =   105
         Width           =   9270
         Begin VB.Frame Frame4 
            Height          =   450
            Left            =   3480
            TabIndex        =   66
            Top             =   5040
            Width           =   1695
            Begin VB.OptionButton OptPChargTCSN 
               Caption         =   "No"
               Height          =   255
               Left            =   990
               TabIndex        =   68
               Top             =   135
               Value           =   -1  'True
               Width           =   615
            End
            Begin VB.OptionButton OptPChargTCSY 
               Caption         =   "Yes"
               Height          =   255
               Left            =   120
               TabIndex        =   67
               Top             =   135
               Width           =   585
            End
         End
         Begin VB.Frame Frame3 
            Height          =   450
            Left            =   3480
            TabIndex        =   63
            Top             =   4440
            Width           =   1695
            Begin VB.OptionButton Opt_PackChrgN 
               Caption         =   "No"
               Height          =   285
               Left            =   990
               TabIndex        =   65
               Top             =   135
               Value           =   -1  'True
               Width           =   525
            End
            Begin VB.OptionButton Opt_PackChrgY 
               Caption         =   "Yes"
               Height          =   255
               Left            =   120
               TabIndex        =   64
               Top             =   135
               Width           =   645
            End
         End
         Begin VB.Frame Frame25 
            Height          =   450
            Left            =   1740
            TabIndex        =   58
            Top             =   5670
            Width           =   1695
            Begin VB.OptionButton OptEinvY 
               Caption         =   "Yes"
               Height          =   255
               Left            =   120
               TabIndex        =   60
               Top             =   135
               Width           =   585
            End
            Begin VB.OptionButton OptEinvN 
               Caption         =   "No"
               Height          =   255
               Left            =   870
               TabIndex        =   59
               Top             =   135
               Value           =   -1  'True
               Width           =   615
            End
         End
         Begin VB.TextBox txtFields1 
            Appearance      =   0  'Flat
            DataField       =   "EInvoice_URL"
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   0
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   350
            Index           =   0
            Left            =   3480
            TabIndex        =   57
            Top             =   5760
            Width           =   5415
         End
         Begin VB.Frame Frame2 
            Height          =   450
            Left            =   3480
            TabIndex        =   53
            Top             =   3840
            Width           =   1695
            Begin VB.OptionButton Option2 
               Caption         =   "Yes"
               Height          =   255
               Left            =   120
               TabIndex        =   55
               Top             =   135
               Width           =   645
            End
            Begin VB.OptionButton Option1 
               Caption         =   "No"
               Height          =   285
               Left            =   990
               TabIndex        =   54
               Top             =   135
               Value           =   -1  'True
               Width           =   525
            End
         End
         Begin VB.ComboBox Combo18 
            Height          =   315
            ItemData        =   "frmParam.frx":224E
            Left            =   2055
            List            =   "frmParam.frx":225B
            Style           =   2  'Dropdown List
            TabIndex        =   52
            Top             =   2760
            Width           =   1050
         End
         Begin VB.ComboBox Combo17 
            Height          =   315
            ItemData        =   "frmParam.frx":2268
            Left            =   4630
            List            =   "frmParam.frx":2275
            Style           =   2  'Dropdown List
            TabIndex        =   51
            Top             =   2400
            Width           =   1050
         End
         Begin VB.ComboBox Combo16 
            Height          =   315
            ItemData        =   "frmParam.frx":2282
            Left            =   2055
            List            =   "frmParam.frx":228F
            Style           =   2  'Dropdown List
            TabIndex        =   50
            Top             =   2400
            Width           =   1050
         End
         Begin VB.Frame Frame14 
            Height          =   450
            Left            =   3480
            TabIndex        =   44
            Top             =   3240
            Width           =   1695
            Begin VB.OptionButton Opt_Tax_TcsN 
               Caption         =   "No"
               Height          =   285
               Left            =   990
               TabIndex        =   46
               Top             =   135
               Value           =   -1  'True
               Width           =   525
            End
            Begin VB.OptionButton Opt_Tax_TcsY 
               Caption         =   "Yes"
               Height          =   255
               Left            =   120
               TabIndex        =   45
               Top             =   135
               Width           =   645
            End
         End
         Begin VB.ComboBox Combo15 
            Height          =   315
            ItemData        =   "frmParam.frx":229C
            Left            =   13155
            List            =   "frmParam.frx":22A9
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   1095
            Width           =   1050
         End
         Begin VB.ComboBox Combo14 
            Height          =   315
            ItemData        =   "frmParam.frx":22B6
            Left            =   13155
            List            =   "frmParam.frx":22C3
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   1905
            Width           =   1050
         End
         Begin VB.ComboBox Combo13 
            Height          =   315
            ItemData        =   "frmParam.frx":22D0
            Left            =   4635
            List            =   "frmParam.frx":22DD
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   2010
            Width           =   1050
         End
         Begin VB.ComboBox Combo8 
            Height          =   315
            ItemData        =   "frmParam.frx":22EA
            Left            =   10575
            List            =   "frmParam.frx":22F7
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   3255
            Width           =   1050
         End
         Begin VB.ComboBox Combo7 
            Height          =   315
            ItemData        =   "frmParam.frx":2304
            Left            =   2055
            List            =   "frmParam.frx":2311
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   1995
            Width           =   1050
         End
         Begin VB.ComboBox Combo6 
            Height          =   315
            ItemData        =   "frmParam.frx":231E
            Left            =   10575
            List            =   "frmParam.frx":232B
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   2835
            Width           =   1050
         End
         Begin VB.ComboBox Combo5 
            Height          =   315
            ItemData        =   "frmParam.frx":2338
            Left            =   10575
            List            =   "frmParam.frx":2345
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   2415
            Width           =   1050
         End
         Begin VB.ComboBox Combo4 
            Height          =   315
            ItemData        =   "frmParam.frx":2352
            Left            =   10590
            List            =   "frmParam.frx":235F
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1995
            Width           =   1050
         End
         Begin VB.ComboBox Combo3 
            Height          =   315
            ItemData        =   "frmParam.frx":236C
            Left            =   2055
            List            =   "frmParam.frx":2379
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   1575
            Width           =   1050
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            ItemData        =   "frmParam.frx":2386
            Left            =   2055
            List            =   "frmParam.frx":2393
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1155
            Width           =   1050
         End
         Begin VB.ComboBox Combo9 
            Height          =   315
            ItemData        =   "frmParam.frx":23A0
            Left            =   4635
            List            =   "frmParam.frx":23AD
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   1620
            Width           =   1050
         End
         Begin VB.ComboBox Combo10 
            Height          =   315
            ItemData        =   "frmParam.frx":23BA
            Left            =   13155
            List            =   "frmParam.frx":23C7
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   2835
            Width           =   1050
         End
         Begin VB.ComboBox Combo11 
            Height          =   315
            ItemData        =   "frmParam.frx":23D4
            Left            =   13155
            List            =   "frmParam.frx":23E1
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   3255
            Width           =   1050
         End
         Begin VB.ComboBox Combo12 
            Height          =   315
            ItemData        =   "frmParam.frx":23EE
            Left            =   13155
            List            =   "frmParam.frx":23FB
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   1485
            Width           =   1050
         End
         Begin VB.ComboBox Combo1 
            Height          =   315
            ItemData        =   "frmParam.frx":2408
            Left            =   2835
            List            =   "frmParam.frx":2412
            TabIndex        =   13
            Top             =   270
            Width           =   975
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Packing Charges Added for TCS "
            Height          =   195
            Index           =   8
            Left            =   540
            TabIndex        =   69
            Top             =   5200
            Width           =   2355
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Packing Charges Added for Tax "
            Height          =   195
            Index           =   7
            Left            =   540
            TabIndex        =   62
            Top             =   4600
            Width           =   2550
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "E Invoice URL "
            Height          =   195
            Left            =   540
            TabIndex        =   61
            Top             =   5820
            Width           =   1335
         End
         Begin VB.Label Label3 
            Caption         =   "Tax Amt Included TCS Amount"
            Height          =   270
            Left            =   540
            TabIndex        =   56
            Top             =   4000
            Width           =   2325
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Igst"
            Height          =   195
            Index           =   6
            Left            =   540
            TabIndex        =   49
            Top             =   2800
            Width           =   255
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Sgst"
            Height          =   195
            Index           =   5
            Left            =   3480
            TabIndex        =   48
            Top             =   2450
            Width           =   315
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cgst"
            Height          =   195
            Index           =   4
            Left            =   540
            TabIndex        =   47
            Top             =   2450
            Width           =   315
         End
         Begin VB.Label Label7 
            Caption         =   "Tax Amt to be Added for TCS"
            Height          =   270
            Left            =   540
            TabIndex        =   43
            Top             =   3410
            Width           =   2445
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Surcharge"
            Height          =   195
            Index           =   3
            Left            =   11790
            TabIndex        =   42
            Top             =   1155
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IT  Surcharge"
            Height          =   195
            Index           =   1
            Left            =   11835
            TabIndex        =   40
            Top             =   1965
            Width           =   975
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "H.S.Cess"
            Height          =   195
            Index           =   31
            Left            =   9645
            TabIndex        =   39
            Top             =   3315
            Width           =   660
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tax"
            Height          =   195
            Index           =   28
            Left            =   540
            TabIndex        =   38
            Top             =   2055
            Width           =   270
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "E.D.Cess"
            Height          =   195
            Index           =   27
            Left            =   9645
            TabIndex        =   37
            Top             =   2895
            Width           =   660
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "A.E.D"
            ForeColor       =   &H00404040&
            Height          =   195
            Index           =   26
            Left            =   9645
            TabIndex        =   36
            Top             =   2475
            Width           =   420
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "B.E.D"
            Height          =   195
            Index           =   25
            Left            =   9645
            TabIndex        =   35
            Top             =   2055
            Width           =   420
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess"
            Height          =   195
            Index           =   24
            Left            =   540
            TabIndex        =   34
            Top             =   1700
            Width           =   345
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Assessable Value"
            Height          =   195
            Index           =   23
            Left            =   540
            TabIndex        =   33
            Top             =   1215
            Width           =   1245
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Rounded Off"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   22
            Left            =   90
            TabIndex        =   32
            Top             =   850
            Width           =   1095
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Invoice"
            Height          =   195
            Left            =   3480
            TabIndex        =   31
            Top             =   2055
            Width           =   525
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "TCS"
            Height          =   195
            Left            =   3480
            TabIndex        =   30
            Top             =   1700
            Width           =   540
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "E.C. ONTCS"
            Height          =   195
            Left            =   11835
            TabIndex        =   29
            Top             =   2895
            Width           =   900
         End
         Begin VB.Label Label10 
            Caption         =   "H.S. ONTCS"
            Height          =   255
            Left            =   11835
            TabIndex        =   28
            Top             =   3285
            Width           =   975
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IT "
            Height          =   195
            Index           =   2
            Left            =   11835
            TabIndex        =   27
            Top             =   1545
            Width           =   195
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   9240
            Y1              =   720
            Y2              =   720
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Invoice No Editable"
            Height          =   195
            Index           =   0
            Left            =   540
            TabIndex        =   10
            Top             =   270
            Width           =   1755
         End
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   11
      Top             =   2790
      Width           =   4680
      _ExtentX        =   8255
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
            TextSave        =   "11/11/2025"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "01:24 PM"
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
   Begin VB.Label port 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Parameter"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   345
      Left            =   900
      TabIndex        =   12
      Top             =   990
      Width           =   1350
   End
End
Attribute VB_Name = "frmParam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt As String
Dim cou1, c, pg As Integer
Dim co As Integer
Dim a As Integer
Dim rep As Report.ReportView
Dim FLG As String
Dim rs1 As New Recordset
Dim fa As String
Dim Rs As Recordset
Dim Str As String
Dim Lsno As Integer
Private Sub BUTTON_Click(Index As Integer)
Select Case Index
Case 0
'addition
        Opt = "add"
        desc.Caption = "Addition"
        DB.BeginTrans
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select divcode,InvNoEdit,inv_roundoff,Assvall_Roff,Cess_Roff,Bed_Roff,Aed_Roff,Edu_Roff,Tax_Roff,Hscess_Roff,InvTot_Roff,TCS_Roff,ECONTCS_Roff,HSONTCS_Roff,IT_Roff,ITSC_Roff,Surcharge_Roff,Tax_Add_Tcs_Flg,,Cgst_Roff,Sgst_Roff,Igst_Roff,Tax_incl_Tcs_Amt,EInvoice_Btn ,EInvoice_URL,PackCharge_Add_Tax,PackCharge_Add_Tcs from ig_wparam  where 1=2", DB, adOpenStatic, adLockOptimistic
        adoPrimaryRS.AddNew
        stbar.Panels(2).Text = "Addition"
        Call adddelmod(BUTTON)
        stbar.Panels(2).Text = "Enter maximum of 2 character"
        
        Combo1.ListIndex = 0
        Combo2.ListIndex = 0
        Combo3.ListIndex = 0
        Combo4.ListIndex = 0
        Combo5.ListIndex = 0
        Combo6.ListIndex = 0
        Combo7.ListIndex = 0
        Combo8.ListIndex = 0
        Combo9.ListIndex = 0
        Combo10.ListIndex = 0
        Combo11.ListIndex = 0
        Combo12.ListIndex = 0
        Combo13.ListIndex = 0
        Combo14.ListIndex = 0
        Combo15.ListIndex = 0
        Frame1.Enabled = True
Case 1

'modification
    
       If Record_Exists("ig_wparam") = False Then Exit Sub
        Opt = "mod"
        desc.Caption = "Modification"
        Screen.MousePointer = 11
        If adoPrimaryRS.RecordCount > 0 Then
        DB.BeginTrans
        Buttonframe.Enabled = False
        Call adddelmod(BUTTON)
        Screen.MousePointer = 0
        Me.Buttonframe.Enabled = True
        Frame1.Enabled = True
        Else
            MsgBox " No Records", vbInformation, head
            Exit Sub
        End If
                
Case 9  'Save

        If Opt = "add" Or Opt = "mod" Then
            If Combo1.Text = "" Then
                MsgBox "Select Yes or No", vbInformation, head
                Combo1.SetFocus
                Exit Sub
            End If
        
        If OptEinvY.value = True And Trim(txtFields1(0).Text) = "" Then
            MsgBox "E Invoice URL should not be Empty", vbInformation, head
            txtFields1(0).SetFocus
            Exit Sub
        End If
    
        End If
        Screen.MousePointer = 11

        If Opt = "add" Then
        Opt = "add"
        stbar.Panels(2).Text = "Record Saved Successfully"
        adoPrimaryRS("divcode") = divcode
        If Combo1.Text = "Yes" Then
              adoPrimaryRS("InvNoEdit ").value = "Y"
        Else
              adoPrimaryRS("InvNoEdit").value = "N"
        End If
        
        adoPrimaryRS("Assvall_Roff") = Combo2.ListIndex
        adoPrimaryRS("Cess_Roff") = Combo3.ListIndex
        adoPrimaryRS("Bed_Roff") = Combo4.ListIndex
        adoPrimaryRS("Aed_Roff") = Combo5.ListIndex
        adoPrimaryRS("Edu_Roff") = Combo6.ListIndex
        adoPrimaryRS("Tax_Roff") = Combo7.ListIndex
        adoPrimaryRS("Hscess_Roff") = Combo8.ListIndex
        adoPrimaryRS("InvTot_Roff") = Combo13.ListIndex
        adoPrimaryRS("TCS_Roff") = Combo9.ListIndex
        adoPrimaryRS("ECONTCS_Roff") = Combo10.ListIndex
        adoPrimaryRS("HSONTCS_Roff") = Combo11.ListIndex
        adoPrimaryRS("IT_Roff") = Combo12.ListIndex
        adoPrimaryRS("ITSC_Roff") = Combo14.ListIndex
        adoPrimaryRS("Surcharge_Roff") = Combo15.ListIndex
        adoPrimaryRS("Cgst_Roff") = Combo16.ListIndex
        adoPrimaryRS("Sgst_Roff") = Combo17.ListIndex
        adoPrimaryRS("Igst_Roff") = Combo18.ListIndex

        If Opt_Tax_TcsY.value = True Then
            adoPrimaryRS("Tax_Add_Tcs_Flg") = "Y"
        Else
            adoPrimaryRS("Tax_Add_Tcs_Flg") = "N"
        End If
         If Option2.value = True Then
            adoPrimaryRS("Tax_incl_Tcs_Amt") = "Y"
        Else
            adoPrimaryRS("Tax_incl_Tcs_Amt") = "N"
        End If
        
        If OptEinvY.value = True Then
            adoPrimaryRS("EInvoice_Btn") = "Y"
        Else
            adoPrimaryRS("EInvoice_Btn") = "N"
        End If
        adoPrimaryRS("EInvoice_URL") = IIf(IsNull(txtFields1(0).Text), Null, txtFields1(0).Text)
        
        adoPrimaryRS.UpdateBatch adAffectAll
        DB.CommitTrans
        Screen.MousePointer = 0
        MsgBox " Record Saved Successfully", vbInformation, head
        stbar.Panels(2).Text = "Total Record :" & CStr(adoPrimaryRS.RecordCount)
        Call QUERY_MODE
        Exit Sub
        End If

        If Opt = "mod" Then
         If Combo1.Text = "YES" Then
              adoPrimaryRS("InvNoEdit").value = "Y"
        Else
              adoPrimaryRS("InvNoEdit").value = "N"
        End If
        
                adoPrimaryRS("Assvall_Roff") = Combo2.ListIndex
                adoPrimaryRS("Cess_Roff") = Combo3.ListIndex
                adoPrimaryRS("Bed_Roff") = Combo4.ListIndex
                adoPrimaryRS("Aed_Roff") = Combo5.ListIndex
                adoPrimaryRS("Edu_Roff") = Combo6.ListIndex
                adoPrimaryRS("Tax_Roff") = Combo7.ListIndex
                adoPrimaryRS("Hscess_Roff") = Combo8.ListIndex
                adoPrimaryRS("InvTot_Roff") = Combo13.ListIndex
                adoPrimaryRS("TCS_Roff") = Combo9.ListIndex
                adoPrimaryRS("ECONTCS_Roff") = Combo10.ListIndex
                adoPrimaryRS("HSONTCS_Roff") = Combo11.ListIndex
                adoPrimaryRS("IT_Roff") = Combo12.ListIndex
                adoPrimaryRS("ITSC_Roff") = Combo14.ListIndex
                adoPrimaryRS("Surcharge_Roff") = Combo15.ListIndex
                adoPrimaryRS("Cgst_Roff") = Combo16.ListIndex
                adoPrimaryRS("Sgst_Roff") = Combo17.ListIndex
                adoPrimaryRS("Igst_Roff") = Combo18.ListIndex
                
                If Opt_Tax_TcsY.value = True Then
                    adoPrimaryRS("Tax_Add_Tcs_Flg") = "Y"
                Else
                    adoPrimaryRS("Tax_Add_Tcs_Flg") = "N"
                End If
                If Option2.value = True Then
                    adoPrimaryRS("Tax_incl_Tcs_Amt") = "Y"
                Else
                    adoPrimaryRS("Tax_incl_Tcs_Amt") = "N"
                End If
                
                If OptEinvY.value = True Then
                    adoPrimaryRS("EInvoice_Btn") = "Y"
                Else
                    adoPrimaryRS("EInvoice_Btn") = "N"
                End If
                If Opt_PackChrgY.value = True Then
                    adoPrimaryRS("PackCharge_Add_Tax") = "Y"
                Else
                    adoPrimaryRS("PackCharge_Add_Tax") = "N"
                End If
                
                If OptPChargTCSY.value = True Then
                    adoPrimaryRS("PackCharge_Add_Tcs") = "Y"
                Else
                    adoPrimaryRS("PackCharge_Add_Tcs") = "N"
                End If
                
        adoPrimaryRS("EInvoice_URL") = IIf(IsNull(txtFields1(0).Text), Null, txtFields1(0).Text)
        
            stbar.Panels(2).Text = "Record Modified Successfully"
            adoPrimaryRS.UpdateBatch adAffectAll
            DB.CommitTrans
            Screen.MousePointer = 0
            MsgBox "Record Modified Successfully", vbInformation, head
            stbar.Panels(2).Text = "Total Record :" & CStr(adoPrimaryRS.RecordCount)
            Opt = " "
            Call QUERY_MODE
            'BUTTON(0).SetFocus
            Exit Sub
        End If
delerr:
      If err = -2147217900 Then
        'MsgBox "This code is in use cannot be deleted", vbInformation, head
        Opt = " "
        Call QUERY_MODE
        Screen.MousePointer = 0
        Exit Sub
      End If
Case 10
    'CANCEL

        desc.Caption = "Query"
        Screen.MousePointer = 11

        Select Case Opt
        Case "mod"
            DB.RollbackTrans

        Case "add"
            DB.RollbackTrans

        Case "del"
            DB.RollbackTrans
        End Select

        Screen.MousePointer = 0
        stbar.Panels(2).Text = "Operation Cancelled"
        Opt = " "
        Call QUERY_MODE
        Call cancl(BUTTON, Lsno)
        BUTTON(0).Enabled = False
        Exit Sub

Case 11
    'EXIT
    Reset
Unload Me
End Select

Exit Sub
End Sub

Private Sub Form_Load()
  Set DB = New Connection
  DB.CursorLocation = adUseClient
  DB.Open connectstring
    Opt = "qry"
    DATLAB.Caption = pdate
    Lsno = GSNO
    Call QUERY_MODE
    If adoPrimaryRS.RecordCount > 0 Then
        BUTTON(0).Enabled = False
    Else
        BUTTON(0).Enabled = True
    End If
End Sub
Private Sub Form_Resize()
  On Error Resume Next
  'This will resize the grid whef the form is resized
   stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
   End Sub
Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub
Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  If Opt <> "add" Then
  If Not adoPrimaryRS.EOF Then
    If adoPrimaryRS("InvNoEdit") = "Y" Then
        Combo1.Text = "YES"
    Else
        Combo1.Text = "No"
    End If
    
        If adoPrimaryRS("Tax_incl_Tcs_Amt") = "Y" Then
             Option2.value = True
        Else
            Option1.value = True
        End If
    
        Combo2.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Assvall_Roff")), 0, adoPrimaryRS("Assvall_Roff")))
        Combo3.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Cess_Roff")), 0, adoPrimaryRS("Cess_Roff")))
        Combo4.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Bed_Roff")), 0, adoPrimaryRS("Bed_Roff")))
        Combo5.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Aed_Roff")), 0, adoPrimaryRS("Aed_Roff")))
        Combo6.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Edu_Roff")), 0, adoPrimaryRS("Edu_Roff")))
        Combo7.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Tax_Roff")), 0, adoPrimaryRS("Tax_Roff")))
        Combo8.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Hscess_Roff")), 0, adoPrimaryRS("Hscess_Roff")))
        Combo13.ListIndex = Val(IIf(IsNull(adoPrimaryRS("InvTot_Roff")), 0, adoPrimaryRS("InvTot_Roff")))
        Combo9.ListIndex = Val(IIf(IsNull(adoPrimaryRS("TCS_Roff")), 0, adoPrimaryRS("TCS_Roff")))
        Combo10.ListIndex = Val(IIf(IsNull(adoPrimaryRS("ECONTCS_Roff")), 0, adoPrimaryRS("ECONTCS_Roff")))
        Combo11.ListIndex = Val(IIf(IsNull(adoPrimaryRS("HSONTCS_Roff")), 0, adoPrimaryRS("HSONTCS_Roff")))
        Combo12.ListIndex = Val(IIf(IsNull(adoPrimaryRS("IT_Roff")), 0, adoPrimaryRS("IT_Roff")))
        Combo14.ListIndex = Val(IIf(IsNull(adoPrimaryRS("ITSC_Roff")), 0, adoPrimaryRS("ITSC_Roff")))
        Combo15.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Surcharge_Roff")), 0, adoPrimaryRS("Surcharge_Roff")))
        Combo16.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Cgst_Roff")), 0, adoPrimaryRS("Cgst_Roff")))
        Combo17.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Sgst_Roff")), 0, adoPrimaryRS("Sgst_Roff")))
        Combo18.ListIndex = Val(IIf(IsNull(adoPrimaryRS("Igst_Roff")), 0, adoPrimaryRS("Igst_Roff")))
        
        If adoPrimaryRS("EInvoice_Btn") = "Y" Then
             OptEinvY.value = True
        Else
            OptEinvN.value = True
        End If
        
        If adoPrimaryRS("PackCharge_Add_Tax") = "Y" Then
            Opt_PackChrgY.value = True
        Else
            Opt_PackChrgN.value = True
        End If
        
        If adoPrimaryRS("PackCharge_Add_Tcs") = "Y" Then
            OptPChargTCSY.value = True
        Else
            OptPChargTCSN.value = True
        End If
        
        txtFields1(0).Text = IIf(IsNull(adoPrimaryRS("EInvoice_URL")), "", adoPrimaryRS("EInvoice_URL"))
        
    stbar.Panels(2).Text = "Total Record :" & CStr(adoPrimaryRS.RecordCount)
    End If
    End If
    On Error GoTo eee
    Exit Sub
eee:
End Sub

Public Sub QUERY_MODE()
If Opt = " " Or Opt = "qry" Or Opt = "add" Then
    If Opt = " " Or Opt = "qry" Then
        Frame1.Enabled = False
    End If
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select divcode,InvNoEdit,inv_roundoff,Assvall_Roff,Cess_Roff,Bed_Roff,Aed_Roff,Edu_Roff,Tax_Roff,Hscess_Roff,InvTot_Roff,TCS_Roff,ECONTCS_Roff,HSONTCS_Roff,IT_Roff,ITSC_Roff,Surcharge_Roff,Tax_Add_Tcs_Flg,Cgst_Roff,Sgst_Roff,Igst_Roff ,Tax_incl_Tcs_Amt,EInvoice_Btn ,EInvoice_URL,PackCharge_Add_Tax,PackCharge_Add_Tcs from ig_wparam where divcode='" & divcode & "'", DB, adOpenStatic, adLockOptimistic
        desc.Caption = "Query"
        Call NEWFORM(BUTTON, Lsno)
        If adoPrimaryRS.RecordCount > 0 Then
            BUTTON(0).Enabled = False
        Else
            BUTTON(0).Enabled = True
        End If
        
        If adoPrimaryRS.EOF = False Then
            If adoPrimaryRS("Tax_Add_Tcs_Flg") = "Y" Then
                Opt_Tax_TcsY.value = True
            Else
                Opt_Tax_TcsN.value = True
            End If
        End If
        If adoPrimaryRS("PackCharge_Add_Tax") = "Y" Then
            Opt_PackChrgY.value = True
        Else
            Opt_PackChrgN.value = True
        End If
        
        If adoPrimaryRS("PackCharge_Add_Tcs") = "Y" Then
            OptPChargTCSY.value = True
        Else
            OptPChargTCSN.value = True
        End If
        
       End If
        If Opt = "mod" Then
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select divcode,InvNoEdit,inv_roundoff,Assvall_Roff,Cess_Roff,Bed_Roff,Aed_Roff,Edu_Roff,Tax_Roff,Hscess_Roff,InvTot_Roff,TCS_Roff,ECONTCS_Roff,HSONTCS_Roff,IT_Roff,ITSC_Roff,Surcharge_Roff,Tax_Add_Tcs_Flg,Cgst_Roff,Sgst_Roff,Igst_Roff,Tax_incl_Tcs_Amt,PackCharge_Add_Tax,PackCharge_Add_Tcs from ig_wparam where divcode='" & divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
        End If
       
End Sub
Private Sub Text1_GotFocus()
If Opt = "add" Then
    stbar.Panels(2).Text = "Enter Code Maximum 5 Charecter"
End If
End Sub

 
