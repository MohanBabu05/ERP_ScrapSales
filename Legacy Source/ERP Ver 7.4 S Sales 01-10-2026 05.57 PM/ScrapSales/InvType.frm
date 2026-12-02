VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL[1].OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form InvType 
   Caption         =   "Commercial Invoice Type"
   ClientHeight    =   8535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10305
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   15.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   -1  'True
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8535
   ScaleWidth      =   10305
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   10080
      Top             =   3840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Buttonframe 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   -15
      TabIndex        =   74
      Top             =   -90
      Width           =   13530
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   13
         Left            =   5280
         Picture         =   "InvType.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   205
         ToolTipText     =   "Yarn Confirmation Slip"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":0442
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   8
         Left            =   3720
         Picture         =   "InvType.frx":088C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         CausesValidation=   0   'False
         DownPicture     =   "InvType.frx":0BEE
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   10
         Left            =   4770
         Picture         =   "InvType.frx":0EF8
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":1274
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   9
         Left            =   4245
         Picture         =   "InvType.frx":157E
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":1920
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   11
         Left            =   5775
         Picture         =   "InvType.frx":1D6A
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":20FF
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   7
         Left            =   3195
         Picture         =   "InvType.frx":2549
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   3
         Left            =   1620
         Picture         =   "InvType.frx":2899
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":2C30
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   1
         Left            =   570
         Picture         =   "InvType.frx":2F3A
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":32B4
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
         Left            =   1095
         Picture         =   "InvType.frx":35BE
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":395A
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   5
         Left            =   2130
         Picture         =   "InvType.frx":3DA4
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":4109
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   0
         Left            =   45
         Picture         =   "InvType.frx":4413
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "InvType.frx":47A6
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   6
         Left            =   2670
         Picture         =   "InvType.frx":4BF0
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Next Record"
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
         Left            =   7680
         TabIndex        =   78
         Top             =   240
         Width           =   1320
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
         Left            =   9765
         TabIndex        =   77
         Top             =   240
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   79
      Top             =   8235
      Width           =   10305
      _ExtentX        =   18177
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
   Begin TabDlg.SSTab SSTab1 
      Height          =   8610
      Left            =   1575
      TabIndex        =   65
      Top             =   1320
      Width           =   7920
      _ExtentX        =   13970
      _ExtentY        =   15187
      _Version        =   393216
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Invoice Specifications"
      TabPicture(0)   =   "InvType.frx":4F3D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "&FA Related Details"
      TabPicture(1)   =   "InvType.frx":4F59
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "FA Related Details &Cont."
      TabPicture(2)   =   "InvType.frx":4F75
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5"
      Tab(2).ControlCount=   1
      Begin VB.Frame Frame5 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8145
         Left            =   -74880
         TabIndex        =   76
         Top             =   360
         Width           =   7680
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   105
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   201
            Top             =   7600
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "iGST_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   104
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   200
            Top             =   7600
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   103
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   199
            Top             =   7250
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "sGST_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   102
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   198
            Top             =   7250
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   101
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   197
            Top             =   6840
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CGST_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   100
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   196
            Top             =   6840
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   97
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   192
            Text            =   " "
            Top             =   5040
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "HSonTCSAC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   96
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   55
            Text            =   " "
            Top             =   5040
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   95
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   190
            Text            =   " "
            Top             =   5957
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "ITSCAC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   94
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   57
            Top             =   5957
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   93
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   188
            Top             =   5520
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "ITAC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   92
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   56
            Top             =   5512
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   91
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   186
            Text            =   " "
            Top             =   3720
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "AdjustmentAC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   90
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   52
            Top             =   3720
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   88
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   184
            Top             =   4622
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "EConTCSAc"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   87
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   54
            Text            =   " "
            Top             =   4622
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   78
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   168
            Top             =   3287
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Packing_Charges_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   77
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   51
            Text            =   " "
            Top             =   3287
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   76
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   166
            Top             =   4177
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "TCS_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   75
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   53
            Text            =   " "
            Top             =   4177
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "FREIGHT_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   50
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   44
            Top             =   172
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   51
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   80
            Top             =   172
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CESS_AC_L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   52
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   45
            Top             =   617
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   53
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   153
            Top             =   600
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CESS_AC_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   54
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   46
            Top             =   1062
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   55
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   152
            Top             =   1062
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CST_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   56
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   47
            Top             =   1507
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   57
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   151
            Top             =   1507
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "INS_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   58
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   48
            Top             =   1952
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   59
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   150
            Top             =   1952
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "LSC_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   60
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   49
            Top             =   2397
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   61
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   149
            Top             =   2397
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "TAX_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   62
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   50
            Top             =   2842
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   63
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   148
            Top             =   2842
            Width           =   4890
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "RNDOFF_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   64
            Left            =   1410
            MaxLength       =   6
            TabIndex        =   58
            Top             =   6412
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Index           =   65
            Left            =   2640
            MaxLength       =   35
            TabIndex        =   147
            Top             =   6412
            Width           =   4890
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IGST A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   58
            Left            =   240
            TabIndex        =   204
            Top             =   7680
            Width           =   705
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "SGST A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   57
            Left            =   240
            TabIndex        =   203
            Top             =   7320
            Width           =   765
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CGST A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   56
            Left            =   240
            TabIndex        =   202
            Top             =   6900
            Width           =   765
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IT A/C "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   54
            Left            =   240
            TabIndex        =   191
            Top             =   5580
            Width           =   525
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Round Off"
            DataField       =   "RNDOFF_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   53
            Left            =   240
            TabIndex        =   189
            Top             =   6480
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Adjustment A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   52
            Left            =   240
            TabIndex        =   187
            Top             =   3800
            Width           =   1110
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "HS onTCS A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   51
            Left            =   240
            TabIndex        =   185
            Top             =   5135
            Width           =   1095
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "EC on TCS A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   50
            Left            =   240
            TabIndex        =   183
            Top             =   4690
            Width           =   1125
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Pack Ch A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   45
            Left            =   240
            TabIndex        =   169
            Top             =   3355
            Width           =   945
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "TCS A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   44
            Left            =   240
            TabIndex        =   167
            Top             =   4245
            Width           =   645
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "IT SC A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   36
            Left            =   240
            TabIndex        =   144
            Top             =   6000
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "TAX A/C"
            DataField       =   "TAX_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   35
            Left            =   240
            TabIndex        =   143
            Top             =   2910
            Width           =   645
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "LSC A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   34
            Left            =   240
            TabIndex        =   142
            Top             =   2465
            Width           =   630
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "INS A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   33
            Left            =   240
            TabIndex        =   141
            Top             =   2020
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CST A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   32
            Left            =   240
            TabIndex        =   140
            Top             =   1575
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess A/C IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   31
            Left            =   240
            TabIndex        =   139
            Top             =   1130
            Width           =   870
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess A/C L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   20
            Left            =   240
            TabIndex        =   138
            Top             =   685
            Width           =   810
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Freight A/c"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   19
            Left            =   240
            TabIndex        =   137
            Top             =   240
            Width           =   795
         End
      End
      Begin VB.Frame Frame3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4425
         Index           =   0
         Left            =   -74775
         TabIndex        =   102
         Top             =   360
         Width           =   7470
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   29
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   126
            Text            =   " "
            Top             =   270
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "TAX_AC "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   28
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   125
            Top             =   270
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   8
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   116
            Text            =   " "
            Top             =   777
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   9
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   115
            Top             =   777
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   10
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   114
            Text            =   " "
            Top             =   1284
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CST_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   11
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   113
            Top             =   1284
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   12
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   112
            Text            =   " "
            Top             =   1791
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   " Cess_ac_l"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   13
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   111
            Top             =   1791
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   14
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   110
            Text            =   " "
            Top             =   2805
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Freight_ac"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   15
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   109
            Top             =   2805
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   16
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   108
            Text            =   " "
            Top             =   2298
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Cess_Ac_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   17
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   107
            Top             =   2298
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   18
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   106
            Text            =   " "
            Top             =   3312
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Ins_ac"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   19
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   105
            Top             =   3312
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   20
            Left            =   2610
            MaxLength       =   35
            TabIndex        =   104
            Text            =   " "
            Top             =   3825
            Width           =   4785
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "rndoff_ac"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   21
            Left            =   1440
            MaxLength       =   6
            TabIndex        =   103
            Top             =   3825
            Width           =   1095
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tax A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   22
            Left            =   90
            TabIndex        =   127
            Top             =   345
            Width           =   600
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Surcharge"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   12
            Left            =   90
            TabIndex        =   124
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CST A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   13
            Left            =   90
            TabIndex        =   123
            Top             =   1350
            Width           =   645
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess A/C Local"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   14
            Left            =   90
            TabIndex        =   122
            Top             =   1860
            Width           =   1110
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Freight"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   15
            Left            =   90
            TabIndex        =   120
            Top             =   2880
            Width           =   480
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess InterState"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   16
            Left            =   90
            TabIndex        =   119
            Top             =   2370
            Width           =   1080
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Insurance"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   17
            Left            =   90
            TabIndex        =   118
            Top             =   3375
            Width           =   705
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Round Off"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   18
            Left            =   90
            TabIndex        =   117
            Top             =   3900
            Width           =   735
         End
      End
      Begin VB.Frame Frame4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6795
         Left            =   -74800
         TabIndex        =   64
         Top             =   360
         Width           =   7560
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   99
            Left            =   2910
            MaxLength       =   35
            TabIndex        =   195
            Text            =   " "
            Top             =   6255
            Width           =   4485
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Others_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   98
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   194
            Text            =   " "
            Top             =   6255
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "ARE1_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   81
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   42
            Text            =   " "
            Top             =   5315
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   82
            Left            =   2910
            MaxLength       =   35
            TabIndex        =   180
            Top             =   5315
            Width           =   4455
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "ARE1RG_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   83
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   43
            Text            =   " "
            Top             =   5760
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   84
            Left            =   2910
            MaxLength       =   35
            TabIndex        =   179
            Top             =   5760
            Width           =   4455
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Hand_Acc"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   85
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   41
            Text            =   " "
            Top             =   4857
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   86
            Left            =   2910
            MaxLength       =   35
            TabIndex        =   177
            Top             =   4857
            Width           =   4455
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   74
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   164
            Top             =   4467
            Width           =   4455
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "HSCess_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   73
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   40
            Text            =   " "
            Top             =   4467
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   72
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   162
            Top             =   3941
            Width           =   4455
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "EDUCess_AC"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   71
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   39
            Text            =   " "
            Top             =   3941
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "BED_AC_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   40
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   36
            Top             =   2635
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   41
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   73
            Text            =   " "
            Top             =   2635
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   43
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   70
            Text            =   " "
            Top             =   3025
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "AED_AC_L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   42
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   37
            Top             =   3025
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   31
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   69
            Text            =   " "
            Top             =   277
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "SALE_AC_L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   30
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   31
            Top             =   277
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   39
            Left            =   2940
            MaxLength       =   35
            TabIndex        =   72
            Text            =   " "
            Top             =   2109
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "BED_AC_L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   38
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   35
            Top             =   2109
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   45
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   71
            Text            =   " "
            Top             =   3483
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "SALE_AC_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   32
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   32
            Top             =   720
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   33
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   146
            Text            =   " "
            Top             =   735
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CHARITY_AC_L"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   34
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   33
            Top             =   1193
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   35
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   29
            Text            =   " "
            Top             =   1193
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CHARITY_AC_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   36
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   34
            Top             =   1651
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_INVTYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   37
            Left            =   2925
            MaxLength       =   35
            TabIndex        =   62
            Text            =   " "
            Top             =   1651
            Width           =   4470
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "AED_AC_IS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   44
            Left            =   1800
            MaxLength       =   6
            TabIndex        =   38
            Top             =   3483
            Width           =   1095
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Others  A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   55
            Left            =   120
            TabIndex        =   193
            Top             =   6300
            Width           =   840
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "ARE1  A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   47
            Left            =   105
            TabIndex        =   182
            Top             =   5383
            Width           =   795
         End
         Begin VB.Label Label1 
            Caption         =   "ARE1  RG23C A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   48
            Left            =   105
            TabIndex        =   181
            Top             =   5820
            Width           =   1590
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Handling Charges A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   49
            Left            =   105
            TabIndex        =   178
            Top             =   4925
            Width           =   1590
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "HS Cess A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   43
            Left            =   120
            TabIndex        =   165
            Top             =   4467
            Width           =   945
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "EDU Cess A/C"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   42
            Left            =   120
            TabIndex        =   163
            Top             =   4009
            Width           =   1065
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Sales A/c Inter State"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   29
            Left            =   135
            TabIndex        =   128
            Top             =   803
            Width           =   1485
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "A.E.D A/C InterState"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   23
            Left            =   135
            TabIndex        =   101
            Top             =   3551
            Width           =   1485
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "A.E.D A/C Local"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   24
            Left            =   135
            TabIndex        =   100
            Top             =   3093
            Width           =   1185
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "B.E. D A/C InterSate"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   25
            Left            =   135
            TabIndex        =   99
            Top             =   2635
            Width           =   1485
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Charity A/C InterState"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   26
            Left            =   135
            TabIndex        =   98
            Top             =   1719
            Width           =   1545
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "B.E. D A/C Local"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   27
            Left            =   135
            TabIndex        =   97
            Top             =   2177
            Width           =   1230
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Charity A/C Local "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   28
            Left            =   135
            TabIndex        =   96
            Top             =   1261
            Width           =   1290
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Sales A/c Local"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   30
            Left            =   150
            TabIndex        =   95
            Top             =   345
            Width           =   1140
         End
      End
      Begin VB.Frame Frame2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   120
         TabIndex        =   68
         Top             =   3660
         Width           =   7560
         Begin VB.Frame Frame6 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   1680
            TabIndex        =   174
            Top             =   2280
            Width           =   1905
            Begin VB.OptionButton Opt_ZeroN 
               Caption         =   "No"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   1020
               TabIndex        =   176
               Top             =   150
               Width           =   555
            End
            Begin VB.OptionButton Opt_ZeroY 
               Caption         =   "Yes"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   120
               TabIndex        =   175
               Top             =   150
               Width           =   615
            End
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   9
            ItemData        =   "InvType.frx":4F91
            Left            =   3645
            List            =   "InvType.frx":4F9B
            Style           =   2  'Dropdown List
            TabIndex        =   171
            Top             =   930
            Width           =   1095
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   8
            ItemData        =   "InvType.frx":4FA8
            Left            =   6090
            List            =   "InvType.frx":4FB2
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   930
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "hscess"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   70
            Left            =   6105
            MaxLength       =   6
            TabIndex        =   161
            Text            =   " "
            Top             =   960
            Width           =   855
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "DECLARATION"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   480
            Index           =   49
            Left            =   1635
            MaxLength       =   300
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   30
            Top             =   1755
            Width           =   5595
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   26
            Left            =   2625
            MaxLength       =   35
            TabIndex        =   67
            Top             =   1380
            Width           =   4590
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "TC_CODE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   27
            Left            =   1635
            MaxLength       =   6
            TabIndex        =   28
            Text            =   " "
            Top             =   1365
            Width           =   960
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   6
            ItemData        =   "InvType.frx":4FBF
            Left            =   3645
            List            =   "InvType.frx":4FC9
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   540
            Width           =   1095
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   5
            ItemData        =   "InvType.frx":4FD6
            Left            =   1635
            List            =   "InvType.frx":4FE0
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   555
            Width           =   1095
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   2
            ItemData        =   "InvType.frx":4FED
            Left            =   1635
            List            =   "InvType.frx":4FF7
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   180
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "FA_TRANSFER"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   24
            Left            =   1650
            MaxLength       =   6
            TabIndex        =   131
            Text            =   " "
            Top             =   210
            Width           =   855
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "TAX"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   47
            Left            =   1650
            MaxLength       =   6
            TabIndex        =   134
            Text            =   "W"
            Top             =   585
            Width           =   855
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CHARITY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   48
            Left            =   3690
            MaxLength       =   6
            TabIndex        =   135
            Text            =   " "
            Top             =   555
            Width           =   855
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   3
            ItemData        =   "InvType.frx":5004
            Left            =   3645
            List            =   "InvType.frx":500E
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   180
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "DUTY"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   25
            Left            =   3675
            MaxLength       =   6
            TabIndex        =   132
            Top             =   180
            Width           =   855
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   4
            ItemData        =   "InvType.frx":501B
            Left            =   6090
            List            =   "InvType.frx":5025
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   165
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CESS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   46
            Left            =   6090
            MaxLength       =   6
            TabIndex        =   133
            Text            =   " "
            Top             =   180
            Width           =   800
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   7
            ItemData        =   "InvType.frx":5032
            Left            =   6090
            List            =   "InvType.frx":503C
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   525
            Width           =   1095
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "educess"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   66
            Left            =   6090
            MaxLength       =   6
            TabIndex        =   155
            Text            =   " "
            Top             =   555
            Width           =   855
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "HandlingCharges"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   79
            Left            =   3675
            MaxLength       =   6
            TabIndex        =   172
            Text            =   " "
            Top             =   960
            Width           =   855
         End
         Begin VB.Label Label3 
            Caption         =   "Zero Value allowed for Invoice"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   465
            Left            =   180
            TabIndex        =   173
            Top             =   2370
            Width           =   1485
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Handling Charges"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   390
            Index           =   46
            Left            =   2880
            TabIndex        =   170
            Top             =   915
            Width           =   675
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "HS Cess"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   41
            Left            =   5025
            TabIndex        =   160
            Top             =   1005
            Width           =   615
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Edu. Cess"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   37
            Left            =   5025
            TabIndex        =   154
            Top             =   615
            Width           =   720
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Declaration"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   10
            Left            =   180
            TabIndex        =   145
            Top             =   1725
            Width           =   810
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Transaction Code"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   21
            Left            =   180
            TabIndex        =   94
            Top             =   1425
            Width           =   1260
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Charity"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   9
            Left            =   2880
            TabIndex        =   91
            Top             =   600
            Width           =   480
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Duty"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   8
            Left            =   2880
            TabIndex        =   90
            Top             =   240
            Width           =   330
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cess"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   6
            Left            =   5025
            TabIndex        =   89
            Top             =   225
            Width           =   345
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tax"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   5
            Left            =   180
            TabIndex        =   88
            Top             =   615
            Width           =   270
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "FA Transfer"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   4
            Left            =   180
            TabIndex        =   87
            Top             =   240
            Width           =   825
         End
      End
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3225
         Index           =   0
         Left            =   120
         TabIndex        =   81
         Top             =   390
         Width           =   7560
         Begin VB.TextBox txtfields1 
            DataField       =   "divgrp"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   69
            Left            =   4680
            MaxLength       =   2
            TabIndex        =   20
            ToolTipText     =   "Please Give Group No For Document No Generation  FOR  DIVISION "
            Top             =   2760
            Width           =   1125
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEXNoGrp"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   68
            Left            =   4680
            MaxLength       =   2
            TabIndex        =   19
            ToolTipText     =   "Please Give Group No For Document No Generation"
            Top             =   2280
            Width           =   1125
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "DocNoGrp"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   67
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   18
            ToolTipText     =   "Please Give Group No For Document No Generation"
            Top             =   2280
            Width           =   1125
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "INV_TYPE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   0
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   11
            Top             =   240
            Width           =   645
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Cex_ref_cy"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   13
            Top             =   615
            Width           =   645
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "CEX_ref_csy"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   4
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   14
            Top             =   990
            Width           =   645
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "cex_ref_ncsy"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   6
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   15
            Top             =   1380
            Width           =   645
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   7
            Left            =   2340
            MaxLength       =   25
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   1380
            Width           =   5010
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   5
            Left            =   2340
            MaxLength       =   25
            TabIndex        =   121
            TabStop         =   0   'False
            Top             =   990
            Width           =   5010
         End
         Begin VB.TextBox txtfields1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   3
            Left            =   2340
            MaxLength       =   25
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   615
            Width           =   5010
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "Description"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   1
            Left            =   2340
            MaxLength       =   25
            TabIndex        =   12
            Top             =   225
            Width           =   5010
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   1
            ItemData        =   "InvType.frx":5049
            Left            =   4275
            List            =   "InvType.frx":5053
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1725
            Width           =   1140
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   0
            ItemData        =   "InvType.frx":5060
            Left            =   1620
            List            =   "InvType.frx":5079
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1755
            Width           =   1680
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "INV_CAT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   22
            Left            =   1620
            MaxLength       =   2
            TabIndex        =   129
            Top             =   1770
            Width           =   855
         End
         Begin VB.TextBox txtfields1 
            DataField       =   "FINAL_INVOICE"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   23
            Left            =   4515
            MaxLength       =   2
            TabIndex        =   130
            Top             =   1725
            Width           =   855
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   7560
            Y1              =   2160
            Y2              =   2160
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Division Document Number Generation Group"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   40
            Left            =   120
            TabIndex        =   158
            Top             =   2760
            Width           =   3765
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CEX Document No Generation"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   390
            Index           =   39
            Left            =   3240
            TabIndex        =   157
            Top             =   2280
            Width           =   1395
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Document No Generation"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   390
            Index           =   38
            Left            =   120
            TabIndex        =   156
            Top             =   2280
            Width           =   1335
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Final Invoice"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   3345
            TabIndex        =   93
            Top             =   1800
            Width           =   900
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Invoice Category"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   11
            Left            =   180
            TabIndex        =   92
            Top             =   1800
            Width           =   1200
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "NCSY -Invoice Ref."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   180
            TabIndex        =   86
            Top             =   1455
            Width           =   1395
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CSY -Invoice Ref."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   180
            TabIndex        =   85
            Top             =   1065
            Width           =   1275
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "CY-Invoice Ref."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   180
            TabIndex        =   84
            Top             =   675
            Width           =   1125
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   " Invoice Type"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   180
            TabIndex        =   82
            Top             =   300
            Width           =   975
         End
      End
   End
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5100
      Index           =   1
      Left            =   720
      TabIndex        =   75
      Top             =   1440
      Visible         =   0   'False
      Width           =   8865
      Begin VB.CommandButton lovcancel 
         Cancel          =   -1  'True
         Caption         =   "&Cancel"
         DownPicture     =   "InvType.frx":50D2
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4740
         Picture         =   "InvType.frx":54B4
         Style           =   1  'Graphical
         TabIndex        =   61
         Top             =   4080
         Width           =   1185
      End
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "InvType.frx":5887
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3000
         Picture         =   "InvType.frx":5C6D
         Style           =   1  'Graphical
         TabIndex        =   60
         Top             =   4080
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3255
         Left            =   840
         TabIndex        =   59
         Top             =   600
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   5741
         ForeColor       =   -2147483635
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
         TabIndex        =   136
         Top             =   135
         Width           =   8760
      End
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00FFC0C0&
      Caption         =   "Help"
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8400
      MouseIcon       =   "InvType.frx":6033
      MousePointer    =   99  'Custom
      TabIndex        =   159
      ToolTipText     =   "Example Invoice Type With  Document No Generation Group Nos"
      Top             =   7080
      Width           =   1095
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Commercial Invoice Type"
      ForeColor       =   &H00C00000&
      Height          =   345
      Left            =   1560
      TabIndex        =   83
      Top             =   885
      Width           =   3255
   End
End
Attribute VB_Name = "InvType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim WithEvents shiftRS As Recordset
Attribute shiftRS.VB_VarHelpID = -1
Dim DB As Connection
Dim Opt As String
Dim Rs As New Recordset
Dim rs1 As New Recordset
Dim rs3 As New Recordset
Dim RS2 As New Recordset
Dim FLG As String
Dim rs4 As New Recordset
Dim rsCommand1 As New Recordset
Dim rep As Report.ReportView
Dim tabIndex As Integer
Dim a As Integer
Dim I As Integer
Public act1 As String
Dim rsg As Recordset
Sub LOOKUPGL_TYPE(ByVal txtid As Integer)
      
On Error GoTo LOOKUPGL_TYPE_Error

    LookUp.clear = True
    LookUp.query = "SELECT glcode""Code"",glhead""Description"" FROM fa_glmas"
    LookUp.DefCol = "DESCRIPTION"
    LookUp.ALIGN = "1500,3500"
    LookUp.Caption = "Type Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        Select Case txtid
            Case 30, 32, 34, 36, 38, 40, 42, 44
                txtFields1(txtid).Text = LookUp.Fields(0)
                txtFields1(txtid + 1).Text = LookUp.Fields(1)
                'LSTFRME.Visible = False
                'SSTab1.Visible = True
                'Buttonframe.Enabled = True
                If Not txtid = 44 Then
                    txtFields1(txtid + 2).SetFocus
                End If
        End Select
        LookUp.clear = True
   Else
           'LSTFRME.Visible = False
            'SSTab1.Visible = True
            'Buttonframe.Enabled = True
            txtFields1(txtid).SetFocus
            LookUp.clear = True
    End If


Exit Sub
LOOKUPGL_TYPE_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure LOOKUPGL_TYPE of Form InvType", vbInformation, head
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error Resume Next
If Not (adoPrimaryRS.EOF Or adoPrimaryRS.BOF) Then
    If Not IsNull(adoPrimaryRS("SALE_AC_L")) And Not Trim(adoPrimaryRS("SALE_AC_L")) = "" Then
    Call setName(adoPrimaryRS("SALE_AC_L"), 30)
    Else
    txtFields1(31).Text = " "
    txtFields1(30).Text = " "
    End If
    If Not IsNull(adoPrimaryRS("SALE_AC_IS")) And Not Trim(adoPrimaryRS("SALE_AC_IS")) = "" Then
        Call setName(adoPrimaryRS("SALE_AC_IS"), 32)
    Else
        txtFields1(32).Text = " "
        txtFields1(33).Text = " "
    End If

    If Not IsNull(adoPrimaryRS("CHARITY_AC_L")) And Not Trim(adoPrimaryRS("CHARITY_AC_L")) = "" Then
        Call setName(adoPrimaryRS("CHARITY_AC_L"), 34)
    Else
        txtFields1(35).Text = " "
        txtFields1(34).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("CHARITY_AC_IS")) And Not Trim(adoPrimaryRS("CHARITY_AC_IS")) = "" Then
        Call setName(adoPrimaryRS("CHARITY_AC_IS"), 36)
    Else
        txtFields1(37).Text = " "
        txtFields1(36).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("BED_AC_L")) And Not Trim(adoPrimaryRS("BED_AC_L")) = "" Then
        Call setName(adoPrimaryRS("BED_AC_L"), 38)
    Else
        txtFields1(39).Text = " "
        txtFields1(48).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("BED_AC_IS")) And Not Trim(adoPrimaryRS("BED_AC_IS")) = "" Then
        Call setName(adoPrimaryRS("BED_AC_IS"), 40)
    Else
        txtFields1(41).Text = " "
        txtFields1(40).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("AED_AC_L")) And Not Trim(adoPrimaryRS("AED_AC_L")) = "" Then
        Call setName(adoPrimaryRS("AED_AC_L"), 42)
    Else
        txtFields1(43).Text = " "
        txtFields1(42).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("AED_AC_IS")) And Not Trim(adoPrimaryRS("AED_AC_IS")) = "" Then
        Call setName(adoPrimaryRS("AED_AC_IS"), 44)
    Else
        txtFields1(45).Text = " "
        txtFields1(44).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("FREIGHT_AC")) And Not Trim(adoPrimaryRS("FREIGHT_AC")) = "" Then
        Call setName(adoPrimaryRS("FREIGHT_AC"), 50)
    Else
        txtFields1(51).Text = " "
        txtFields1(50).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("CESS_AC_L")) And Not Trim(adoPrimaryRS("CESS_AC_L")) = "" Then
        Call setName(adoPrimaryRS("CESS_AC_L"), 52)
    Else
        txtFields1(53).Text = " "
        txtFields1(52).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("CESS_AC_IS")) And Not Trim(adoPrimaryRS("CESS_AC_IS")) = "" Then
        Call setName(adoPrimaryRS("CESS_AC_IS"), 54)
    Else
        txtFields1(55).Text = " "
        txtFields1(54).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("CST_AC")) And Not Trim(adoPrimaryRS("CST_AC")) = "" Then
        Call setName(adoPrimaryRS("CST_AC"), 56)
    Else
        txtFields1(57).Text = " "
        txtFields1(56).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("INS_AC")) And Not (adoPrimaryRS("INS_AC")) = "" Then
        Call setName(adoPrimaryRS("INS_AC"), 58)
    Else
        txtFields1(59).Text = " "
        txtFields1(58).Text = " "
    End If
                
    If Not IsNull(adoPrimaryRS("INS_AC")) And Not Trim(adoPrimaryRS("INS_AC")) = "" Then
        Call setName(adoPrimaryRS("LSC_AC"), 60)
    Else
        txtFields1(61).Text = " "
        txtFields1(60).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("TAX_AC")) And Not Trim(adoPrimaryRS("TAX_AC")) = "" Then
        Call setName(adoPrimaryRS("TAX_AC"), 62)
    Else
        txtFields1(63).Text = " "
        txtFields1(62).Text = " "
    End If
        
    If Not IsNull(adoPrimaryRS("RNDOFF_AC")) And Not Trim(adoPrimaryRS("RNDOFF_AC")) = "" Then
        Call setName(adoPrimaryRS("RNDOFF_AC"), 64)
    Else
        txtFields1(65).Text = " "
        txtFields1(64).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("EDUCess_AC")) And Not Trim(adoPrimaryRS("EDUCess_AC")) = "" Then
        Call setName(adoPrimaryRS("EDUCess_AC"), 71)
    Else
        txtFields1(71).Text = " "
        txtFields1(72).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("HSCess_AC")) And Not Trim(adoPrimaryRS("HSCess_AC")) = "" Then
        Call setName(adoPrimaryRS("HSCess_AC"), 73)
    Else
        txtFields1(73).Text = " "
        txtFields1(74).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("TCS_AC")) And Not Trim(adoPrimaryRS("TCS_AC")) = "" Then
        Call setName(adoPrimaryRS("TCS_AC"), 75)
    Else
        txtFields1(75).Text = " "
        txtFields1(76).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("Packing_Charges_AC")) And Not Trim(adoPrimaryRS("Packing_Charges_AC")) = "" Then
        Call setName(adoPrimaryRS("Packing_Charges_AC"), 77)
    Else
        txtFields1(77).Text = " "
        txtFields1(78).Text = " "
    End If
     If Not IsNull(adoPrimaryRS("ARE1_AC")) And Not Trim(adoPrimaryRS("ARE1_AC")) = "" Then
        Call setName(adoPrimaryRS("ARE1_AC"), 81)
    Else
        txtFields1(81).Text = " "
        txtFields1(82).Text = " "
    End If
     If Not IsNull(adoPrimaryRS("ARE1RG_AC")) And Not Trim(adoPrimaryRS("ARE1RG_AC")) = "" Then
        Call setName(adoPrimaryRS("ARE1RG_AC"), 83)
    Else
        txtFields1(83).Text = " "
        txtFields1(84).Text = " "
    End If
    If Not IsNull(adoPrimaryRS("Hand_ACc")) And Not Trim(adoPrimaryRS("Hand_ACc")) = "" Then
        Call setName(adoPrimaryRS("Hand_ACc"), 85)
    Else
        txtFields1(85).Text = " "
        txtFields1(86).Text = " "
    End If
   If Not IsNull(adoPrimaryRS("EConTCSAC")) And Not Trim(adoPrimaryRS("EConTCSAC")) = "" Then
        Call setName(adoPrimaryRS("EConTCSAC"), 87)
    Else
        txtFields1(87).Text = " "
        txtFields1(88).Text = " "
    End If
    
   If Not IsNull(adoPrimaryRS("HSonTCSAC")) And Not Trim(adoPrimaryRS("HSonTCSAC")) = "" Then
        Call setName(adoPrimaryRS("HSonTCSAC"), 96)
    Else
        txtFields1(96).Text = " "
        txtFields1(97).Text = " "
    End If
     
    If Not IsNull(adoPrimaryRS("AdjustmentAC")) And Not Trim(adoPrimaryRS("AdjustmentAC")) = "" Then
        Call setName(adoPrimaryRS("AdjustmentAC"), 90)
    Else
        txtFields1(90).Text = " "
        txtFields1(91).Text = " "
    End If
    If Not IsNull(adoPrimaryRS("ITAC")) And Not Trim(adoPrimaryRS("ITAC")) = "" Then
        Call setName(adoPrimaryRS("ITAC"), 92)
    Else
        txtFields1(92).Text = " "
        txtFields1(93).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("ITSCAC")) And Not Trim(adoPrimaryRS("ITSCAC")) = "" Then
        Call setName(adoPrimaryRS("ITSCAC"), 94)
    Else
        txtFields1(94).Text = " "
        txtFields1(95).Text = " "
    End If
    
    If Not IsNull(adoPrimaryRS("Others_AC")) And Not Trim(adoPrimaryRS("Others_AC")) = "" Then
        Call setName(adoPrimaryRS("Others_AC"), 98)
    Else
        txtFields1(98).Text = " "
        txtFields1(99).Text = " "
    End If
    
    
'    Dim DipRs As Recordset
'    If Not IsNull(adoPrimaryRS("EDUCess_AC")) And Not Trim(adoPrimaryRS("EDUCess_AC")) = "" Then
'        Set DipRs = New Recordset
'        DipRs.Open "Select GlCode,GlHead from FA_GLMas where GLCode='" & adoPrimaryRS("EDUCess_AC") & "'", DB, adOpenStatic
'        If Not DipRs.EOF Then
'            txtfields1(71).Text = DipRs("GLCode")
'            txtfields1(72).Text = DipRs("GlHead")
'        Else
'            txtfields1(71).Text = " "
'            txtfields1(72).Text = " "
'        End If
'    End If
'
'    If Not IsNull(adoPrimaryRS("HSCess_AC")) And Not Trim(adoPrimaryRS("HSCess_AC")) = "" Then
'        Set DipRs = New Recordset
'        DipRs.Open "Select GlCode,GlHead from FA_GLMas where GLCode='" & adoPrimaryRS("HSCess_AC") & "'", DB, adOpenStatic
'        If Not DipRs.EOF Then
'            txtfields1(73).Text = DipRs("GLCode")
'            txtfields1(74).Text = DipRs("GlHead")
'        Else
'            txtfields1(73).Text = " "
'            txtfields1(74).Text = " "
'        End If
'    End If
    
'    If Not IsNull(adoPrimaryRS("TCS_AC")) And Not Trim(adoPrimaryRS("TCS_AC")) = "" Then
'        Set DipRs = New Recordset
'        DipRs.Open "Select GlCode,GlHead from FA_GLMas where GLCode='" & adoPrimaryRS("TCS_AC") & "'", DB, adOpenStatic
'        If Not DipRs.EOF Then
'            txtfields1(75).Text = DipRs("GLCode")
'            txtfields1(76).Text = DipRs("GlHead")
'        Else
'            txtfields1(75).Text = " "
'            txtfields1(76).Text = " "
'        End If
'    End If
    
'    If Not IsNull(adoPrimaryRS("Packing_Charges_AC")) And Not Trim(adoPrimaryRS("Packing_Charges_AC")) = "" Then
'        Set DipRs = New Recordset
'        DipRs.Open "Select GlCode,GlHead from FA_GLMas where GLCode='" & adoPrimaryRS("Packing_Charges_AC") & "'", DB, adOpenStatic
'        If Not DipRs.EOF Then
'            txtfields1(77).Text = DipRs("GLCode")
'            txtfields1(78).Text = DipRs("GlHead")
'        Else
'            txtfields1(77).Text = " "
'            txtfields1(78).Text = " "
'        End If
'    End If
    
    If Not IsNull(adoPrimaryRS("CEX_REF_CY")) And Not Trim(adoPrimaryRS("CEX_REF_CY")) = "" Then
        txtFields1(2).Text = adoPrimaryRS("CEX_REF_CY")
        Call setName1(adoPrimaryRS("CEX_REF_CY"), 2)
    Else
        txtFields1(3).Text = "  "
    End If
    If Trim(adoPrimaryRS("CEX_REF_CY")) = "" Then
            txtFields1(3).Text = ""
    End If
    If Not IsNull(adoPrimaryRS("CEX_REF_CSY")) Then
        Call setName1(adoPrimaryRS("CEX_REF_CSY"), 4)
    Else
        txtFields1(5).Text = " "
    End If
    If Trim(adoPrimaryRS("CEX_REF_CSY")) = "" Then
            txtFields1(5).Text = ""
    End If
    
    If Not IsNull(adoPrimaryRS("CEX_REF_NCSY")) Then
        Call setName1(adoPrimaryRS("CEX_REF_NCSY"), 6)
    Else
        txtFields1(7).Text = " "
    End If
    If Trim(adoPrimaryRS("CEX_REF_NCSY")) = "" Then
            txtFields1(7).Text = ""
    End If
    If Not IsNull(adoPrimaryRS("TC_CODE")) Then
        Set Rs = New Recordset
        Rs.Open "select tchead  from fa_tcmas where tc='" & adoPrimaryRS("TC_CODE") & "'", DB, adOpenDynamic, adLockBatchOptimistic
        If Not Rs.EOF Then
            txtFields1(26).Text = Rs(0)
        End If
    Else
        txtFields1(26).Text = " "
    End If
       If adoPrimaryRS("FINAL_INVOICE") = "Y" Then
              Combo1(1).Text = "YES"
       Else
              Combo1(1).Text = "NO"
       End If
       If adoPrimaryRS("FA_TRANSFER") = "Y" Then
              Combo1(2).Text = "YES"
      Else
              Combo1(2).Text = "NO"
       End If
       If adoPrimaryRS("DUTY") = "Y" Then
              Combo1(3).Text = "YES"
      Else
              Combo1(3).Text = "NO"
      End If
      
      If adoPrimaryRS("TAX") = "Y" Then
              Combo1(5).Text = "YES"
      Else
              Combo1(5).Text = "NO"
      End If
      
      If adoPrimaryRS("HSCESS") = "Y" Then
              Combo1(8).Text = "YES"
      Else
              Combo1(8).Text = "NO"
      End If
      
      If adoPrimaryRS("CHARITY") = "Y" Then
              Combo1(6).Text = "YES"
      Else
              Combo1(6).Text = "NO"
      End If
      If adoPrimaryRS("HandlingCharges") = "Y" Then
              Combo1(9).Text = "YES"
      Else
              Combo1(9).Text = "NO"
      End If
      If adoPrimaryRS("CESS") = "Y" Then
              Combo1(4).Text = "YES"
      Else
              Combo1(4).Text = "NO"
       End If
       
       If adoPrimaryRS("EDUCESS") = "Y" Then
              Combo1(7).Text = "YES"
      Else
              Combo1(7).Text = "NO"
       End If
       
       If adoPrimaryRS("INV_CAT") = "D" Then
              Combo1(0).Text = "D-Domestic"
       End If
      If adoPrimaryRS("INV_CAT") = "E" Then
              Combo1(0).Text = "E-Export"
      End If
      If adoPrimaryRS("INV_CAT") = "C" Then
              Combo1(0).Text = "C-Consignment"
      End If
      If adoPrimaryRS("INV_CAT") = "T" Then
              Combo1(0).Text = "T-Depot"
      End If
      If adoPrimaryRS("INV_CAT") = "P" Then
              Combo1(0).Text = "P-Process"
      End If
      If adoPrimaryRS("INV_CAT") = "J" Then
              Combo1(0).Text = "J-Conversion"
      End If
      If adoPrimaryRS("zero_accept_flg") = "Y" Then
         Opt_ZeroY.value = True
      Else
         Opt_ZeroN.value = True
      End If
''      If adoPrimaryRS("INV_CAT") = "W" Then
''              Combo1(0).Text = "W-Job Work"
''      End If
       End If
       
 Set Rs = New Recordset
        Rs.Open "select COUNT(*)  from ig_param where FA_LINK='Y' and divcode = '" & divcode & "'", DB, adOpenStatic
        If Rs(0) > 0 Then
            SSTab1.TabEnabled(1) = True
            SSTab1.TabEnabled(2) = True
            SSTab1.Tab = 0
        Else
            SSTab1.TabEnabled(1) = False
            SSTab1.TabEnabled(2) = False
            SSTab1.Tab = 0
        End If
        Set rs1 = New Recordset
        rs1.Open "select count(*) from ig_param where sale_transfer='I' and divcode = '" & divcode & "'", DB, adOpenStatic
        If rs1(0) = 0 Then
            Dim I As Integer
                For I = 30 To 37
                    txtFields1(I).Enabled = False
                Next
        Else
            Dim k As Integer
            For k = 30 To 37
                txtFields1(k).Enabled = True
            Next
        End If
        Set RS2 = New Recordset
        RS2.Open "select count(*)  from ig_param where DUTY_TRANSFER ='I' and divcode = '" & divcode & "'", DB, adOpenStatic
        If RS2(0) = 0 Then
            Dim j As Integer
            For j = 38 To 43
                txtFields1(j).Enabled = False
            Next
        Else
            Dim l As Integer
            For l = 38 To 43
                txtFields1(l).Enabled = True
            Next
        End If
        Set rs3 = New Recordset
       rs3.Open "select count(*) from ig_param where tax_transfer='I' and divcode = '" & divcode & "'", DB, adOpenStatic
       If rs3(0) = 0 Then
            txtFields1(62).Enabled = False
            txtFields1(63).Enabled = False
            txtFields1(60).Enabled = False
            txtFields1(61).Enabled = False
            txtFields1(56).Enabled = False
            txtFields1(57).Enabled = False
        Else
            txtFields1(62).Enabled = True
            txtFields1(63).Enabled = True
            txtFields1(60).Enabled = True
            txtFields1(61).Enabled = True
            txtFields1(56).Enabled = True
            txtFields1(57).Enabled = True
        End If
        Set Rs = New Recordset
        Rs.Open "Select Count(*) from ig_param where FA_LINK='Y' and divcode = '" & divcode & "'", DB, adOpenStatic
        If Rs(0) > 0 Then
            txtFields1(26).Enabled = True
            txtFields1(27).Enabled = True
        Else
            txtFields1(26).Enabled = False
            txtFields1(27).Enabled = False
        End If
            
    
End Sub

Private Sub BUTTON_Click(Index As Integer)
On Error GoTo BUTTON_Click_Error

  Select Case Index
  Case 13
        Dim CryInvTyp As clsCrystal
           Set CryInvTyp = New clsCrystal
           
           Set CryInvTyp.cryRept = Cry_ScrapInvoiceTyp_Setup
           
           CryInvTyp.CrystalPrint
           CrystalReport1.Reset
           CrystalReport1.Connect = connectstring
           CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
           
           CrystalReport1.ParameterFields(0) = "@Divcode;" & divcode & ""
           
           CrystalReport1.WindowShowPrintSetupBtn = True
           CrystalReport1.WindowShowSearchBtn = True
           CrystalReport1.WindowState = crptMaximized
           SendKeys "{ENTER}"
           CrystalReport1.Action = 1
           CrystalReport1.PrinterCopies = 1
           Screen.MousePointer = 0
  Case 0
                ' Addition
                Opt = "add"
                Screen.MousePointer = 11
                desc.Caption = "Addition"
                SSTab1.Enabled = True
                stbar.Panels(2).Text = "Addition"
                DB.BeginTrans
                Set adoPrimaryRS = New Recordset
                adoPrimaryRS.Open "select DIVCODE,user_id,entdate,INV_TYPE,DESCRIPTION,CEX_REF_CY,CEX_REF_CSY,CEX_REF_NCSY,FA_TRANSFER,DUTY,TAX,CHARITY,CESS,FINAL_INVOICE,INV_CAT,TC_CODE,SALE_AC_L,SALE_AC_IS,TAX_AC,LSC_AC,CST_AC,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS,CHARITY_AC_L,CHARITY_AC_IS,CESS_AC_L,CESS_AC_IS,FREIGHT_AC,INS_AC,RNDOFF_AC,educess,DocNogrp,CEXNoGrp,DIVGRP,HSCESS,EDUCess_AC,HSCess_AC,TCS_AC,Packing_Charges_AC,HandlingCharges,ARE1_AC,ARE1RG_AC,ZerO_Accept_Flg,Hand_ACC,EConTCSAC,HSonTCSAC,AdjustmentAC,ITAC,ITSCAC,others_ac,CGST_AC,SGST_AC,IGST_AC from ig_invtype where divcode = '" & divcode & "' and 1=2", DB, adOpenStatic, adLockOptimistic
                Call bindcontls
                Call empcontls
                adoPrimaryRS.AddNew
                Call adddelmod(BUTTON)
                Screen.MousePointer = 0
                Dim n As Integer
                For n = 0 To 6
                    Combo1(n).Visible = True
                Next
                act1 = "n"
                Call ENABLCONTLS
                SSTab1.Tab = 0
                Screen.MousePointer = 0
                txtFields1(22).Locked = True
                txtFields1(23).Locked = True
                txtFields1(24).Locked = True
                txtFields1(25).Locked = True
                txtFields1(46).Locked = True
                txtFields1(47).Locked = True
                txtFields1(70).Locked = True
                txtFields1(48).Locked = True
                txtFields1(49).Text = ""
                Frame1(0).Enabled = True
                Frame4.Enabled = True
                Frame5.Enabled = True
                Frame2.Enabled = True
                Call Locking
                Set Rs = New Recordset
                    Rs.Open "select count(*) from ig_param where fa_link='N' and divcode = '" & divcode & "'", DB, adOpenStatic
                    If Rs(0) = 0 Then
                        Combo1(2).Text = "NO"
                    Else
                        Combo1(2).Text = "YES"
                    End If
                txtFields1(0).SetFocus
                
 Case 1
           ' Modification
              If Record_Exists("IG_INVTYPE where divcode ='" & divcode & "'") = False Then Exit Sub
              Opt = "mod"
              desc.Caption = "Modification"
              SSTab1.Enabled = True
              stbar.Panels(2).Text = "Modification"
'              Screen.MousePointer = 11
'              SSTab1.Visible = False
              DB.BeginTrans
'              Frame3(1).ZOrder
'              Frame3(1).Visible = True
              ''Buttonframe.Enabled = False
'              listlb.Caption = "Invoice Type Listing"
'              Ksldesc1.conn = connectstring
'              Ksldesc1.Table = "IG_invtype WHERE DIVCODE='" & divcode & "'"
'              Ksldesc1.listfield1 = "INV_TYPE"
'              Ksldesc1.listfield2 = "DESCRIPTION"
'              Ksldesc1.SetFocus
                
              stbar.Panels(2).Text = "Select Invoice type  from the List"
              Call adddelmod(BUTTON)
              Call ENABLCONTLS
              Call empcontls
              Frame1(0).Enabled = True
              Frame4.Enabled = True
              Frame5.Enabled = True
              Frame2.Enabled = True
              Dim p As Integer
                For p = 0 To 6
                    Combo1(p).Visible = True
                Next
                act1 = "n"
            Screen.MousePointer = 0
            txtFields1(0).Locked = True
            txtFields1(1).Locked = True
            txtFields1(22).Locked = True
            txtFields1(23).Locked = True
            txtFields1(24).Locked = True
            txtFields1(25).Locked = True
            txtFields1(46).Locked = True
            txtFields1(47).Locked = True
            txtFields1(70).Locked = True
            txtFields1(48).Locked = True
            txtFields1(27).Locked = False
            txtFields1(61).Locked = True

              Call MODLOOKUP
              

 Case 2
             'Deletion
             If Record_Exists("IG_INVTYPE where divcode ='" & divcode & "'") = False Then Exit Sub
              Opt = "del"
              desc.Caption = "Deletion"
'              Screen.MousePointer = 11
'              SSTab1.Enabled = True
              stbar.Panels(2).Text = "Deletion"
              'SSTab1.Visible = False
              DB.BeginTrans
'              Frame3(1).ZOrder
'              Frame3(1).Visible = True
'              Buttonframe.Enabled = False
'              listlb.Caption = "Invoice Type Listing"
'              Ksldesc1.conn = connectstring
'              Ksldesc1.Table = "IG_invtype"
'              Ksldesc1.listfield1 = "INV_TYPE  WHERE DIVCODE='" & divcode & "'"
'              Ksldesc1.listfield2 = "DESCRIPTION"
'              Ksldesc1.SetFocus
              stbar.Panels(2).Text = "Select Invoice type  from the List"
              Call adddelmod(BUTTON)
              Call disablcontls
              Call MODLOOKUP
              Screen.MousePointer = 0

 Case 3
 'Report
    If Record_Exists("IG_INVTYPE where divcode ='" & divcode & "'") = False Then Exit Sub
    Set rep = New Report.ReportView
            a = FreeFile
            Dim pg As Integer
            Dim co As Integer
            Dim pl As Integer
            Dim c As Integer
            pl = 55         'page length
            pg = 1
            co = 0
            'Open "c:\invoice.txt" For Output As #a
             Open KALFOLDERDATA & "\invoice.TXT" For Output As #a
            Call header(pg, co)
            For I = 1 To Rs.RecordCount
            Print #a, Space(5) + Padr(Rs(0), 13, " ") & Padr(Rs(1), 26, " ") & Space(3) & Padr(Rs(2), 10, " ") & Space(2) & Padr(Rs(3), 11, " ") & Space(2) & Padr(Rs(4), 12, " ") & Space(2) & Padr(Rs(5), 17, " ") & Space(2) & Padr(Rs(6), 15, " ") & Space(2) & Padr(Rs(7), 11, " ") & Space(2) & Padr(Rs(8), 5, " ") & Space(2) & Padr(Rs(9), 5, " ") & Space(2) & Padr(Rs(10), 8, " ") & Space(2) & Padr(Rs(11), 5, " ") & Space(2) & Padr(IIf(Rs(12) = 0, "", Rs(12)), 13, " ")
                c = c + 1
                    If c > pagelen Then
                        Print #a, Chr(12)
                        pg = pg + 1
                        c = 0
                        Call header(pg, co)
                    End If
                Rs.MoveNext
            Next
            Print #a, Space(5) + String(173, "-")
            Print #a, Chr(12)
            Close #a
'            Open "c:\invoice.bat" For Output As #a
'            Print #a, "cd\"
'            Print #a, "c:"
'            Print #a, "cd\"
'            Print #a, "type invoice.txt > prn"
'            Close #a
'            REP.txtfile = "c:\invoice.txt"
'            REP.Batfile = "c:\invoice.bat"

             a = FreeFile
            Call KALBATPROCESS("invoice")

 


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

        End If
        
         
  Case 9
       'Save
       
       ' On Error GoTo saveError
        Screen.MousePointer = 11
        
        If Opt = "add" Then
                Screen.MousePointer = 11
                txtFields1(22).Text = Left(Combo1(0).Text, 1)
                txtFields1(23).Text = Left(Combo1(1).Text, 1)
                txtFields1(24).Text = Left(Combo1(2).Text, 1)
                txtFields1(25).Text = Left(Combo1(3).Text, 1)
                txtFields1(46).Text = Left(Combo1(4).Text, 1)
                txtFields1(47).Text = Left(Combo1(5).Text, 1)
                txtFields1(70).Text = Left(Combo1(8).Text, 1)
                txtFields1(48).Text = Left(Combo1(6).Text, 1)
                txtFields1(66).Text = Left(Combo1(7).Text, 1)
                txtFields1(79).Text = Left(Combo1(9).Text, 1)
        End If
        
        If Opt = "add" Or Opt = "mod" Then
            If txtFields1(0).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Invoice Type  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Invoice Code"
                txtFields1(0).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(22).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Invoice Category  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Invoice Code"
                Combo1(0).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(1).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Description  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please enter the Description"
                txtFields1(1).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(23).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Final Invoice  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Final Invoice "
                Combo1(1).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(46).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Cess  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the cess "
                Combo1(4).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(100).Text = "" Then
                SSTab1.Tab = 0
                MsgBox " Cgst cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the cgst "
                Combo1(5).SetFocus
                Screen.MousePointer = 0
                Exit Sub
                
            ElseIf txtFields1(102).Text = "" Then
                SSTab1.Tab = 0
                MsgBox " Sgst cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the sgst "
                Combo1(5).SetFocus
                Screen.MousePointer = 0
                Exit Sub
                
            ElseIf txtFields1(104).Text = "" Then
                SSTab1.Tab = 0
                MsgBox " Cgst cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the csgt "
                Combo1(5).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(70).Text = "" Then
                SSTab1.Tab = 0
                MsgBox " HsCess  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the HsCess "
                Combo1(8).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(48).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Charity  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Final Invoice "
                Combo1(6).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(79).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Handling Charges cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Final Invoice "
                Combo1(9).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(66).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Edu Cess cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Final Invoice "
                Combo1(6).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(25).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "Duty  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Duty "
                Combo1(3).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf txtFields1(24).Text = "" Then
                SSTab1.Tab = 0
                MsgBox "FA Transfer  cannot be empty", vbInformation, head
                stbar.Panels(2).Text = "Please select the Fa transfer "
                Combo1(2).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf Trim(txtFields1(67).Text) = "" Then
                SSTab1.Tab = 0
                MsgBox "Documnet No Generation Field Can Not be empty", vbInformation, head
                stbar.Panels(2).Text = "Please Enter Group Number"
                txtFields1(67).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf Trim(txtFields1(68).Text) = "" Then
                SSTab1.Tab = 0
                MsgBox "CEX Documnet No Generation Field Can Not be empty", vbInformation, head
                stbar.Panels(2).Text = "Please Enter Group Number"
                txtFields1(68).SetFocus
                Screen.MousePointer = 0
                Exit Sub
            ElseIf Trim(txtFields1(69).Text) = "" Then
                Set rsg = New Recordset
                rsg.Open "SELECT ISNULL(DIVGRP_NOGEN_FLG,'N')DIVGRP FROM IG_PARAM WHERE DIVCODE='" & divcode & "'", DB, adOpenStatic
                If rsg(0) = "Y" Then
                    SSTab1.Tab = 0
                    MsgBox "DIVISION Documnet No Generation Field Can Not be empty", vbInformation, head
                    stbar.Panels(2).Text = "Please Enter Group Number"
                    txtFields1(69).SetFocus
                    Screen.MousePointer = 0
                    Exit Sub
                Else
                    txtFields1(69) = ""
                End If
            End If
            
            If Opt = "add" Then
                adoPrimaryRS("DIVCODE") = divcode
                adoPrimaryRS("user_id") = usrid
                adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
                adoPrimaryRS("educess") = txtFields1(66)
                adoPrimaryRS("tc_code") = Val(txtFields1(27).Text)
                adoPrimaryRS("Docnogrp") = Val(txtFields1(67).Text)
                adoPrimaryRS("CexNogrp") = Val(txtFields1(68).Text)
                adoPrimaryRS("DIVGRP") = txtFields1(69).Text
                If Opt_ZeroY.value = True Then
                   adoPrimaryRS("zero_accept_flg") = "Y"
                Else
                   adoPrimaryRS("zero_accept_flg") = "N"
                End If
                
                adoPrimaryRS.UpdateBatch adAffectAll
                'db.Execute ("INSERT INTO IG_DOCCONTROL VALUES('" & divcode & "','" & YearNo & "','I','" & txtFields1(0).Text & "','" & txtFields1(1).Text & "',1,0 )")
            
                DB.Execute ("INSERT INTO IG_DOCCONTROL VALUES('" & divcode & "','" & YearNo & "','I','" & txtFields1(0).Text & "','" & txtFields1(1).Text & "',1,0," & Val(txtFields1(67).Text) & "," & Val(txtFields1(68).Text) & ",0,'" & txtFields1(69).Text & "',0,0,0)")
                DB.CommitTrans
                Screen.MousePointer = 0
                stbar.Panels(2).Text = "Record Saved Successfully"
                MsgBox " Record Saved Successfully", vbInformation, head
                SSTab1.Tab = 0
                Call empcontls
                Call QUERY_MODE
                BUTTON(0).Enabled = True
                BUTTON(0).SetFocus
                Exit Sub
                End If
    End If
      If Opt = "mod" Then
          txtFields1(0).Locked = True
          adoPrimaryRS("divcode") = divcode
          adoPrimaryRS("user_id") = usrid
          adoPrimaryRS("educess") = txtFields1(66)
          adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
          adoPrimaryRS("tc_code") = Val(txtFields1(27).Text)
          adoPrimaryRS("Docnogrp") = Val(txtFields1(67).Text)
          adoPrimaryRS("CexNogrp") = Val(txtFields1(68).Text)
          adoPrimaryRS("DIVGRP") = txtFields1(69).Text
          If Opt_ZeroY.value = True Then
            adoPrimaryRS("zero_accept_flg") = "Y"
          Else
            adoPrimaryRS("zero_accept_flg") = "N"
          End If
          
          adoPrimaryRS.UpdateBatch adAffectAll
          
          
          DB.Execute "Update ig_doccontrol set divgrp='" & adoPrimaryRS("divgrp") & "',cexNogrp=" & adoPrimaryRS("CexNogrp") & ",docnogrp=" & adoPrimaryRS("docnogrp") & " where doc_ref='" & txtFields1(0).Text & "' and year_no='" & Right(Year(yfdate), 2) & "' and divcode='" & divcode & "'"
          
          Set rsg = New Recordset
          rsg.Open "SELECT  DOC_TYPE,MAX(ISNULL(LAST_NO,0)),MAX(ISNULL(CEX_LASTNO,0)) FROM IG_DOCCONTROL WHERE YEAR_NO='" & Right(yfdate, 2) & "' AND DOC_TYPE IN ('B','C','I','E') AND DIVCODE='" & divcode & "' AND cexNogrp=" & adoPrimaryRS("CexNogrp") & " AND docnogrp=" & adoPrimaryRS("docnogrp") & " GROUP BY DOC_TYPE", DB, adOpenStatic
          
          
          While Not rsg.EOF
                DB.Execute "UPDATE IG_DOCCONTROL SET LAST_NO=" & rsg(1) & ",CEX_LASTNO=" & rsg(2) & " WHERE DOC_TYPE='" & rsg(0) & "' AND doc_ref='" & txtFields1(0).Text & "' and year_no='" & Right(Year(yfdate), 2) & "' and divcode='" & divcode & "'"
                rsg.MoveNext
          Wend
          
          DB.CommitTrans
          Screen.MousePointer = 0
          stbar.Panels(2).Text = "Record Modified Successfully"
          MsgBox "Record Modified Successfully", vbInformation, head
          SSTab1.Tab = 0
          Call QUERY_MODE
          BUTTON(0).Enabled = True
          BUTTON(0).SetFocus
          Exit Sub
      End If
      
      If Opt = "del" Then
            On Error GoTo delerr
            DB.Execute ("delete from IG_invtype where inv_type='" & txtFields1(0).Text & "' and divcode='" & divcode & "'")
            'db.Execute ("delete from ig_doccontrol where DOC_REF='" & txtFields1(0).Text & "'  and divcode='" & divcode & "' ")
            DB.Execute ("delete from ig_doccontrol where DOC_REF='" & txtFields1(0).Text & "'  and divcode='" & divcode & "'")
            DB.CommitTrans
            Screen.MousePointer = 0
            stbar.Panels(2).Text = "Record Deleted Successfully"
            MsgBox "Record Deleted Successfully", vbInformation, head
            Call QUERY_MODE
            BUTTON(0).Enabled = True
            BUTTON(0).SetFocus
            Exit Sub
      End If
     Opt = "qry"

delerr:
    If CStr(Mid$(err.Description, InStr(err.Description, "ORA") + 4, 5)) = "02292" Then
        MsgBox "This product is in use.Cannot delete record.", vbInformation, head
        Opt = "del"
        'BUTTON_Click (10)
    End If
    If err = -2147217900 Then
        MsgBox "This unit code cannot be deleted as dependencies exist", vbInformation, head
        Call QUERY_MODE
        DB.RollbackTrans
        Screen.MousePointer = 0
        Exit Sub
    End If

Case 10
        'CANCEL
        
        desc.Caption = "Query"
        Screen.MousePointer = 11
        Select Case Opt
            Case "add"
                DB.RollbackTrans
                stbar.Panels(2).Text = "Operation Canceled"
            Case "mod"
                DB.RollbackTrans
                stbar.Panels(2).Text = "Operation Canceled"
            Case "del"
                DB.RollbackTrans
                stbar.Panels(2).Text = "Operation Canceled"
        End Select
        Opt = " "
        Call QUERY_MODE
        Call cancl(BUTTON, 1)
        Call NEWFORM(BUTTON, GSNO)
        Screen.MousePointer = 0
 Case 11
        
  Unload Me

 End Select


Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form InvType", vbInformation, head
End Sub
Private Sub Combo1_Change(Index As Integer)
On Error GoTo Combo1_Change_Error

Select Case Index
    
    Case 0
            txtFields1(22).Text = Left(Combo1(0).Text, 1)
    Case 1
            txtFields1(23).Text = Left(Combo1(1).Text, 1)
    Case 2
           txtFields1(24).Text = Left(Combo1(2).Text, 1) 'Fa_transfer
    Case 3
            txtFields1(25).Text = Left(Combo1(3).Text, 1)
    Case 4
            txtFields1(46).Text = Left(Combo1(4).Text, 1)
    Case 5
            txtFields1(47).Text = Left(Combo1(5).Text, 1)
    Case 6
            txtFields1(48).Text = Left(Combo1(6).Text, 1)
    Case 7
            txtFields1(66).Text = Left(Combo1(7).Text, 1)
    Case 8
            txtFields1(70).Text = Left(Combo1(8).Text, 1)
    Case 9
            txtFields1(79).Text = Left(Combo1(9).Text, 1)
End Select


Exit Sub
Combo1_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_Change of Form InvType", vbInformation, head
End Sub

Private Sub Combo1_Click(Index As Integer)
On Error GoTo Combo1_Click_Error

Select Case Index
    
    Case 0
            txtFields1(22).Text = Left(Combo1(0).Text, 1)
    Case 1
            txtFields1(23).Text = Left(Combo1(1).Text, 1)
    Case 2
           txtFields1(24).Text = Left(Combo1(2).Text, 1) 'Fa_transfer
    Case 3
            txtFields1(25).Text = Left(Combo1(3).Text, 1)
    Case 4
            txtFields1(46).Text = Left(Combo1(4).Text, 1)
    Case 5
            txtFields1(47).Text = Left(Combo1(5).Text, 1)
    Case 6
            txtFields1(48).Text = Left(Combo1(6).Text, 1)
    Case 7
            txtFields1(66).Text = Left(Combo1(7).Text, 1)
    Case 8
            txtFields1(70).Text = Left(Combo1(8).Text, 1)
    Case 9
            txtFields1(79).Text = Left(Combo1(9).Text, 1)
End Select


Exit Sub
Combo1_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_Click of Form InvType", vbInformation, head
End Sub

Private Sub Combo1_GotFocus(Index As Integer)
On Error GoTo Combo1_GotFocus_Error

If Opt = "add" Or Opt = "mod" Then
Select Case Index
    Case 0
            stbar.Panels(2).Text = "Select the Invoice category from the combobox"
    Case 1
            stbar.Panels(2).Text = "Select the FinalInvoice from the combobox"
    Case 2
            stbar.Panels(2).Text = "Select the FA Transfer from the combobox"
    Case 3
            stbar.Panels(2).Text = "Select the Duty from the combobox"
    Case 4
            stbar.Panels(2).Text = "Select the Cess from the combobox"
    Case 5
            stbar.Panels(2).Text = "Select the Tax from the combobox"
    Case 6
            stbar.Panels(2).Text = "Select Charity from the combobox"
    Case 6
            stbar.Panels(2).Text = "Select Handling Charges from the combobox"
End Select

End If


Exit Sub
Combo1_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_GotFocus of Form InvType", vbInformation, head
End Sub

Private Sub Combo1_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo Combo1_KeyPress_Error

Select Case Index
    Case 0 To 6
                KeyAscii = 0
    Case 9
                KeyAscii = 0
End Select


Exit Sub
Combo1_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_KeyPress of Form InvType", vbInformation, head
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo Form_KeyDown_Error

  If KeyCode = vbKeyA And Shift = 2 Then
    If BUTTON(0).Enabled = True Then
        Call BUTTON_Click(0)
    End If
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
    If BUTTON(1).Enabled = True Then
        Call BUTTON_Click(1)
    End If
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
    If BUTTON(2).Enabled = True Then
        Call BUTTON_Click(2)
    End If
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
    If BUTTON(3).Enabled = True Then
        Call BUTTON_Click(3)
    End If
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
    If BUTTON(4).Enabled = True Then
        Call BUTTON_Click(4)
    End If
    ElseIf KeyCode = vbKeyLeft And Shift = 2 Then
    If BUTTON(5).Enabled = True Then
        Call BUTTON_Click(5)
    End If
    ElseIf KeyCode = vbKeyDown And Shift = 2 Then
    If BUTTON(6).Enabled = True Then
        Call BUTTON_Click(6)
    End If
    ElseIf KeyCode = vbKeyUp And Shift = 2 Then
    If BUTTON(7).Enabled = True Then
        Call BUTTON_Click(7)
    End If
     ElseIf KeyCode = vbKeyRight And Shift = 2 Then
     If BUTTON(8).Enabled = True Then
        Call BUTTON_Click(8)
    End If
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
    If BUTTON(9).Enabled = True Then
        Call BUTTON_Click(9)
    End If
    ElseIf KeyCode = vbKeyBack And Shift = 2 Then
    If BUTTON(10).Enabled = True Then
        Call BUTTON_Click(10)
    End If
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
    If BUTTON(11).Enabled = True Then
        Call BUTTON_Click(11)
    End If
    ElseIf KeyCode = vbKeyP And Shift = 2 Then
    If BUTTON(12).Enabled = True Then
        Call BUTTON_Click(12)
    End If
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
    ''    Call BUTTON_Click(13)
    End If



Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown of Form InvType", vbInformation, head

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
'MsgBox KeyAscii
End Sub
Private Sub Form_Load()
On Error GoTo Form_Load_Error

    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Modify (Ctrl M)"
    BUTTON(2).ToolTipText = "Delete (Ctrl D)"
    BUTTON(3).ToolTipText = "List (Ctrl L)"
    'BUTTON(4).ToolTipText = "Find (Ctrl F)"
    BUTTON(5).ToolTipText = "First Record (Ctrl Left)"
    BUTTON(6).ToolTipText = "Next Record (Ctrl Down)"
    BUTTON(7).ToolTipText = "Previous Record (Ctrl Up)"
    BUTTON(8).ToolTipText = "Last Record (Ctrl Right)"
    BUTTON(9).ToolTipText = "Save (Ctrl S)"
    BUTTON(10).ToolTipText = "Cancel (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
        
        
        Set Rs = New Recordset
        Set rs1 = New Recordset
        Set RS2 = New Recordset
        Set rs3 = New Recordset
        Set DB = New Connection
        DB.CursorLocation = adUseClient
        DB.Open connectstring
        DATLAB.Caption = pdate
        Opt = "qry"
        Call QUERY_MODE
        stbar.Panels(1).Text = head
        txtFields1(22).Locked = True
        txtFields1(23).Locked = True
        txtFields1(24).Locked = True
        txtFields1(25).Locked = True
        txtFields1(46).Locked = True
        txtFields1(47).Locked = True
        txtFields1(70).Locked = True
        txtFields1(48).Locked = True
        txtFields1(66).Locked = True


Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form InvType", vbInformation, head
        
End Sub
Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

Opt = " "
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SELECT INV_TYPE,DESCRIPTION,CEX_REF_CY,CEX_REF_CSY,CEX_REF_NCSY,FA_TRANSFER,DUTY,TAX,CHARITY,CESS,FINAL_INVOICE,INV_CAT,DECLARATION,TC_CODE,SALE_AC_L,SALE_AC_IS,TAX_AC,LSC_AC,CST_AC,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS,CHARITY_AC_L,CHARITY_AC_IS,CESS_AC_L,CESS_AC_IS,FREIGHT_AC,INS_AC,RNDOFF_AC,educess,docnogrp,CEXNoGrp,divgrp,HSCESS,EDUCess_AC,HSCess_AC,TCS_AC,Packing_Charges_AC,HandlingCharges,ARE1_AC,ARE1RG_AC,zero_accept_flg,Hand_ACc,EConTCSAC,HSonTCSAC,AdjustmentAC,ITAC,ITSCAC,others_ac,CGST_AC,SGST_AC,IGST_AC FROM IG_INVTYPE where divcode = '" & divcode & "'", DB, adOpenStatic, adLockOptimistic
          If adoPrimaryRS.RecordCount = 0 Then
            MsgBox "No Records Found", vbInformation, head
         End If
                  
        Call bindcontls
      
            desc.Caption = "Query"
            stbar.Panels(2).Text = "Query"
        If adoPrimaryRS.RecordCount > 0 Then
       '' Call NEWFORM(BUTTON)
        Call NEWFORM(BUTTON, GSNO)
        Else
           '' Call norecfound(BUTTON, 68)
        End If
        Call disablcontls
        Frame1(0).Enabled = False
        Frame4.Enabled = False
        Frame5.Enabled = False
        Frame2.Enabled = False
        'SSTab1.Enabled = False
        stbar.Panels(2).Text = "Total Records : " & adoPrimaryRS.RecordCount


Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form InvType", vbInformation, head
End Sub
Public Sub bindcontls()
    On Error Resume Next
    Dim c As TextBox
    For Each c In Me.txtFields1
        Set c.DataSource = adoPrimaryRS
    Next
End Sub

Public Sub disablcontls()
            Dim T As Control
On Error GoTo disablcontls_Error

            For Each T In Me.Controls
            If TypeOf T Is TextBox Then
                T.Locked = True
            End If
            Next


Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form InvType", vbInformation, head

End Sub
Public Sub ENABLCONTLS()
            Dim T As Control
On Error GoTo ENABLCONTLS_Error

            For Each T In Me.Controls
            If TypeOf T Is TextBox Then
                T.Locked = False
            End If
            Next
Dim c As Control
Dim V As Integer
Dim U As Integer
txtFields1(3).Locked = True
txtFields1(5).Locked = True
txtFields1(7).Locked = True
txtFields1(26).Locked = True
txtFields1(27).Locked = False
For U = 31 To 45 Step 2
    txtFields1(U).Locked = True
Next
For V = 31 To 45 Step 2
    txtFields1(V).Locked = True
Next


Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form InvType", vbInformation, head

End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

        If Opt = "add" Then
        stbar.Panels(2).Text = "Addition"
        End If
        Buttonframe.Enabled = True
        Frame3(1).Visible = False
        SSTab1.Visible = True
        txtFields1(tabIndex).Text = ""
        'txtfields1(tabIndex + 2).SetFocus
        If Opt = "mod" Or Opt = "del" Then
                If Ksldesc1.listfield1 = "INV_TYPE" Then
                stbar.Panels(2).Text = "Operation Cancelled"
                Screen.MousePointer = vbHourglass
                Frame1(0).Enabled = True
                DB.RollbackTrans
                Call QUERY_MODE
                Screen.MousePointer = vbArrow
                BUTTON(0).Enabled = True
                BUTTON(0).SetFocus
                End If
                    
        End If
                
        act1 = "n"


Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form InvType", vbInformation, head
End Sub

Private Sub lovok_Click()
On Error Resume Next
    Buttonframe.Enabled = True
    SSTab1.Visible = True
    Buttonframe.Enabled = True
    If ((Opt = "mod" Or Opt = "del") And (Ksldesc1.listfield1 <> "GLCODE") And (Ksldesc1.listfield1 <> "CEX_INVTYPE")) Then
        Screen.MousePointer = vbHourglass
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select *  from   ig_invtype where inv_type='" & Ksldesc1.Code & "' and divcode='" & divcode & "'", DB, adOpenStatic, adLockOptimistic
        Call bindcontls
        Call adddelmod(BUTTON)
        Screen.MousePointer = vbArrow
        Frame3(1).Visible = False
        act1 = "n" 'ravi
        If Opt = "del" Then
        stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
        BUTTON(9).SetFocus
        Else
        txtFields1(1).Locked = False
        txtFields1(1).SetFocus
        Call Locking
        End If
        Exit Sub
    End If
    If Opt = "add" Or Opt = "mod" Then
        Select Case tabIndex
                Case 30, 32, 34, 36, 38, 40, 42, 44
                     Set Rs = New Recordset
                     Rs.Open "select glcode,glhead from fa_glmas where glcode='" & Ksldesc1.Code & "'", DB, adOpenDynamic, adLockBatchOptimistic
                     txtFields1(tabIndex).Text = Rs("glcode")
                     txtFields1(tabIndex + 1).Text = Rs("glhead")
                     Frame3(1).Visible = False
                     act1 = "n"
                     If tabIndex <> 44 Then
                     txtFields1(tabIndex + 2).SetFocus
                     End If
                Case 50, 52, 54, 56, 58, 60, 62, 64
                     Set Rs = New Recordset
                     Rs.Open "select glcode,glhead from fa_glmas where glcode='" & Ksldesc1.Code & "'", DB, adOpenDynamic, adLockBatchOptimistic
                     txtFields1(tabIndex).Text = Rs("glcode")
                     txtFields1(tabIndex + 1).Text = Rs("glhead")
                     Frame3(1).Visible = False
                     act1 = "n"
                     If tabIndex <> 64 Then
                     txtFields1(tabIndex + 2).SetFocus
                     End If
                     If tabIndex = 64 Then
                       SSTab1.Tab = 0
                     End If
                Case 2, 4, 6
                    Set Rs = New Recordset
                    txtFields1(tabIndex).Text = ""
                    Rs.Open "select cex_invtype,description from ig_cexinvtype where divcode = '" & divcode & "' and cex_invtype='" & Ksldesc1.Code & "'", DB, adOpenDynamic, adLockBatchOptimistic
                    txtFields1(tabIndex).Text = Rs(0)
                    txtFields1(tabIndex + 1).Text = Rs(1)
                    If tabIndex <> 6 Then
                        txtFields1(tabIndex + 2).SetFocus
                    Else
                        Combo1(0).SetFocus
                    End If
                    Frame3(1).Visible = False
                    act1 = "n"
                Case 27
                    Set Rs = New Recordset
                    Rs.Open "select tc,tchead from fa_tcmas where tc='" & Ksldesc1.Code & "'", DB, adOpenDynamic, adLockBatchOptimistic
                    txtFields1(tabIndex).Text = Rs("tc")
                    txtFields1(tabIndex - 1).Text = Rs(1)
                    SSTab1.Tab = 0
                    txtFields1(26).SetFocus
                    Frame3(1).Visible = False
                    act1 = "n"
         End Select
    End If
    If Opt = "mod" Then
        stbar.Panels(2).Text = ""
        ElseIf Opt = "del" Then
        stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
    ElseIf Opt = "add" Then
        act1 = "n"
        
    End If
    Frame3(1).Visible = False
End Sub

Private Sub txtFields1_GotFocus(Index As Integer)
On Error GoTo txtFields1_GotFocus_Error

If Opt = "add" Or Opt = "mod" Then
Select Case Index
    Case 0
        stbar.Panels(2).Text = "Enter the Invoicetype maximum of 2 characters"
    Case 1
        stbar.Panels(2).Text = "Enter the description in maximum of 25 characters"
    Case 30, 32, 34, 36, 38, 40, 42, 44, 50, 52, 54, 56, 58, 60, 62, 64, 100, 102, 104
        stbar.Panels(2).Text = "Enter the glcode in maximum of 6 characters"
    Case 2, 4, 6
        stbar.Panels(2).Text = "Enter the invoice reference in maximum of 2 characters"
    Case 27
        stbar.Panels(2).Text = "Enter the transaction code maximum of 2 charaters"
    Case 49
        stbar.Panels(2).Text = "Enter the description "
End Select
End If


Exit Sub
txtFields1_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_GotFocus of Form InvType", vbInformation, head
End Sub


Private Sub txtFields1_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo txtFields1_KeyPress_Error

Select Case Index
    Case 0, 2, 4, 6
        Call ToAlphanum(txtFields1(Index), 2, KeyAscii)
    Case 1, 3, 5, 7
        Call ToAlphanum(txtFields1(Index), 25, KeyAscii)
    Case 67, 68, 69
        Call ToNum(txtFields1(Index), 5, KeyAscii)
    Case 27
            Call ToNum(txtFields1(Index), 2, KeyAscii)
    Case 30, 32, 34, 36, 38, 40, 42, 44, 71, 73, 85, 81, 83, 50, 52, 54, 56, 58, 60, 62, 64, 77, 90, 75, 87, 96, 92, 94, 64, 98, 100, 102, 104
            Call ToNum(txtFields1(Index), txtFields1(Index).MaxLength, KeyAscii)
End Select


Exit Sub
txtFields1_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_KeyPress of Form InvType", vbInformation, head
End Sub

Private Sub txtFields1_LostFocus(Index As Integer)
On Error GoTo ErrorLine_txtFields1_LostFocus
'MsgBox ""
If Opt = "add" Or Opt = "mod" Then
'            If Frame3(1).Visible = True Then
'                If act1 = "y" Then ksldesc1.SetFocus
'            End If
Select Case Index
        Case 2, 4, 6
                If Trim(txtFields1(Index).Text) <> "" Then
                    Set rs1 = New Recordset
                    rs1.Open "SELECT CEX_INVTYPE""Type"",Description  FROM IG_CEXINVTYPE where Divcode='" & divcode & "' and CEX_INVTYPE = '" & Trim(txtFields1(Index).Text) & "'", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtFields1(Index).Text = rs1("type")
                        txtFields1(Index + 1).Text = rs1("Description")
                        txtFields1(Index + 2).SetFocus
                        Exit Sub
                    Else
                        LookUp.clear = True
                        LookUp.query = "SELECT CEX_INVTYPE""Type"",Description  FROM IG_CEXINVTYPE where Divcode='" & divcode & "'"
                        LookUp.DefCol = "Type"
                        LookUp.ALIGN = "1500,4000"
                        LookUp.Caption = "Commercial InvoiceType Listing"
                        LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            txtFields1(Index).Text = LookUp.Fields(0)
                            txtFields1(Index + 1).Text = LookUp.Fields(1)
                            If Index <> 6 Then txtFields1(Index + 2).SetFocus
                            LookUp.clear = True
                        Else
                            txtFields1(Index).Text = ""
                            txtFields1(Index + 1).Text = ""
                            If Index <> 6 Then txtFields1(Index + 2).SetFocus
                        End If
                        Exit Sub
                    End If
                End If
        Case 27
         If Trim(txtFields1(27).Text) <> "" Then
                    Set rs1 = New Recordset
                    rs1.Open "SELECT tc""Code"",tchead""Description"" FROM fa_tcmas where tc = '" & Trim(txtFields1(27).Text) & "'", DB, adOpenStatic
                    If rs1.RecordCount > 0 Then
                        txtFields1(27).Text = rs1("code")
                        txtFields1(26).Text = rs1("Description")
                        txtFields1(49).SetFocus
                        Exit Sub
                    Else
                        LookUp.clear = True
                        LookUp.query = "SELECT tc""Code"",tchead""Description"" FROM fa_tcmas"
                        LookUp.DefCol = "Description"
                        LookUp.ALIGN = "1500,4000"
                        LookUp.Caption = "Type Listing"
                        LookUp.Show vbModal
                        If LookUp.Cancel = False Then
                            txtFields1(27).Text = LookUp.Fields(0)
                            txtFields1(26).Text = LookUp.Fields(1)
                            txtFields1(49).SetFocus
                            LookUp.clear = True
                        Else
                            txtFields1(Index).Text = ""
                            txtFields1(Index + 1).Text = ""
                            txtFields1(49).SetFocus
                        End If
                        Exit Sub
                    End If
                End If
        Case 30, 32, 34, 36, 38, 40, 42, 44
'         If Trim(txtfields1(Index).Text) <> "" Then
'                    Set rs1 = New Recordset
'                    rs1.Open "SELECT glcode""Code"",glhead""Description"" FROM fa_glmas where glcode = '" & Trim(txtfields1(Index).Text) & "'", DB, adOpenStatic
'                    If rs1.RecordCount > 0 Then
'                        txtfields1(Index).Text = rs1("code")
'                        txtfields1(Index + 1).Text = rs1("Description")
'                        If Index <> 44 Then txtfields1(Index + 2).SetFocus Else txtfields1(50).SetFocus: SSTab1.Tab = 2
'                        Exit Sub
'                    Else
'                        LookUp.clear = True
'                        LookUp.query = "SELECT glcode""Code"",glhead""Description"" FROM fa_glmas"
'                        LookUp.DefCol = "Description"
'                        LookUp.ALIGN = "1500,4000"
'                        LookUp.Caption = "Type Listing"
'                        LookUp.Show vbModal
'                        If LookUp.Cancel = False Then
'                            txtfields1(Index).Text = LookUp.Fields(0)
'                            txtfields1(Index + 1).Text = LookUp.Fields(1)
'                            If Index <> 44 Then txtfields1(Index + 2).SetFocus Else txtfields1(50).SetFocus: SSTab1.Tab = 2
'                            LookUp.clear = True
'                        Else
'                            txtfields1(Index).Text = ""
'                            txtfields1(Index + 1).Text = ""
'                            If Index <> 44 Then txtfields1(Index + 2).SetFocus Else txtfields1(50).SetFocus: SSTab1.Tab = 2
'                        End If
'                        Exit Sub
'                    End If
'                End If
        Case 50, 52, 54, 56, 58, 60, 62, 64
'                 If Trim(txtfields1(Index).Text) <> "" Then
'                    Set rs1 = New Recordset
'                    rs1.Open "SELECT glcode""Code"",glhead""Description"" FROM fa_glmas where glcode = '" & Trim(txtfields1(Index).Text) & "'", DB, adOpenStatic
'                    If rs1.RecordCount > 0 Then
'                        txtfields1(Index).Text = rs1("code")
'                        txtfields1(Index + 1).Text = rs1("Description")
'                        If Index <> 64 Then txtfields1(Index + 2).SetFocus Else BUTTON(9).SetFocus
'                        Exit Sub
'                    Else
'                        LookUp.clear = True
'                        LookUp.query = "SELECT glcode""Code"",glhead""Description"" FROM fa_glmas"
'                        LookUp.DefCol = "Description"
'                        LookUp.ALIGN = "1500,4000"
'                        LookUp.Caption = "Type Listing"
'                        LookUp.Show vbModal
'                        If LookUp.Cancel = False Then
'                            txtfields1(Index).Text = LookUp.Fields(0)
'                            txtfields1(Index + 1).Text = LookUp.Fields(1)
'                            If Index <> 64 Then txtfields1(Index + 2).SetFocus Else BUTTON(9).SetFocus
'                            LookUp.clear = True
'                        Else
'                            txtfields1(Index).Text = ""
'                            txtfields1(Index + 1).Text = ""
'                            If Index <> 64 Then txtfields1(Index + 2).SetFocus Else BUTTON(9).SetFocus
'                        End If
'                        Exit Sub
'                    End If
'                End If
    'Case 2, 4, 6
     '   Call txtFields1_Validate(Index, True)
     Case 26
            txtFields1(49).SetFocus
    Case 49
        If SSTab1.TabEnabled(2) = False Then
            BUTTON(9).SetFocus
            Exit Sub
        Else
            SSTab1.Tab = 1
'            txtfields1(30).SetFocus
        End If

    Case 98, 99
        SSTab1.Tab = 2
        txtFields1(50).SetFocus
    Case 64, 65
        SSTab1.Tab = 0
        If Opt = "add" Then
            Buttonframe.Enabled = True
            BUTTON(9).SetFocus
        End If

    Case 32, 34, 36, 38, 40, 42, 44, 50, 52, 54, 56, 58, 60, 62, 64, 100, 102, 104

    If Opt = "mod" Then
            If txtFields1(Index).Text = "" Then txtFields1(Index + 1).Text = ""
    End If

End Select
End If
Exit Sub
ErrorLine_txtFields1_LostFocus:

End Sub

Private Sub txtFields1_Validate(Index As Integer, Cancel As Boolean)
On Error GoTo txtFields1_Validate_Error

Cancel = False
If act1 = "n" Then
If Opt = "add" Or Opt = "mod" Then

                If Not (txtFields1(Index).Text = "") Then
                    txtFields1(Index).Text = UCase(txtFields1(Index).Text)
                End If
    
 Select Case Index
         Case 0
                If Trim(txtFields1(0).Text) = "" Then
                    MsgBox "Invoice Reference cannot be empty", vbInformation, head
                    SSTab1.Tab = 0
                    txtFields1(0).Text = ""
                    Cancel = True
                End If
                If Opt = "add" Then
                Set RS2 = New Recordset
                RS2.Open "select * from IG_INVTYPE where inv_type='" & txtFields1(0).Text & "' and divcode = '" & divcode & "'", DB, adOpenDynamic, adLockBatchOptimistic
                If RS2.RecordCount > 0 Then
                    MsgBox (" This Code already defined")
                    Cancel = True
                    txtFields1(0).Text = ""
                Exit Sub
                End If
                End If
        Case 1
                 If Trim(txtFields1(1).Text) = "" Then
                    MsgBox "Description cannot be empty", vbInformation, head
                    SSTab1.Tab = 0
                    txtFields1(1).Text = ""
                    Cancel = True
                 End If
                
'        Case 2, 4, 6
''                If Trim(txtfields1(Index).Text) = "" Then
''                    MsgBox "Invoice Type cannot be empty", vbInformation, head
''                    SSTab1.Tab = 0
''                    txtfields1(Index).Text = ""
''                    'Cancel = True
''                End If
'            If txtfields1(Index) <> "" Then
'               If Record_Exists("IG_CEXINVTYPE where divcode ='" & divcode & "'") = False Then Exit Sub
'                Set RS = New Recordset
'                RS.Open "SELECT COUNT(*) FROM  IG_CEXINVTYPE WHERE CEX_INVTYPE='" & txtfields1(Index).Text & "' and divcode = '" & divcode & "'", db, adOpenDynamic, adLockBatchOptimistic
'                If RS(0) = 0 Then
'                    Call MODLOOKUP
'                    act1 = "y"
'                    tabIndex = Index
'                Else
'                    Set RS1 = New Recordset
'                    RS1.Open "SELECT DESCRIPTION FROM IG_CEXINVTYPE WHERE CEX_INVTYPE='" & txtfields1(Index).Text & "' and divcode = '" & divcode & "'", db, adOpenDynamic, adLockBatchOptimistic
'                    txtfields1(Index + 1) = RS1("DESCRIPTION")
'                End If
'            Else
'                'Call MsgBox("Select any one of the Invoice Type from Look UP", vbInformation)
'                'txtfields1(Index).SetFocus
'                'Exit Sub
'            End If
'            If Trim(txtfields1(Index)) = "" Then
'                    txtfields1(Index + 1).Text = ""
'            End If
          
        Case 27
'                If Record_Exists("FA_TCMAS") = False Then Exit Sub
'                Set RS = New Recordset
'                If txtfields1(27).Text <> "" Then
'                RS.Open "SELECT COUNT(*) FROM  FA_TCMAS where tc='" & txtfields1(27).Text & "' ", db, adOpenDynamic, adLockBatchOptimistic
'                If RS(0) = 0 Then
'                    Frame3(1).Visible = True
'                    Frame3(1).ZOrder
'
'                    Buttonframe.Enabled = False
'                    listlb.Caption = "Transaction Code Listing"
'                    ksldesc1.Conn = connectstring
'                    ksldesc1.Table = "FA_TCMAS"
'                    ksldesc1.listfield1 = "cast(tc as varchar(4))"
'                    ksldesc1.listfield2 = "tchead"
'                    act1 = "y"
'                    ksldesc1.SetFocus
'                    tabIndex = Index
'
'                Else
'                    Set RS1 = New Recordset
'                    RS1.Open "SELECT TCHEAD FROM fa_tcmas WHERE tc='" & txtfields1(27).Text & "'", db, adOpenDynamic, adLockBatchOptimistic
'                    txtfields1(26) = RS1("tchead")
'
'                End If
'                Else
'                    Exit Sub
'                End If
'
'         Case 30, 32, 34, 36, 38, 40, 42, 44
'                If Trim(txtfields1(Index).Text) = "" Then Exit Sub
'                Set RS = New Recordset
'                RS.Open "SELECT COUNT(*) FROM  FA_glmas where glcode='" & txtfields1(Index).Text & "' ", db, adOpenDynamic, adLockBatchOptimistic
'                If RS(0) = 0 Then
'                    Frame3(1).Visible = True
'                    Frame3(1).ZOrder
'                    Buttonframe.Enabled = False
'                    listlb.Caption = "Glcode Listing"
'                    ksldesc1.Conn = connectstring
'                    ksldesc1.Table = "FA_GLMAS"
'                    ksldesc1.listfield1 = "GLCODE"
'                    ksldesc1.listfield2 = "GLHEAD"
'                    act1 = "y"
'                    ksldesc1.SetFocus
'                    tabIndex = Index
'
'                Else
'                    Set RS1 = New Recordset
'                    RS1.Open "SELECT glhead FROM fa_glmas WHERE glcode='" & txtfields1(Index).Text & "'", db, adOpenDynamic, adLockBatchOptimistic
'                    txtfields1(Index + 1) = RS1("glhead")
'                End If
        
            
'    Case 50, 52, 54, 56, 58, 60, 62, 64
'                If Trim(txtfields1(Index).Text) = "" Then Exit Sub
'                Set RS = New Recordset
'                RS.Open "SELECT COUNT(*) FROM  FA_glmas where glcode='" & txtfields1(Index).Text & "' ", db, adOpenDynamic, adLockBatchOptimistic
'                If RS(0) = 0 Then
'                    Frame3(1).Visible = True
'                    Frame3(1).ZOrder
'                    Buttonframe.Enabled = False
'                    listlb.Caption = "Glcode Listing"
'                    ksldesc1.Conn = connectstring
'                    ksldesc1.Table = "FA_GLMAS"
'                    ksldesc1.listfield1 = "GLCODE"
'                    ksldesc1.listfield2 = "GLHEAD"
'                    act1 = "y"
'                    ksldesc1.SetFocus
'                    tabIndex = Index
'                    txtfields1(Index).SetFocus
'                Else
'                    Set RS1 = New Recordset
'                    RS1.Open "SELECT glhead FROM fa_glmas WHERE glcode='" & txtfields1(Index).Text & "'", db, adOpenDynamic, adLockBatchOptimistic
'                    txtfields1(Index + 1) = RS1("glhead")
'                End If

    Case 30, 32, 34, 36, 38, 40, 42, 44, 71, 73, 75, 77, 50, 52, 54, 56, 58, 60, 62, 64, 81, 83, 85, 90, 87, 96, 92, 94, 98, 100, 102, 104
            Dim ChkRs As Recordset
            Set ChkRs = New Recordset
            ChkRs.Open "Select GlCode,glhead FROM fa_glmas where GlCode='" & txtFields1(Index).Text & "'", DB, adOpenStatic
            If Not ChkRs.EOF Then
                txtFields1(Index).Text = ChkRs("GlCode")
                txtFields1(Index + 1).Text = ChkRs("glhead")
            Else
                LookUp.clear = True
                LookUp.query = "Select GlCode,glhead FROM fa_glmas "
                LookUp.DefCol = "glhead"
                LookUp.Caption = "A/C Head Listing "
                LookUp.ALIGN = "1500,5000"
                LookUp.Show vbModal
                If LookUp.Cancel = False Then
                    txtFields1(Index).Text = LookUp.Fields(0)
                    txtFields1(Index + 1).Text = LookUp.Fields(1)
                Else
                    txtFields1(Index).Text = ""
                    txtFields1(Index + 1).Text = ""
                    Exit Sub
                End If
                
            End If
    
End Select
        End If
        End If


Exit Sub
txtFields1_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields1_Validate of Form InvType", vbInformation, head
    
End Sub


Public Sub setName(stringcode, Index)

    Dim st As String
    Dim I As Integer
On Error GoTo setName_Error

    I = 1
    I = Index + 1
    If IsNull(stringcode) And Trim(stringcode) = "" And Len(stringcode) = 0 Then Exit Sub
    st = stringcode
    If Len(stringcode) = 0 Then Exit Sub
    Set rs4 = New Recordset
    rs4.Open "select glhead from fa_glmas where glcode='" & st & "'", DB, adOpenDynamic, adLockBatchOptimistic
    txtFields1(I).Text = rs4("glhead")
    I = 0


Exit Sub
setName_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure setName of Form InvType", vbInformation, head
End Sub

Public Sub empcontls()
On Error Resume Next
txtFields1(3).Text = ""
txtFields1(5).Text = ""
txtFields1(7).Text = ""
txtFields1(26).Text = ""
txtFields1(31).Text = ""
txtFields1(33).Text = ""
txtFields1(35).Text = ""
txtFields1(37).Text = ""
txtFields1(39).Text = ""
txtFields1(41).Text = ""
txtFields1(43).Text = ""
txtFields1(45).Text = ""
txtFields1(51).Text = ""
txtFields1(53).Text = ""
txtFields1(55).Text = ""
txtFields1(57).Text = ""
txtFields1(59).Text = ""
txtFields1(61).Text = ""
txtFields1(63).Text = ""
txtFields1(65).Text = ""
End Sub

Public Sub setName1(STCODE, Index)
        Dim st As String
        Dim I As Integer
On Error GoTo setName1_Error

        I = 1
        I = Index + 1
        If IsNull(STCODE) Then Exit Sub
        st = STCODE
        Set rs3 = New Recordset
        rs3.Open "SELECT DESCRIPTION FROM IG_CEXINVTYPE WHERE CEX_INVTYPE='" & st & "' and divcode = '" & divcode & "'", DB, adOpenDynamic
        txtFields1(I).Text = rs3("DESCRIPTION")
        I = 0


Exit Sub
setName1_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure setName1 of Form InvType", vbInformation, head
End Sub


Public Sub header(pg As Integer, c As Integer)
            Dim Str As String
On Error GoTo header_Error

            Print #a,
            Print #a, Space(5) & Chr(27) & "E" & CENTRE(divname, 173, " ") & Chr(27) & "F"
            Str = CStr(Format(pdate, "dd/mm/yyyy")) + Space(2)
            Print #a, Space(5) + "InvoiceType Listing" + Space(131) + "Dt: " & Str + "Pg.:" + Padl(CStr(pg), 3, " ")
            
                Set Rs = New Recordset
                Rs.Open "select inv_type,description,isnull(cex_ref_cy,' '),isnull(cex_ref_csy,' '),isnull(cex_ref_ncsy,' '),case inv_cat when 'D' then 'Domestic' when 'E' then 'Export' when 'C' then 'Consignment' when 'T' then 'Depot'when 'P' then 'Process' when 'J' then 'Conversion' end inv_type,case final_invoice when 'Y' then 'Yes'when 'N' then 'No' end final_invoice,case fa_transfer when 'Y' then 'Yes'when 'N' then 'No' end fa_transfer,case duty when 'Y' then 'Yes'when 'N' then 'No' end duty,case cess when 'Y' then 'Yes'when 'N' then 'No' end cess,case charity when 'Y' then 'Yes'when 'N' then 'No' end charity,case tax when 'Y' then 'Yes'when 'N' then 'No' end Tax,isnull(tc_code,0),isnull(Docnogrp,1) as Docnogrp,isnull(CEXNoGrp,0),isnull(divgrp,'')divgrp,cexnogrp from ig_invtype where divcode = '" & divcode & "'", DB, adOpenStatic, adLockOptimistic
                If Rs.BOF Then
                    MsgBox "No records found for this month", vbInformation, head
                    Close #a
                    Exit Sub
                End If
                
            Print #a, Space(5) + String(173, "-")
            Print #a, Space(5) + "InvoiceType  Description                  CYInvoice   CSYInvoice   NCSYInvoice   InvoiceCategory    FinalInvoice     FaTransfer   Duty   Cess   Charity   Tax    Tc_code "
            Print #a, Space(5) + String(173, "-")

'Open "c:\unit.txt" For Output As #a
'          Print #a,
'          Print #a, Space(10) + Space(Round((120 - 2 * Len(divname)) / 2)) + Chr(14) + divname + Space(Round((173 - 2 * Len(divname)) / 2))
'          Print #a, Space(120)
'          STR = CStr(pdate) + Space(2)
'          Print #a, "Unit Listing" + Space(87) + STR + "Pg.No :" + Space(1) + CStr(pg)


Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form InvType", vbInformation, head

End Sub
Public Sub Locking()
On Error GoTo Locking_Error

txtFields1(31).Locked = True
txtFields1(33).Locked = True
txtFields1(35).Locked = True
txtFields1(37).Locked = True
txtFields1(39).Locked = True
txtFields1(41).Locked = True
txtFields1(43).Locked = True
txtFields1(45).Locked = True
txtFields1(51).Locked = True
txtFields1(53).Locked = True
txtFields1(55).Locked = True
txtFields1(57).Locked = True
txtFields1(59).Locked = True
txtFields1(61).Locked = True
txtFields1(63).Locked = True
txtFields1(65).Locked = True


Exit Sub
Locking_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Locking of Form InvType", vbInformation, head
End Sub

Sub MODLOOKUP()
On Error GoTo MODLOOKUP_Error

    LookUp.clear = True
    LookUp.query = "SELECT CEX_INVTYPE""Type"",Description  FROM IG_CEXINVTYPE where Divcode='" & divcode & "'"
    LookUp.DefCol = "Type"
    LookUp.ALIGN = "1500,4000"
    LookUp.Caption = "Commercial InvoiceType Listing"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        Buttonframe.Enabled = True
    SSTab1.Visible = True
    Buttonframe.Enabled = True
    Frame1(0).Enabled = True
    If ((Opt = "mod" Or Opt = "del")) Then
        Screen.MousePointer = vbHourglass
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "select *  from   ig_invtype where inv_type='" & LookUp.Fields(0) & "' and divcode='" & divcode & "'", DB, adOpenStatic, adLockOptimistic
        Call bindcontls
        Call adddelmod(BUTTON)
        Screen.MousePointer = vbArrow
        Frame3(1).Visible = False
        act1 = "n" 'ravi
        If Opt = "del" Then
        stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
        BUTTON(9).SetFocus
        Else
        Frame1(0).Enabled = True
        txtFields1(1).Locked = False
        txtFields1(1).SetFocus
        Call Locking
        End If
        Exit Sub
    End If
    If Opt = "add" Or Opt = "mod" Then
        Select Case tabIndex
                Case 30, 32, 34, 36, 38, 40, 42, 44, 85
                     Set Rs = New Recordset
                     Rs.Open "select glcode,glhead from fa_glmas where glcode='" & LookUp.Fields(0) & "'", DB, adOpenDynamic, adLockBatchOptimistic
                     txtFields1(tabIndex).Text = Rs("glcode")
                     txtFields1(tabIndex + 1).Text = Rs("glhead")
                     Frame3(1).Visible = False
                     act1 = "n"
                     If tabIndex <> 44 Then
                     txtFields1(tabIndex + 2).SetFocus
                     End If
                Case 50, 52, 54, 56, 58, 60, 62, 64
                     Set Rs = New Recordset
                     Rs.Open "select glcode,glhead from fa_glmas where glcode='" & LookUp.Fields(0) & "'", DB, adOpenDynamic, adLockBatchOptimistic
                     txtFields1(tabIndex).Text = Rs("glcode")
                     txtFields1(tabIndex + 1).Text = Rs("glhead")
                     Frame3(1).Visible = False
                     act1 = "n"
                     If tabIndex <> 64 Then
                     txtFields1(tabIndex + 2).SetFocus
                     End If
                     If tabIndex = 64 Then
                       SSTab1.Tab = 0
                     End If
                Case 2, 4, 6
                    Set Rs = New Recordset
                    txtFields1(tabIndex).Text = ""
                    Rs.Open "select cex_invtype,description from ig_cexinvtype where divcode = '" & divcode & "' and cex_invtype='" & LookUp.Fields(0) & "'", DB, adOpenDynamic, adLockBatchOptimistic
                    txtFields1(tabIndex).Text = Rs(0)
                    txtFields1(tabIndex + 1).Text = Rs(1)
                    If tabIndex <> 6 Then
                        txtFields1(tabIndex + 2).SetFocus
                    Else
                        Combo1(0).SetFocus
                    End If
                    Frame3(1).Visible = False
                    act1 = "n"
                Case 27
                    Set Rs = New Recordset
                    Rs.Open "select tc,tchead from fa_tcmas where tc='" & LookUp.Fields(0) & "'", DB, adOpenDynamic, adLockBatchOptimistic
                    txtFields1(tabIndex).Text = Rs("tc")
                    txtFields1(tabIndex - 1).Text = Rs(1)
                    SSTab1.Tab = 0
                    txtFields1(26).SetFocus
                    Frame3(1).Visible = False
                    act1 = "n"
         End Select
    End If
    If Opt = "mod" Then
        stbar.Panels(2).Text = ""
        ElseIf Opt = "del" Then
        stbar.Panels(2).Text = "Choose either SAVE or CANCEL Button"
    ElseIf Opt = "add" Then
        act1 = "n"
        
    End If
    Frame3(1).Visible = False
        
    Else
        Call BUTTON_Click(10)
    End If

Exit Sub
MODLOOKUP_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure MODLOOKUP ", vbInformation, head
End Sub


