VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmOutpass 
   Caption         =   "Scrap OutPass"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      Height          =   5070
      Left            =   10950
      TabIndex        =   49
      Top             =   1260
      Visible         =   0   'False
      Width           =   4320
      Begin VB.CommandButton Command2 
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2265
         TabIndex        =   52
         Top             =   4575
         Width           =   1170
      End
      Begin VB.CommandButton Command1 
         Caption         =   "OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   765
         TabIndex        =   51
         Top             =   4560
         Width           =   1170
      End
      Begin Invg.UserFooter UserFooter1 
         Height          =   4440
         Left            =   90
         TabIndex        =   50
         Top             =   135
         Width           =   4080
         _ExtentX        =   7197
         _ExtentY        =   7832
      End
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   5310
      TabIndex        =   46
      Top             =   585
      Visible         =   0   'False
      Width           =   2580
      Begin VB.OptionButton Option2 
         Caption         =   "Plain Print"
         Height          =   300
         Left            =   1395
         TabIndex        =   48
         Top             =   195
         Width           =   1125
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Pre Print"
         Height          =   360
         Left            =   165
         TabIndex        =   47
         Top             =   165
         Width           =   975
      End
   End
   Begin Crystal.CrystalReport CR1 
      Left            =   16560
      Top             =   3000
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         CausesValidation=   0   'False
         DownPicture     =   "frmOutpass.frx":0000
         Height          =   550
         Index           =   11
         Left            =   6380
         Picture         =   "frmOutpass.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Exit (Ctrl Q)"
         Top             =   120
         Width           =   525
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":07DF
         Height          =   550
         Index           =   4
         Left            =   1620
         Picture         =   "frmOutpass.frx":0AE9
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Find (Ctrl F)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":0E7E
         Height          =   550
         Index           =   6
         Left            =   2670
         Picture         =   "frmOutpass.frx":12C8
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Next Record (Ctrl Down)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":1615
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "frmOutpass.frx":191F
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Add (Ctrl A)"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":1CB2
         Height          =   550
         Index           =   5
         Left            =   2145
         Picture         =   "frmOutpass.frx":20FC
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "First Record (Ctrl Left)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":2461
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
         Left            =   1095
         Picture         =   "frmOutpass.frx":276B
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Delete (Ctrl D)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":2B07
         Height          =   550
         Index           =   1
         Left            =   570
         Picture         =   "frmOutpass.frx":2E11
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Modify (Ctrl M)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":318B
         Height          =   550
         Index           =   7
         Left            =   3195
         Picture         =   "frmOutpass.frx":35D5
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record (Ctrl Up)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":3925
         Height          =   550
         Index           =   9
         Left            =   4245
         Picture         =   "frmOutpass.frx":3C2F
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Save (Ctrl S)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":3FD1
         Height          =   550
         Index           =   10
         Left            =   4770
         Picture         =   "frmOutpass.frx":42DB
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Cancel (Ctrl BackSpace)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "frmOutpass.frx":4657
         Height          =   550
         Index           =   8
         Left            =   3720
         Picture         =   "frmOutpass.frx":4AA1
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Last Record (Ctrl Right)"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   510
         Index           =   3
         Left            =   7830
         Picture         =   "frmOutpass.frx":4E03
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "List"
         Top             =   150
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   540
         Index           =   12
         Left            =   5310
         Picture         =   "frmOutpass.frx":519A
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   135
         Width           =   510
      End
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   13
         Left            =   5840
         Picture         =   "frmOutpass.frx":55DC
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "Yarn Confirmation Slip"
         Top             =   120
         Width           =   525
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
         Left            =   10545
         TabIndex        =   15
         Top             =   240
         Width           =   900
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
         Left            =   7185
         TabIndex        =   14
         Top             =   240
         Width           =   3165
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   16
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
            TextSave        =   "06/08/2026"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "07:43 PM"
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
   Begin TabDlg.SSTab SSTabH 
      Height          =   8040
      Left            =   330
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   1245
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   14182
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      ShowFocusRect   =   0   'False
      ForeColor       =   -2147483648
      TabCaption(0)   =   " "
      TabPicture(0)   =   "frmOutpass.frx":5A1E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameH"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame FrameH 
         Height          =   7695
         Left            =   120
         TabIndex        =   20
         Top             =   120
         Width           =   9855
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            DataField       =   "WBWtDiff"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   10
            Left            =   7890
            Locked          =   -1  'True
            TabIndex        =   60
            Top             =   7080
            Width           =   1575
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            DataField       =   "WbNetWt"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   9
            Left            =   7890
            TabIndex        =   59
            Top             =   6650
            Width           =   1575
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "PhoneNo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   8
            Left            =   1380
            MaxLength       =   13
            TabIndex        =   58
            Top             =   7080
            Width           =   4005
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Driver_Name"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   7
            Left            =   1380
            MaxLength       =   40
            TabIndex        =   57
            Top             =   6650
            Width           =   4005
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "del_date"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "h:nn AM/PM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   4
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   16
            Left            =   7800
            MaxLength       =   15
            TabIndex        =   29
            Top             =   675
            Width           =   1485
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Carrier_code"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   0
            Left            =   1380
            MaxLength       =   5
            TabIndex        =   24
            Top             =   6240
            Width           =   885
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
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
            Height          =   360
            Index           =   1
            Left            =   2415
            MaxLength       =   25
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   5775
            Width           =   7035
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Vehicle_no"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   2
            Left            =   7890
            MaxLength       =   15
            TabIndex        =   27
            Top             =   6210
            Width           =   1575
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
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
            Height          =   360
            Index           =   4
            Left            =   2415
            MaxLength       =   15
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   6210
            Width           =   4185
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            DataField       =   "Packs"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   3
            Left            =   1380
            TabIndex        =   25
            Top             =   5355
            Width           =   885
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            DataField       =   "total_kgs"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   5
            Left            =   7890
            TabIndex        =   23
            Top             =   5340
            Width           =   1575
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "DOC_NO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   18
            Left            =   1440
            MaxLength       =   8
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   240
            Width           =   1425
         End
         Begin VB.TextBox txtfields 
            Appearance      =   0  'Flat
            DataField       =   "Area_Code"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   6
            Left            =   1380
            MaxLength       =   5
            TabIndex        =   21
            Top             =   5775
            Width           =   885
         End
         Begin FPSpreadADO.fpSpread Invoicespread 
            Height          =   1875
            Left            =   120
            TabIndex        =   19
            Top             =   1320
            Width           =   9495
            _Version        =   524288
            _ExtentX        =   16748
            _ExtentY        =   3307
            _StockProps     =   64
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaxCols         =   4
            MaxRows         =   100
            SelectBlockOptions=   0
            SpreadDesigner  =   "frmOutpass.frx":5A3A
            AppearanceStyle =   0
         End
         Begin MSComctlLib.StatusBar StatusBar1 
            Height          =   300
            Left            =   0
            TabIndex        =   30
            Top             =   8415
            Width           =   11880
            _ExtentX        =   20955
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
                  TextSave        =   "06/08/2026"
               EndProperty
               BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
                  Style           =   5
                  Alignment       =   1
                  Object.Width           =   1764
                  MinWidth        =   1764
                  TextSave        =   "07:43 PM"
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
         Begin MSMask.MaskEdBox MaskEdBox1 
            Height          =   315
            Index           =   1
            Left            =   1440
            TabIndex        =   18
            Top             =   720
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            _Version        =   393216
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
            Height          =   315
            Index           =   1
            Left            =   1440
            TabIndex        =   31
            Top             =   720
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            Format          =   145752065
            CurrentDate     =   37211
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "doc_date"
            Height          =   330
            Index           =   0
            Left            =   7815
            TabIndex        =   32
            Top             =   180
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   582
            _Version        =   393216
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
            Height          =   315
            Index           =   0
            Left            =   7920
            TabIndex        =   33
            Top             =   180
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            Format          =   145752065
            CurrentDate     =   37211
         End
         Begin MSDataGridLib.DataGrid GrdDatagrid 
            Height          =   1770
            Left            =   150
            TabIndex        =   34
            Top             =   3330
            Width           =   9495
            _ExtentX        =   16748
            _ExtentY        =   3122
            _Version        =   393216
            AllowUpdate     =   0   'False
            AllowArrows     =   -1  'True
            HeadLines       =   2
            RowHeight       =   19
            TabAction       =   2
            WrapCellPointer =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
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
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Weigh Balance Nett Wt."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   5640
            TabIndex        =   56
            Top             =   6720
            Width           =   2280
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Driver Name"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   150
            TabIndex        =   55
            Top             =   6720
            Width           =   1140
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Total Difference in Kgs"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   5640
            TabIndex        =   54
            Top             =   7110
            Width           =   2265
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Phone No "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   150
            TabIndex        =   53
            Top             =   7110
            Width           =   945
         End
         Begin VB.Label Label1 
            Caption         =   "Invoice Date"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   43
            Top             =   720
            Width           =   1155
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Date"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   10
            Left            =   6930
            TabIndex        =   42
            Top             =   240
            Width           =   555
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Time"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   16
            Left            =   6930
            TabIndex        =   41
            Top             =   750
            Width           =   585
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Doc. No."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Index           =   17
            Left            =   135
            TabIndex        =   40
            Top             =   280
            Width           =   780
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Destination"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   150
            TabIndex        =   39
            Top             =   5865
            Width           =   1245
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Carrier"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   150
            TabIndex        =   38
            Top             =   6270
            Width           =   1065
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Vehicle No."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   6810
            TabIndex        =   37
            Top             =   6285
            Width           =   1035
         End
         Begin VB.Label Label3 
            Caption         =   "Total Packs"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   150
            TabIndex        =   36
            Top             =   5430
            Width           =   1215
         End
         Begin VB.Label Label6 
            Caption         =   "Total Kgs."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   6780
            TabIndex        =   35
            Top             =   5370
            Width           =   735
         End
      End
   End
   Begin VB.Label heading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap OutPass"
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
      Left            =   420
      TabIndex        =   44
      Top             =   780
      Width           =   1905
   End
End
Attribute VB_Name = "frmOutpass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim ADOSECONDARYRS As Recordset
Dim QryRS As Recordset
Dim BlnSave As Boolean
Dim Rs, rs1, RS2 As Recordset
Dim DB As Connection
Dim Opt, STFLAG As String
Dim st, ST1, st2 As String
Dim rsg As Recordset
Dim BlnFInv As Boolean
Dim ITARY() As String
Dim cou, Col As Integer
Dim cou1, c As Integer
Dim FLG As String
Dim rep As Report.ReportView
Dim a As Integer
Dim B As Integer
Dim xx As Integer
Dim Str As String
Dim docno As String
Dim sno1 As Integer
Dim Lsno As Integer
Dim SCPer, STPer, AEDPer, BEDPer, CESSPer, CHARPer As Integer
Dim NettR, ExR, PackNo, invamt, DBED, DAED, Charity, cess, Bed, Aed, Tax, Taxablevalue, SurCharge, Insur, Rndoff, Assval, TotAmt As Double
Private Enum E_Spdinvoice
    sordslno
    sprdinvoicetype
    Sprdinvoiceno
    Sprdcust
    sprdcheck
End Enum

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo adoPrimaryRS_MoveComplete_Error
If Opt <> "add" Then
stbar.Panels(2).Text = "Record " & adoPrimaryRS.AbsolutePosition & " of " & adoPrimaryRS.RecordCount
If (Not adoPrimaryRS.EOF And Not adoPrimaryRS.BOF) Then
   MaskEdBox1(0) = adoPrimaryRS("doc_date")
   MaskEdBox1(1) = adoPrimaryRS("inv_date")
   Set ADOSECONDARYRS = New Recordset
   ADOSECONDARYRS.Open "SELECT a.divcode,doc_no,doc_date,Sno,inv_tye,inv_no,a.product_code,scrdesc,a.UOM,Nopacks,Kgs FROM ig_woutpassdt " & _
                       " a,ig_scraptype b where a.doc_no='" & adoPrimaryRS("doc_no") & "' and a.doc_date='" & Format(adoPrimaryRS("doc_date"), "yyyy-mm-dd") & "' and a.divcode='" & adoPrimaryRS("divcode") & "' AND A.PRODuct_CODE=B.scrtyp AND A.DIVCODE=B.DIVCODE", DB, adOpenStatic, adLockBatchOptimistic
   Set grdDataGrid.DataSource = ADOSECONDARYRS
   Call GRDALIGN
End If
End If
Exit Sub
adoPrimaryRS_MoveComplete_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure adoPrimaryRS_MoveComplete of Form frmdeposales", vbInformation, head
End Sub

Private Sub BUTTON_Click(Index As Integer)

On Error GoTo BUTTON_Click_Error

Select Case Index
Case 0
'Addition
    Call VaildAdd("add", "ig_woutpasshd", "doc_date")
    If Addallow = False Then Exit Sub
    
     Opt = "add"
     desc.Caption = "Addition"
     Dim c As Control
     For Each c In Me.Controls
        If TypeOf c Is TextBox Then
           c.Text = ""
        End If
     Next
     Screen.MousePointer = 11
     desc.Caption = "Addition"
     stbar.Panels(2).Text = "Addition"
     DB.BeginTrans
     Set adoPrimaryRS = New Recordset
     adoPrimaryRS.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id , Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE 1=2", DB, adOpenStatic, adLockBatchOptimistic
     adoPrimaryRS.AddNew
     Call bindcontls
     Set ADOSECONDARYRS = New Recordset
     ADOSECONDARYRS.Open "SELECT a.divcode,a.doc_no,a.doc_date,a.Sno,a.inv_tye,a.inv_no,a.product_code,b.Description,a.UOM,a.Nopacks,a.Kgs FROM ig_woutpassdt a ,IG_RPRODUCT b where 1=2", DB, adOpenStatic, adLockBatchOptimistic
     Set grdDataGrid.DataSource = ADOSECONDARYRS
     Call GRDALIGN
     
     grdDataGrid.AllowAddNew = True
     grdDataGrid.AllowUpdate = True
     Call ENABLCONTLS
     Call adddelmod(BUTTON)
     txtfields(16).Text = Format(Time, "HH:MM AM/PM")
     Set yy = New Recordset
     yy.Open "select max(doc_no) from ig_woutpasshd where divcode='" & Divcode & "'", DB
     If Not yy.EOF Then
     If IIf(IsNull(yy(0)), 0, yy(0)) = 0 Then
        'txtfields(18) = 1
     Else
        'txtfields(18) = yy(0) + 1
     End If
     End If
     txtfields(18).Locked = True
     MaskEdBox1(1).Text = "__/__/____"
     MaskEdBox1(0).Text = pdate
     DTPicker1(0).value = pdate
     DTPicker1(1).value = pdate
     Invoicespread.MaxRows = 0
     MaskEdBox1(1).SetFocus
     Invoicespread.Enabled = True
     Screen.MousePointer = 0
    

Case 1, 2 'mod
    
    If Record_Exists("ig_woutpasshd a  where a.divcode='" & Divcode & "'", "Invoice Not Found") = False Then
        BUTTON_Click (10)
        Exit Sub
    End If
    If Index = 1 Then
        Call VaildAdd("mod")
        If Addallow = False Then Exit Sub
        Opt = "mod"
        errflg = False
        desc.Caption = "Modification"
        DB.BeginTrans
        Invoicespread.Enabled = True
    ElseIf Index = 2 Then
        Call VaildAdd("del")
        If Addallow = False Then Exit Sub
        Opt = "del"
        errflg = False
        desc.Caption = "Deletion"
        DB.BeginTrans
    End If
    LookUp.clear = True
    LookUp.query = " select convert(numeric,Doc_No) as DocNo,doc_date as Date FROM ig_woutpasshd WHERE divcode='" & Divcode & "' AND doc_date BETWEEN '" & Format(yfdate, "yyyy-mm-d") & "' AND '" & Format(yldate, "yyyy-mm-dd") & "'"
    LookUp.DefCol = "DocNo"
    LookUp.Caption = "Waste Outpass Listing"
    LookUp.ALIGN = "2000,5000"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        
        Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id , Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE doc_no=" & LookUp.Fields(0) & " and doc_date='" & Format(LookUp.Fields(1), "yyyy-mm-dd") & "'", DB, adOpenStatic, adLockBatchOptimistic
        Me.MaskEdBox1(1).Enabled = False
        Call bindcontls
       
        Call ENABLCONTLS
        If Opt <> "fnd" Then
            Call adddelmod(BUTTON)
        Else
            BUTTON(10).Enabled = True
        End If
        
        If Opt = "del" Then
            grdDataGrid.Enabled = False
        Else
            grdDataGrid.Enabled = True
        End If
    Else
        Call BUTTON_Click(10)
    End If


Case 4 'find
   If Record_Exists("ig_woutpasshd a  where a.divcode='" & Divcode & "'", "Invoice Not Found") = False Then
        BUTTON_Click (10)
        Exit Sub
    End If
   
    Opt = "fnd"
    errflg = False
    desc.Caption = "Find"
       
    LookUp.clear = True
    LookUp.query = " select convert(numeric,Doc_No) as DocNo,doc_date as Date FROM ig_woutpasshd WHERE divcode='" & Divcode & "' AND doc_date BETWEEN '" & Format(yfdate, "yyyy-mm-d") & "' AND '" & Format(yldate, "yyyy-mm-dd") & "'"
    LookUp.DefCol = "Name"
    LookUp.Caption = "Waste Outpass Listing"
    LookUp.ALIGN = "2000,5000"
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        
        Set adoPrimaryRS = New Recordset
        
        
       Set adoPrimaryRS = New Recordset
        adoPrimaryRS.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id, Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE doc_no=" & LookUp.Fields(0) & " and doc_date='" & Format(LookUp.Fields(1), "yyyy-mm-dd") & "' and divcode='" & Divcode & "'", DB, adOpenStatic, adLockBatchOptimistic
        
        Set grdDataGrid.DataSource = ADOSECONDARYRS
        Call bindcontls
       
        Call ENABLCONTLS
        BUTTON(10).Enabled = True
        
        Call Find(BUTTON)
        grdDataGrid.Enabled = False
    Else
        Call BUTTON_Click(10)
    End If
   
    
Case 5
'First
         desc.Caption = "Query"
         On Error GoTo GoFirstError
         stbar.Panels(2).Text = "First Record "
         adoPrimaryRS.MoveFirst
         BUTTON(5).Enabled = False
         BUTTON(7).Enabled = False
         BUTTON(6).Enabled = True
         BUTTON(8).Enabled = True
         Exit Sub
GoFirstError:

Case 6
'Next
            desc.Caption = "Query"
            On Error GoTo GoNextError
                If adoPrimaryRS.RecordCount > 1 Then
                adoPrimaryRS.MoveNext
                End If
                Set Rs = New Recordset
                Rs.Open "SELECT max(doc_NO) as doc_no FROM ig_woutpasshd WHERE DIVCODE='" & Divcode & "'", DB
                If Val(txtfields(18).Text) = Val(Rs(0)) Then
                    BUTTON(6).Enabled = False
                    BUTTON(8).Enabled = False
                Else
                    BUTTON(6).Enabled = True
                    BUTTON(8).Enabled = True
                End If
                    BUTTON(5).Enabled = True
                    BUTTON(7).Enabled = True
               
            
            Exit Sub
GoNextError:

Case 7
 'Previous
        desc.Caption = "Query"
        On Error GoTo GoPrevError
                  
            Set Rs = New Recordset
             Rs.Open "SELECT min(doc_NO) as doc_no FROM ig_woutpasshd WHERE DIVCODE='" & Divcode & "'", DB
             If txtfields(18).Text = Rs(0) Then
              
                BUTTON(5).Enabled = False
                BUTTON(7).Enabled = False
              Else
              adoPrimaryRS.MovePrevious
                BUTTON(5).Enabled = True
                BUTTON(7).Enabled = True
              End If
                BUTTON(6).Enabled = True
                BUTTON(8).Enabled = True
        Exit Sub
GoPrevError:
       
Case 8
'Last
            desc.Caption = "Query"
            On Error GoTo GoNextError
                    adoPrimaryRS.MoveLast
                    stbar.Panels(2).Text = "Last Record"
                    BUTTON(5).Enabled = True
                    BUTTON(7).Enabled = True
                    BUTTON(6).Enabled = False
                    BUTTON(8).Enabled = False
            Exit Sub
GoLastError:
Case 9
        


  On Error GoTo SaveErr
  BlnSave = True
       
       If Opt = "add" Or Opt = "mod" Then
            If ADOSECONDARYRS.RecordCount = 0 Then
                MsgBox "Please select invoice form list", vbInformation, head
                Exit Sub
            End If
       End If
   If Opt = "add" Then
            If txtfields(0).Text = "" Then
               MsgBox "Please Enter Carrier Name", vbInformation, head
               txtfields(0).SetFocus
               Exit Sub
               Screen.MousePointer = 0
            End If
            If txtfields(6).Text = "" Then
               MsgBox "Please enter Area Name", vbInformation, head
               txtfields(6).SetFocus
               Exit Sub
               Screen.MousePointer = 0
            End If
            
            
            Set Rs = New Recordset
            Rs.Open " select isnull(outpassDoc_Flg,'N') from ig_param where divcode='" & Divcode & "'", DB
                  
            Set yy = New Recordset
            If Rs(0) = "Y" Then
              yy.Open "SELECT MAX(CONVERT(NUMERIC,DOC_NO)) FROM (" & _
                      " SELECT doc_no from ig_yarnoutpasshd  WHERE divcode='" & Divcode & "' and doc_date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' UNION ALL " & _
                      " SELECT doc_no FROM ig_routpasshd ir WHERE divcode='" & Divcode & "' and doc_date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' UNION ALL " & _
                      " SELECT doc_no FROM ig_woutpasshd ir WHERE divcode='" & Divcode & "' and doc_date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' UNION ALL " & _
                      " SELECT docno from io_VehicleOutward  WHERE divcode='" & Divcode & "' and VehicleOutward_Date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' UNION ALL " & _
                      " SELECT sno FROM IO_Materialoutward im WHERE divcode='" & Divcode & "' and Date1 between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'  ) A", DB
            Else
              yy.Open "select max(cast(doc_no as integer)) from ig_woutpasshd where divcode='" & Divcode & "' and doc_date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "'", DB
            End If
            
            txtfields(18).Locked = False
            If Not yy.EOF Then
            If IIf(IsNull(yy(0)), 0, yy(0)) = 0 Then
               txtfields(18) = 1
            Else
               txtfields(18) = yy(0) + 1
            End If
            End If
            txtfields(18).Locked = True
            Set Rs = New Recordset
            Rs.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id,Area_Code, Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE 1=2", DB, adOpenStatic, adLockBatchOptimistic
            Rs.AddNew
            Rs("divcode") = Divcode
            Rs("doc_no") = txtfields(18).Text
            Rs("doc_date") = Format(MaskEdBox1(0), "yyyy-mm-dd")
            Rs("inv_date") = Format(MaskEdBox1(1), "yyyy-mm-dd")
            Rs("Area_Code") = txtfields(6).Text
            Rs("dest_place") = txtfields(1).Text
            Rs("del_date") = Format(txtfields(16).Text, "HH:MM AM/PM")
            Rs("Vehicle_no") = txtfields(2).Text
            Rs("Noofproducts") = ADOSECONDARYRS.RecordCount
            Rs("PACKS") = txtfields(3).Text
            Rs("TOTAL_KGS") = txtfields(5).Text
            Rs("carrier_code") = txtfields(0).Text
            Rs("user_id") = usrid
            
            Rs("Driver_Name") = Trim(txtfields(7).Text)
            Rs("PhoneNo") = Trim(txtfields(8).Text)
            Rs("WbNetWt") = Val(txtfields(9).Text)
            Rs("WBWtDiff") = Val(txtfields(10).Text)
            
            Rs.MoveNext
            Set rs1 = New Recordset
            rs1.Open "SELECT a.divcode,a.doc_no,a.doc_date,a.Sno,a.inv_tye,a.inv_no,a.product_code,a.UOM,a.Nopacks,a.Kgs FROM ig_woutpassdt a  where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            ADOSECONDARYRS.MoveFirst
            Do While Not ADOSECONDARYRS.EOF
                rs1.AddNew
                rs1("divcode") = ADOSECONDARYRS("Divcode")
                rs1("doc_no") = txtfields(18)
                rs1("doc_date") = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
                rs1("Sno") = ADOSECONDARYRS("Sno")
                rs1("inv_tye") = ADOSECONDARYRS("inv_tye")
                rs1("inv_no") = ADOSECONDARYRS("inv_no")
                rs1("Product_code") = ADOSECONDARYRS("Product_code")
                rs1("UOM") = ADOSECONDARYRS("UOM")
                rs1("Nopacks") = ADOSECONDARYRS("Nopacks")
                rs1("Kgs") = ADOSECONDARYRS("Kgs")
                rs1.MoveNext
                ADOSECONDARYRS.MoveNext
            Loop
            Rs.UpdateBatch adAffectAllChapters
            rs1.UpdateBatch adAffectAllChapters
            MsgBox " Record Saved Sucessfully", vbInformation, head
            desc.Caption = "Query"
            DB.CommitTrans
    End If
 If Opt = "mod" Then
            If txtfields(0).Text = "" Then
               MsgBox "Carrier Name Can't be Empty"
               txtfields(0).SetFocus
               Exit Sub
               Screen.MousePointer = 0
            End If
            If txtfields(6).Text = "" Then
               MsgBox "Area Name Can't be Empty"
               txtfields(6).SetFocus
               Exit Sub
               Screen.MousePointer = 0
            End If
            If ADOSECONDARYRS.RecordCount = 0 Then
                MsgBox "Please select Invoice details", vbInformation, head
                Exit Sub
            End If
           DB.Execute "Delete from ig_woutpassdt where divcode='" & Divcode & "' and doc_no=" & txtfields(18) & " and doc_date='" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
           DB.Execute "Delete from ig_woutpasshd where divcode='" & Divcode & "' and doc_no=" & txtfields(18) & " and doc_date='" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
            Set Rs = New Recordset
            Rs.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id,Area_Code, Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE 1=2", DB, adOpenStatic, adLockBatchOptimistic
            Rs.AddNew
            Rs("divcode") = Divcode
            Rs("doc_no") = txtfields(18).Text
            Rs("doc_date") = Format(MaskEdBox1(0), "yyyy-mm-dd")
            Rs("inv_date") = Format(MaskEdBox1(1), "yyyy-mm-dd")
            Rs("Area_Code") = txtfields(6).Text
            Rs("dest_place") = txtfields(1).Text
            Rs("del_date") = Format(txtfields(16).Text, "HH:MM AM/PM")
            Rs("Vehicle_no") = txtfields(2).Text
            Rs("Noofproducts") = 5
            Rs("PACKS") = txtfields(3).Text
            Rs("TOTAL_KGS") = txtfields(5).Text
            Rs("carrier_code") = txtfields(0).Text
            Rs("user_id") = usrid
            
            Rs("Driver_Name") = Trim(txtfields(7).Text)
            Rs("PhoneNo") = Trim(txtfields(8).Text)
            Rs("WbNetWt") = Val(txtfields(9).Text)
            Rs("WBWtDiff") = Val(txtfields(10).Text)
            
            
            Rs.MoveNext
            
            Set rs1 = New Recordset
            rs1.Open "SELECT a.divcode,a.doc_no,a.doc_date,a.Sno,a.inv_tye,a.inv_no,a.product_code,a.UOM,a.Nopacks,a.Kgs FROM ig_woutpassdt a  where 1=2", DB, adOpenStatic, adLockBatchOptimistic
            ADOSECONDARYRS.MoveFirst
            Do While Not ADOSECONDARYRS.EOF
                rs1.AddNew
                rs1("divcode") = ADOSECONDARYRS("Divcode")
                rs1("doc_no") = txtfields(18)
                rs1("doc_date") = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
                rs1("Sno") = ADOSECONDARYRS("Sno")
                rs1("inv_tye") = ADOSECONDARYRS("inv_tye")
                rs1("inv_no") = ADOSECONDARYRS("inv_no")
                rs1("Product_code") = ADOSECONDARYRS("Product_code")
                rs1("UOM") = ADOSECONDARYRS("UOM")
                rs1("Nopacks") = ADOSECONDARYRS("Nopacks")
                rs1("Kgs") = ADOSECONDARYRS("Kgs")
                rs1.MoveNext
                ADOSECONDARYRS.MoveNext
            Loop
            Rs.UpdateBatch adAffectAllChapters
            rs1.UpdateBatch adAffectAllChapters
            MsgBox "Record Modified Sucessfully", vbInformation, head
            desc.Caption = "Query"
            DB.CommitTrans
            Opt = " "
 End If
        
  If Opt = "del" Then
            DB.Execute "Delete from ig_woutpassdt where divcode='" & Divcode & "' and doc_no=" & txtfields(18) & " and doc_date='" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
            DB.Execute "Delete from ig_woutpasshd where divcode='" & Divcode & "' and doc_no=" & txtfields(18) & " and doc_date='" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'"
           
            DB.CommitTrans
            MsgBox "Record Deleted Sucessfully", vbInformation, head
            desc.Caption = "Query"
            Opt = " "
    End If
        
      Call QUERY_MODE
      Call NEWFORM(BUTTON, Lsno)
      BlnSave = True
    Exit Sub

SaveErr:
     MsgBox "Error in Save.  " + err.Description, vbInformation, head
    DB.RollbackTrans
    Call QUERY_MODE
    Call NEWFORM(BUTTON, Lsno)
    BlnSave = False
Case 10
    'CANCEL
    Screen.MousePointer = 11
    Buttonframe.Enabled = True
    Select Case Opt
    Case "mod"
        DB.RollbackTrans
    Case "add"
        DB.RollbackTrans
    Case "del"
        DB.RollbackTrans
    End Select
    Opt = " "
    Call cancl(BUTTON, Lsno)
    Call QUERY_MODE
    If adoPrimaryRS.RecordCount > 0 Then
        adoPrimaryRS.MoveLast
    End If
    grdDataGrid.Visible = True
    
    Screen.MousePointer = 0
    BUTTON(4).Enabled = True
Case 11
    Unload Me
Case 12
        Frame1.Visible = True
        Option1.value = False
        Option2.value = False
Case 13


         Set DB = New Connection
                DB.Open connectstring
                Dim CryCls_outpass   As New clsCrystal
                If UCase(CustId) = "SARANYA" Then
                    Set CryCls_outpass.cryRept = Cry_SSalesOutpass_Saranya
                ElseIf UCase(CustId) = "COTTON" Then
                    Set CryCls_outpass.cryRept = Cry_OutPass_SCM
                ElseIf UCase(CustId) = "SSVDB" Then
                    Set CryCls_outpass.cryRept = Cry_Outpass_SSVDB
                ElseIf UCase(CustId) = "SKS" Then
                    Set CryCls_outpass.cryRept = Cry_OutPass_SKS
                ElseIf UCase(CustId) = "ROHITH" Then
                    Set CryCls_outpass.cryRept = Cry_ScrapSales_OutPass_Rohith 'Cry_Scrap_OutPass_Roith
                Else
                    Set CryCls_outpass.cryRept = Cry_Waste_Gate_outpass
                
                End If
                CryCls_outpass.CrystalPrint
        
                CR1.Reset
                CR1.Connect = connectstring
                CR1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
                           
                CR1.ParameterFields(0) = "@Divcode; " & Divcode
                CR1.ParameterFields(1) = "@Docno; " & Trim(txtfields(18).Text)
                CR1.ParameterFields(2) = "@Docdt; " & Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
                CR1.WindowShowPrintSetupBtn = True
                CR1.WindowShowSearchBtn = True
                CR1.WindowState = crptMaximized
                
                SendKeys "{ENTER}"
                CR1.Action = 1
                CR1.PrinterCopies = 1
'                Screen.MousePointer = 0
'        FrmRpt.PVFile = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "\Report\ScrapSales\ScrapOutpass.rpt"
'        cfno = Trim(txtfields(18).Text)
'        cfdate = Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
'        dCRindex = 30
'        FrmRpt.Show
'        CR1.Reset
'        CR1.Connect = connectstring
'        CR1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "\Report\ScrapSales\ScrapOutpass.rpt"
'        CR1.WindowParentHandle = MDIInvg.hWnd
'        CR1.WindowState = crptMaximized
'        CR1.ParameterFields(0) = "divcode;" & divcode
'        CR1.ParameterFields(1) = "docno;" & Trim(txtfields(18).Text)
'        CR1.ParameterFields(2) = "docdate;" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd")
'        CR1.ParameterFields(3) = "divname;" & divname
'        CR1.WindowShowPrintSetupBtn = True
'        CR1.WindowShowPrintBtn = True
'        SendKeys ("{Enter}")
'        CR1.Action = 1
'        CR1.PrinterCopies = 1
End Select

Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form frmdeposales", vbInformation, head
End Sub
Private Sub QUERY_MODE(Optional invno As String)

On Error GoTo er1

If Opt = " " Or Opt = "qry" Then
    desc.Caption = "Query"
    Set adoPrimaryRS = New Recordset
    adoPrimaryRS.Open "SELECT divcode,doc_no,doc_date,inv_date,dest_place,del_date,Vehicle_no,Noofproducts,packs,total_kgs,carrier_code,user_id,Area_Code, Driver_Name,PhoneNo,WbNetWt,WBWtDiff FROM ig_woutpasshd WHERE divcode='" & Divcode & "' and doc_date between '" & Format(yfdate, "yyyy-mm-dd") & "' and '" & Format(yldate, "yyyy-mm-dd") & "' order by convert(numeric,doc_no) ", DB
    
    Call NEWFORM(BUTTON, GSNO)
    Invoicespread.Enabled = False
    Call disablcontls
    
    Call bindcontls
'    txtfields(2) = CStr(adoPrimaryRS("inv_no"))
    If Not adoPrimaryRS.RecordCount > 0 Then
            MsgBox "No Records Found", vbInformation, head
            txtfields(1).Text = ""
            Set grdDataGrid.DataSource = Nothing
            Screen.MousePointer = 0
            Call NEWFORM(BUTTON, GSNO)
            Exit Sub
    End If
    If adoPrimaryRS.RecordCount = 0 Then
        BUTTON(5).Enabled = False
        BUTTON(6).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(8).Enabled = False
    Else
        'Call las(BUTTON)
    End If
End If
Exit Sub
er1:
If err = 3021 Then
    MsgBox "No Records Exist", vbInformation, head
End If
If err = -2147467259 Then
    MsgBox "Connection  could  not  be  established " & Chr(13) & " Log out and  try  after some  time ", vbInformation, head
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
On Error GoTo disablcontls_Error

For Each c In Me.Controls
 If TypeOf c Is TextBox Or TypeOf c Is ComboBox Then c.Locked = True
Next
MaskEdBox1(0).Enabled = False
MaskEdBox1(1).Enabled = False
DTPicker1(0).Enabled = False
DTPicker1(1).Enabled = False
Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form frmdeposales", vbInformation, head
End Sub
Public Sub ENABLCONTLS()
Dim c As Control
On Error GoTo ENABLCONTLS_Error

For Each c In Me.Controls
 If TypeOf c Is TextBox Or TypeOf c Is ComboBox Then c.Locked = False
Next
MaskEdBox1(0).Enabled = False
DTPicker1(0).Enabled = False
MaskEdBox1(1).Enabled = True
DTPicker1(1).Enabled = True
txtfields(18).Locked = True
txtfields(3).Locked = True
txtfields(5).Locked = True
Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form frmdeposales", vbInformation, head
End Sub



Private Sub Command1_Click()
    
    Me.MousePointer = vbHourglass
    
    Frame1.Visible = False
    Frame2.Visible = False
    
    Set rep = New Report.ReportView
    a = FreeFile
    Dim pg As Integer
    Dim co As Integer
    Dim pl As Integer
    Dim strinvno As String
    pl = 60
    pg = 1
    co = 0
    
    strInvNo1 = ""
    strInvNo2 = ""
    strInvNo3 = ""
    strInvNo4 = ""

    'Open "c:\YarnOutPreprint.txt" For Output As #a
     Open KALFOLDERDATA & "\YarnOutPreprint.TXT" For Output As #a
    Set rsdivhead = New Recordset
    rsdivhead.Open "select divname,ADD1,ADD2,city from pp_divmas where divcode ='" & Divcode & "' ", DB, adOpenStatic, adLockReadOnly
    Print #a,
    Print #a, Chr(27) & "E" & Space(1) & CENTRE(divname, 80, " ") & Chr(27) & "F"
    Print #a,
    Print #a, Chr(27) & "E" & Space(1) & CENTRE(rsdivhead("ADD1") & "," & rsdivhead("City"), 75, " ") & Chr(27) & "F"
    Print #a,
    Print #a, Space(5) & "To"
    Print #a,
    Set rsto = New Recordset
    rsto.Open "Select f.slname as cust,isnull(f.add1,'') as add1,isnull(f.add2,'') as add2,isnull(f.add3,'') as add3,isnull(f.city,'') as city,isnull(f.pin,'') as pin from ig_Woutpassdt a,ig_Winvhd d,fa_slmas f,IG_SCRAPTYPE b Where a.inv_no=d.invOno and a.inv_tye=d.inv_type and a.divcode=d.divcode and d.PARTY_CODE=f.slcode and a.Divcode = b.Divcode And a.Product_Code = b.scrtyp And a.Divcode = '" & Divcode & "'  And a.Doc_no = '" & txtfields(18).Text & "'  And a.Doc_date =  '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'", DB, adOpenStatic, adLockBatchOptimistic
    Print #a, Space(10) & rsto("cust")
    Print #a, Space(10) & rsto("add1") & rsto("add2")
    Print #a, Space(10) & rsto("add3") & rsto("city") & "-" & rsto("pin")
    Print #a, Space(55) + Chr(27) + "E" + "SL. NO.  : " & Padl(txtfields(18).Text, 12, "") + Chr(27) + "F"
    Print #a, Space(55) + Chr(27) + "E" + "DATE     : " & Padl(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "") + Chr(27) + "F"
    Print #a,
    Print #a, Space(55) + Chr(27) + "E" + "SCRAP SALES OUT PASS" + Chr(27) + "F"
    Print #a,
    Print #a, Space(55) + "IN TIME  : " & Space(10) & "OUT TIME :"
    Print #a,
    Print #a, Space(5) + "SL.NO." & Space(3) & "DESCRIPTION" & Space(35) & "UOM" & Space(10) & "Kgs"
    Print #a, Space(5) + Padr("", 80, "-")
    
    Set Rs = New Recordset
    Rs.Open "Select a.Sno, B.scrdesc Description, a.Uom, a.kgs, a.Inv_No,f.slname as cust from ig_Woutpassdt a,ig_Winvhd d,fa_slmas f,IG_SCRAPTYPE b Where a.inv_no=d.invOno and a.inv_tye=d.inv_type and a.divcode=d.divcode and d.PARTY_CODE=f.slcode and a.Divcode = b.Divcode And a.Product_Code = b.scrtyp And a.Divcode = '" & Divcode & "' And a.Doc_no = '" & txtfields(18).Text & "' And a.Doc_date = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "' order by sno", DB, adOpenStatic, adLockBatchOptimistic
    Do While Not Rs.EOF
        Print #a, Space(5) + Padl(Rs("Sno"), 2, "") & Space(7) & Padr(Rs(1), 40, "") & Space(5) & Padr(Rs(2), 5, "") & Space(2) & Padl(Rs(3), 10, "")
        If strInvNo1 <> Rs(4) Then
            strinvno = strinvno & Mid(Rs(4), 3, 6) & ","
             strInvNo1 = Rs(4)
        End If
        co = co + 1
        Rs.MoveNext
    Loop
    
    For I = co To 12
        Print #a,
    Next
    
    strInvNo1 = Trim(Mid(strinvno, 1, Len(strinvno) - 1))
    strInvNo2 = Mid(strInvNo1, 1, 55)
    strInvNo3 = Mid(strInvNo1, 57, 55)
    strInvNo4 = Mid(strInvNo1, 114, 42)
        
    Print #a, Space(5) + "Invoice No.       : " & Trim(Mid(strInvNo2, 1, Len(strinvno) - 1))
    If strInvNo3 <> "" Then
        Print #a, Space(5) + "                  : " & strInvNo3
        Print #a, Space(5) + "Dated             : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "") & strInvNo4
    Else
        Print #a, Space(5) + "Dated             : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "")
        Print #a,
    End If

        
'    Print #a, Space(5) + "Invoice No.       : " & Trim(Mid(strinvno, 1, Len(strinvno) - 1)) & Space(5) & "Dated  : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "")
'    Print #a,
    Print #a, Space(5) + "Cash Receipt No.  : " & Space(10) & "Dated : " & Space(10) & "Amount   : "
    Print #a,
    Print #a, Space(5) + Chr(27) + "E" + "Total......   " & Padr(Mid(Num_To_Word(txtfields(5).Text), 8, Len(Num_To_Word(txtfields(5).Text))), 45, "") & Padl(txtfields(5).Text, 12, "") + Chr(27) + "F"
    Print #a, Space(5) + Padr("", 80, "=")
    Print #a, Space(5) + "Destination Place     : " & Padr(txtfields(1).Text, 50, "")
    Print #a, Space(5) + "Lorry No              : " & Padr(txtfields(2).Text, 50, "")
    Print #a, Space(5) + "Removal Time          : " & Padr(txtfields(16).Text, 10, "")
    Print #a,
    Call footermod(a, UserFooter1.SelectedStr, 80)
    Print #a,

    Close #a
'    Open "c:\YarnOutPreprint.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type YarnOutPreprint.txt > prn"
'    Close #a
'    REP.txtfile = "c:\YarnOutPreprint.txt"
'    REP.Batfile = "c:\YarnOutPreprint.bat"

     a = FreeFile
     Call KALBATPROCESS("YarnOutPreprint")

    Me.MousePointer = vbNormal
    
End Sub

Private Sub Command2_Click()
Frame2.Visible = False
End Sub

Private Sub DTPicker1_CloseUp(Index As Integer)
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    Case 1
        MaskEdBox1(Index).Text = DTPicker1(1).value
    End Select
End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next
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

End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

   Opt = "qry"
   Set DB = New Connection
   DB.CursorLocation = adUseClient
   DB.Open "PROVIDER=MSDataShape;" & connectstring
   desc.Caption = "Query"
   DATLAB.Caption = pdate
   stbar.Panels(1).Text = head
   Lsno = GSNO
   Opt = "qry"
   If UCase(CustId) = "SUBAM" Then
    Label6.Caption = "Total Qty"
   End If
   Call QUERY_MODE
   Call NEWFORM(BUTTON, Lsno)
   grdDataGrid.ScrollBars = dbgVertical
    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Modify (Ctrl M)"
    BUTTON(2).ToolTipText = "Delete (Ctrl D)"
    BUTTON(4).ToolTipText = "Find (Ctrl F)"
    BUTTON(5).ToolTipText = "First Record (Ctrl Left)"
    BUTTON(6).ToolTipText = "Next Record (Ctrl Down)"
    BUTTON(7).ToolTipText = "Previous Record (Ctrl Up)"
    BUTTON(8).ToolTipText = "Last Record (Ctrl Right)"
    BUTTON(9).ToolTipText = "Save (Ctrl S)"
    BUTTON(10).ToolTipText = "Cancel (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Exit (Ctrl Q)"
    BUTTON(12).ToolTipText = "Print (Ctrl P)"
    DTPicker1(1).MaxDate = pdate
   If adoPrimaryRS.RecordCount > 0 Then
   adoPrimaryRS.MoveLast
   End If
   
Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form frmdeposales", vbInformation, head
End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub grdDataGrid_AfterColEdit(ByVal ColIndex As Integer)


On Error GoTo grdDataGrid_AfterColEdit_Error


Exit Sub
grdDataGrid_AfterColEdit_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure grddatagrid_AfterColEdit of Form frmdeposales", vbInformation, head
End Sub

Private Sub grdDataGrid_Error(ByVal DataError As Integer, Response As Integer)
    Response = 0
End Sub

Private Sub grdDataGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error Resume Next
If Opt = "add" Or Opt = "mod" Then

End If

End Sub

Private Sub Invoicespread_ButtonClicked(ByVal Col As Long, ByVal row As Long, ByVal ButtonDown As Integer)
    If Opt = "add" Or Opt = "mod" Then
    txtfields(3).Text = ""
    txtfields(5).Text = ""
    Dim packs As Integer
    Dim TOTAL_KGS As Double
    packs = 0
    Nett_Kgs = 0
        Do While ADOSECONDARYRS.RecordCount > 0
            ADOSECONDARYRS.MoveFirst
            ADOSECONDARYRS.Delete adAffectCurrent
            ADOSECONDARYRS.MoveFirst
        Loop
        Sno = 0
        With Invoicespread
        If Col = 4 Then
         For RW = 1 To .MaxRows
          .row = RW
          .Col = E_Spdinvoice.sprdcheck
          If .value = True Then
        
            Set Rs = New Recordset
            'Rs.Open " select a.divcode,inv_type,inv_no,a.prod_code,pack_type,sum(Packs)Packs,sum(Nett_kgs)Nett_kgs,Description from ig_winvdt a,IG_RPRODUCT b where a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) & "' and  inv_type='" & GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) & "' group by a.divcode,inv_type,inv_no,a.product_code,Pack_Type,Description", DB
          '  rs.Open " select a.divcode,inv_type,invono,a.prod_code,sum(qty)Nett_kgs,a.PROD_DESC FROM ig_winvdt a where  a.invono='" & GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) & "'" & _
                    " and  inv_type='" & GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) & "' and divcode='" & divcode & "' group by a.divcode,inv_type,invono,a.prod_code,a.PROD_DESC ", db
            Rs.Open " select a.divcode,a.inv_type,a.invono,a.prod_code,sum(qty)Nett_kgs,a.PROD_DESC,isnull(b.VEHICLENO,'') VEHICLENO ,c.name,d.NAME AS areaname,carr_code,despatch_to,c.carrier_code,d.area_code  FROM ig_winvdt a " & _
                "  INNER JOIN ig_winvhd b ON a.DIVCODE=b.DIVCODE AND a.INV_TYPE=b.INV_TYPE AND a.INVONO=b.INVONO INNER JOIN ig_carrier c ON c.carrier_code=b.CARR_CODE " & _
                "   inner JOIN ig_area d ON d.AREA_CODE=b.DESPATCH_TO   where  a.invono='" & GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) & "'" & _
                " and  a.inv_type='" & GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) & "' and a.divcode='" & Divcode & "' group by a.divcode,a.inv_type,a.invono,a.prod_code,a.PROD_DESC ,c.name,d.NAME,b.VEHICLENO,c.carrier_code,d.area_code,b.carr_code,b.despatch_to ", DB
    
            Do While Not Rs.EOF
                      ADOSECONDARYRS.AddNew
                        ADOSECONDARYRS(0).value = Divcode
                        ADOSECONDARYRS(1).value = txtfields(0)
                        ADOSECONDARYRS(2).value = Format(MaskEdBox1(1).Text, "YYYY-MM-DD")
                        ADOSECONDARYRS(3).value = Sno + 1
                        Sno = Sno + 1
                        ADOSECONDARYRS(4).value = Rs("INV_TYPE")
                        ADOSECONDARYRS(5).value = Rs("INVoNO")
                        ADOSECONDARYRS(6).value = Rs("Prod_code")
                        Set rs1 = New Recordset
                        rs1.Open "SELECT uom FROM ig_scraptype WHERE scrtyp='" & Rs("Prod_code") & "' AND divcode='" & Divcode & "'", DB
                        If Not rs1.EOF Then
                                PACKStype = rs1(0)
                        End If
                        ADOSECONDARYRS(7).value = Rs("prod_desc")
                        ADOSECONDARYRS(8).value = PACKStype
                        'ADOSECONDARYRS(9).value = Rs("packs")
                        ADOSECONDARYRS(10).value = Rs("Nett_kgs")
                        'packs = packs + Rs("packs")
                        Nett_Kgs = Nett_Kgs + Rs("Nett_kgs")
                        txtfields(6).Text = Rs("despatch_to")
                        txtfields(1).Text = Rs("areaname")
                        txtfields(0).Text = Rs("carrier_code")
                        txtfields(4).Text = Rs("name")
                        txtfields(2).Text = Rs("VEHICLENO")
                        
            Rs.MoveNext
            Loop
        End If
        Next
        End If
        End With
        grdDataGrid.AllowDelete = False
        grdDataGrid.AllowUpdate = False
        txtfields(3).Text = packs
        txtfields(5).Text = Format(Nett_Kgs, "#0.000")
        
    End If

End Sub

Private Sub Invoicespread_GotFocus()
If Opt = "add" Or Opt = "mod" Then
    Me.stbar.Panels(2).Text = "Select Invoice No"
End If
End Sub

Private Sub Invoicespread_LeaveCell(ByVal Col As Long, ByVal row As Long, ByVal NewCol As Long, ByVal NewRow As Long, Cancel As Boolean)
''    If Opt = "add" Or Opt = "mod" Then
''    txtfields(3).Text = ""
''    txtfields(5).Text = ""
''    Dim packs As Integer
''    Dim TOTAL_KGS As Double
''    packs = 0
''    Nett_Kgs = 0
''        Do While adoSecondaryRs.RecordCount > 0
''            adoSecondaryRs.MoveFirst
''            adoSecondaryRs.Delete adAffectCurrent
''            adoSecondaryRs.MoveFirst
''        Loop
''        Sno = 0
''        With Invoicespread
''        If COL = 4 Then
''         For RW = 1 To .MaxRows
''          .row = RW
''          .COL = E_Spdinvoice.sprdcheck
''          If .value = True Then
''
''            Set Rs = New Recordset
''            'Rs.Open " select a.divcode,inv_type,inv_no,a.prod_code,pack_type,sum(Packs)Packs,sum(Nett_kgs)Nett_kgs,Description from ig_winvdt a,IG_RPRODUCT b where a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) & "' and  inv_type='" & GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) & "' group by a.divcode,inv_type,inv_no,a.product_code,Pack_Type,Description", DB
''            Rs.Open " select a.divcode,inv_type,invono,a.prod_code,sum(qty)Nett_kgs,a.PROD_DESC FROM ig_winvdt a where  a.invono='" & GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) & "'" & _
''                    " and  inv_type='" & GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) & "' and divcode='" & divcode & "' group by a.divcode,inv_type,invono,a.prod_code,a.PROD_DESC ", DB
''
''            Do While Not Rs.EOF
''                      adoSecondaryRs.AddNew
''                        adoSecondaryRs(0).value = divcode
''                        adoSecondaryRs(1).value = txtfields(0)
''                        adoSecondaryRs(2).value = Format(MaskEdBox1(1).Text, "YYYY-MM-DD")
''                        adoSecondaryRs(3).value = Sno + 1
''                        Sno = Sno + 1
''                        adoSecondaryRs(4).value = Rs("INV_TYPE")
''                        adoSecondaryRs(5).value = Rs("INVoNO")
''                        adoSecondaryRs(6).value = Rs("Prod_code")
''                        Set RS1 = New Recordset
''                        RS1.Open "SELECT uom FROM ig_scraptype WHERE scrtyp='" & Rs("Prod_code") & "' AND divcode='" & divcode & "'", DB
''                        If Not RS1.EOF Then
''                                PACKStype = RS1(0)
''                        End If
''                        adoSecondaryRs(7).value = Rs("prod_desc")
''                        adoSecondaryRs(8).value = PACKStype
''                        'ADOSECONDARYRS(9).value = Rs("packs")
''                        adoSecondaryRs(10).value = Rs("Nett_kgs")
''                        'packs = packs + Rs("packs")
''                        Nett_Kgs = Nett_Kgs + Rs("Nett_kgs")
''            Rs.MoveNext
''            Loop
''        End If
''        Next
''        End If
''        End With
''        GrdDatagrid.AllowDelete = False
''        GrdDatagrid.AllowUpdate = False
''        txtfields(3).Text = packs
''        txtfields(5).Text = Format(Nett_Kgs, "#0.000")
''
''    End If
End Sub

Private Sub MaskEdBox1_Change(Index As Integer)
If IsDate(MaskEdBox1(1)) Then
Call SetGridHead

        With Invoicespread
            .MaxRows = 0
            .MaxCols = 5
            .CursorStyle = CursorStyleArrow
            RW = 1
            .TextTip = TextTipFloatingFocusOnly
            .CellNoteIndicator = CellNoteIndicatorDoNotShowAndFireEvent
        
              Set Rs = New Recordset
               If Opt = "qry" Or Opt = "mod" Or Opt = " " Or Opt = "del" Or Opt = "fnd" Then
                    Rs.Open " SELECT a.invono,a.inv_type,fa.slname FROM ig_winvhd a, fa_slmas fa  WHERE isnull(a.Cancelled,'N')<>'Y' and a.PARTY_code=fa.slcode and invdt ='" & Format(MaskEdBox1(1).Text, "yyyy-mm-dd") & "' AND divcode='" & Divcode & "'", DB, adOpenDynamic, adLockOptimistic
              ElseIf Opt = "add" Then
                   Rs.Open " SELECT a.invono,a.inv_type,fa.slname FROM ig_winvhd a, fa_slmas fa  WHERE isnull(a.Cancelled,'N')<>'Y' and a.PARTY_code=fa.slcode and invdt='" & Format(MaskEdBox1(1).Text, "yyyy-mm-dd") & "' AND divcode='" & Divcode & "' AND invono NOT IN (SELECT m.inv_no FROM ig_woutpassdt m WHERE divcode='" & Divcode & "' AND a.INV_TYPE=m.inv_tye)", DB, adOpenDynamic, adLockOptimistic
                    If Rs.EOF Then
                    MsgBox "No Records found", vbInformation, head
                    MaskEdBox1(1).Text = "__/__/____"
                    SendKeys ("{HOME}")
                    MaskEdBox1(1).SetFocus
                    Exit Sub
                End If
              End If
                
                    While Not Rs.EOF
                        .MaxRows = .MaxRows + 1
                        .SetText E_Spdinvoice.sordslno, RW, s
                        .SetText E_Spdinvoice.Sprdinvoiceno, RW, Rs("invono")
                        .SetText E_Spdinvoice.sprdinvoicetype, RW, Rs("inv_type")
                        .SetText E_Spdinvoice.Sprdcust, RW, Rs("slname")
                        SetTag Invoicespread, RW, E_Spdinvoice.sprdcheck, RW
                        .row = RW
                        .Col = -1
                        Rs.MoveNext
                        RW = RW + 1
                    Wend
                Rs.Close
             Invoicespread.Lock = False
             Invoicespread.EditMode = True
             Invoicespread.EditEnterAction = EditEnterActionNone
        End With
        If Opt = "qry" Or Opt = "mod" Or Opt = " " Or Opt = "del" Or Opt = "fnd" Then
        Set pp = New Recordset
        pp.Open "select * from ig_woutpassdt where doc_no='" & adoPrimaryRS("doc_no") & "' and doc_date='" & Format(adoPrimaryRS("doc_date"), "yyyy-mm-dd") & "' and divcode='" & Divcode & "'", DB
        
    Do While Not pp.EOF
    With Invoicespread
     For RW = 1 To .MaxRows
      .row = RW
      .Col = E_Spdinvoice.sprdcheck
      If Not pp.EOF Then
        If pp("inv_no") = GetText(Invoicespread, E_Spdinvoice.Sprdinvoiceno, RW) And pp("inv_tye") = GetText(Invoicespread, E_Spdinvoice.sprdinvoicetype, RW) Then
            SetTag Invoicespread, RW, E_Spdinvoice.sprdcheck, RW
            Invoicespread.value = True
        End If
        pp.MoveNext
    End If
        Next
    End With
           
        Loop
            SetTag Invoicespread, RW, E_Spdinvoice.sprdcheck, RW
        End If

End If
End Sub

Private Sub GRDALIGN()
    grdDataGrid.Columns(0).Width = 0
    grdDataGrid.Columns(1).Width = 0
    grdDataGrid.Columns(2).Width = 0
    grdDataGrid.Columns(3).Width = 700
    grdDataGrid.Columns(4).Width = 700
    grdDataGrid.Columns(4).NumberFormat = "#######.000"
    grdDataGrid.Columns(5).Width = 0
    grdDataGrid.Columns(6).Width = 1000
    grdDataGrid.Columns(7).Width = 2500
    grdDataGrid.Columns(8).Width = 1000
    grdDataGrid.Columns(9).Width = 800
    grdDataGrid.Columns(10).Width = 1200
    
    grdDataGrid.Columns(3).Caption = " S.No"
    grdDataGrid.Columns(6).Caption = "Code"
    grdDataGrid.Columns(6).WrapText = True
    grdDataGrid.Columns(7).Caption = "Product Description"
    grdDataGrid.Columns(8).Caption = "     UOM"
    grdDataGrid.Columns(9).Caption = "   Packs"
    grdDataGrid.Columns(10).Caption = "           Qty"
    
    grdDataGrid.Columns(9).Alignment = dbgRight
    grdDataGrid.Columns(10).Alignment = dbgRight
    grdDataGrid.Columns(10).NumberFormat = "#.000"
    
    grdDataGrid.Columns(9).Visible = False
End Sub


Private Sub SetGridHead()
                With Invoicespread
                    .MaxRows = 0
                    .MaxCols = 5
                    .ColHeadersAutoText = DispBlank
                    .CellNoteIndicator = CellNoteIndicatorShowAndFireEvent
                    SetSpreadCol Invoicespread, E_Spdinvoice.sordslno, "Sl No", CellTypeStaticText, 5, 0, False, True
                    SetSpreadCol Invoicespread, E_Spdinvoice.sprdinvoicetype, "Invoice Type", CellTypeStaticText, 10, 0, False, True
                    SetSpreadCol Invoicespread, E_Spdinvoice.Sprdinvoiceno, "Invoice No", CellTypeStaticText, , 10, False, True
                    SetSpreadCol Invoicespread, E_Spdinvoice.Sprdcust, "Customer", CellTypeStaticText, 25, 0, False, True
                    SetSpreadCol Invoicespread, E_Spdinvoice.sprdcheck, "Select", CellTypeCheckBox, 10, , , False
                   '.OperationMode = OperationModeRow
                   '.RowHeadersShow = False
                End With
Exit Sub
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
Public Sub SetTag(Spd As fpSpread, ByVal sValue As String, ByVal iCOL As Integer, ByVal iRow As Integer)
On Error GoTo SetTag_Error
   With Spd
        .Col = iCOL: .row = iRow: .CellTag = sValue
   End With
Exit Sub
SetTag_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure SetTag of Module Module1"
End Sub
Public Function GetText(Spd As fpSpread, ByVal iCOL As Integer, ByVal iRow As Integer) As String
On Error GoTo GetText_Error
   With Spd
        .Col = iCOL: .row = iRow: GetText = .Text
   End With
Exit Function
GetText_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure GetText of Module ExportMod"
End Function


Private Sub MaskEdBox1_GotFocus(Index As Integer)
If Opt = "add" Or Opt = "mod" Then
    Me.stbar.Panels(2).Text = "Enter Invoice Date"
End If
End Sub

Private Sub MaskEdBox1_LostFocus(Index As Integer)
'If Index = 1 Then
'    If IsDate(MaskEdBox1(1).Text) = True Then
'
'    ElseIf MaskEdBox1(1).Text = "__/__/____" Then
'        MsgBox " Invoice Date must not be emtpy", vbInformation, head
'        'MaskEdBox1(1).SetFocus
'        'Exit Sub
'    Else
'        MsgBox " Please enter valid date", vbInformation, head
'        MaskEdBox1(1).Text = "__/__/____"
'        MaskEdBox1(1).SetFocus
'        Exit Sub
'    End If
'
'End If
End Sub

Private Sub MaskEdBox1_Validate(Index As Integer, Cancel As Boolean)
If Index = 1 Then
If IsDate(MaskEdBox1(1).Text) = True Then
        
    ElseIf MaskEdBox1(1).Text = "__/__/____" Then
        MsgBox " Invoice Date must not be emtpy", vbInformation, head
        MaskEdBox1(1).SetFocus
        Exit Sub
    Else
        MsgBox " Please enter valid date", vbInformation, head
        MaskEdBox1(1).Text = "__/__/____"
        MaskEdBox1(1).SetFocus
        Exit Sub
    End If
 End If
End Sub

Private Sub Option1_Click()
Frame1.Visible = False
Frame2.Visible = False

    If CustId = "COTTON" Then
     Set RSnew = New Recordset
     RSnew.Open "Select * from ig_Woutpasshd where Doc_no='" & txtfields(18) & "' and divcode='" & Divcode & "' and doc_date='" & Format(MaskEdBox1(0), "dd-MMM-yyyy") & "' ", DB, adOpenStatic, adLockReadOnly
    
        If Not RSnew.EOF Then
            Set Rs = New Recordset
            'Rs.Open "select a.Docno,VehicleOutward_date,Outtime,a.vehicleno,a.DriverName,c.Name,e.description,D.Description as Vehicle,a.loadtype,WeighBridgeRefNo,G.SLNAME,A.ARTICLE AS AR_NAME from io_VehicleOutward a," & _
                    " io_driver b, ig_Carrier c,io_transactionmode e,PW_VECHTYPE d,FA_SLMAS G  where Docno='" & txtfields(18) & "'  and a.divcode='" & divcode & "'  and VehicleOutward_date='" & Format(MaskEdBox1(0).Text, "dd-MMM-yyyy") & "'" & _
                    " and a.DriverCode*=b.Code and a.CarrierCode*=c.Carrier_code and e.code=a.VehicleTypeCode and a.VehicleName_Code*=d.vech_Code and A.divcode*=D.divcode AND A.PARTY*=G.SLCODE", db, adOpenStatic, adLockReadOnly
                    
           ' rs.Open " SELECT distinct a.doc_no as Docno,a.doc_date AS  VehicleOutward_date,a.del_date AS  Outtime,a.Vehicle_no as vehicleno," & _
                    " c.Name,G.SLNAME,a.packs,a.total_kgs,p.short_code,b.inv_no from ig_Woutpasshd a,ig_WoutpassDT b, ig_Carrier c,FA_SLMAS G,ig_winvhd i,IG_RPRODUCT p  where a.divcode=p.divcode and b.product_code=p.product_code and a.doc_no=b.doc_no " & _
                    " AND a.doc_date=b.doc_date AND a.divcode=b.divcode and a.Doc_no='" & txtfields(18) & "'  and a.divcode='" & divcode & "'  and a.doc_date='" & Format(MaskEdBox1(0).Text, "dd-MMM-yyyy") & "' " & _
                    " and a.carrier_code*=c.Carrier_code AND i.INV_NO=b.inv_no AND i.INV_TYPE=b.inv_tye AND i.divcode=b.divcode AND i.CUST_CODE=g.slcode order by b.inv_no ", DB, adOpenStatic, adLockReadOnly
    
    ' below code command on 18-09-2019
    '*= and =* joined was changed inner , right and left joins
          '  rs.Open " SELECT distinct a.doc_no as Docno,a.doc_date AS  VehicleOutward_date,a.del_date AS  Outtime,a.Vehicle_no as vehicleno, c.Name,G.SLNAME,a.packs,a.total_kgs,p.scrdesc as short_code,b.inv_no " & _
                    " from ig_Woutpasshd a,ig_WoutpassDT b, ig_Carrier c,FA_SLMAS G,ig_winvhd i,ig_scraptype p  where a.divcode=p.divcode and b.product_code=p.scrtyp AND a.doc_no=b.doc_no  AND a.doc_date=b.doc_date AND a.divcode=b.divcode and a.Doc_no='" & TXTFIELDS(18) & "'   and a.divcode='" & divcode & "' and a.doc_date='" & Format(MaskEdBox1(0).Text, "dd-MMM-yyyy") & "'  and a.carrier_code*=c.Carrier_code AND i.INVoNO=b.inv_no AND " & _
                    " i.INV_TYPE=b.inv_tye AND i.divcode=b.divcode AND i.PARTY_CODE=g.slcode order by b.inv_no ", db, adOpenStatic, adLockReadOnly
            
            Rs.Open " SELECT distinct a.doc_no as Docno,a.doc_date AS  VehicleOutward_date,a.del_date AS  Outtime,a.Vehicle_no as vehicleno, c.Name,G.SLNAME,a.packs,a.total_kgs,p.scrdesc as short_code,b.inv_no " & _
                    " from ig_Woutpasshd a inner join ig_WoutpassDT b on a.doc_no=b.doc_no  AND a.doc_date=b.doc_date AND a.divcode=b.divcode  left join  ig_Carrier c on    a.carrier_code=c.Carrier_code left join ig_winvhd i on  i.INVoNO=b.inv_no and i.INV_TYPE=b.inv_tye AND i.divcode=b.divcode left join FA_SLMAS G on  i.PARTY_CODE=g.slcode left join ig_scraptype p on  a.divcode=p.divcode and b.product_code=p.scrtyp where a.Doc_no='" & txtfields(18) & "'   and a.divcode='" & Divcode & "' and a.doc_date='" & Format(MaskEdBox1(0).Text, "dd-MMM-yyyy") & "' " & _
                    " order by b.inv_no ", DB, adOpenStatic, adLockReadOnly
            

                    PRO = ""
                    pro1 = ""
                    inv1 = ""
                    in1 = ""
                    Do While Not Rs.EOF
                        If pro1 <> Rs("short_code") Then
                            PRO = PRO + Rs("short_code") + ","
                            pro1 = Rs("short_code")
                        End If
                        If Rs("inv_no") <> in1 Then
                            inv1 = inv1 + CStr(Val(Right(Rs("inv_no"), 6))) + ","
                            in1 = Rs("inv_no")
                        End If
                        Rs.MoveNext
                    Loop
                    Rs.MoveFirst
        End If
    
        If Rs.RecordCount > 0 Then
                If Rs.RecordCount = 0 Then
                    MsgBox "No Records Found", vbInformation, head
                    Exit Sub
                End If
                'Dim pg1 As String
    
                Set RPTV = New Report.ReportView
                a = FreeFile
                Close
                'Open KALFOLDERDATA & "\material_inward.TXT" For Output As #a
               ' Open "c:\Vehicle_Outwardsales.txt" For Output As #a
                Open KALFOLDERDATA & "\Vehicle_Outwardsales.TXT" For Output As #a
                Print #a, Chr(15)
                pg1 = 1
                Str = CStr(Format(pdate, "dd/mm/yy")) + Space(4)
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a, Space(24) + Padr(Rs("docno"), 10, " ") & Space(40) + Padr(Format(Rs("VehicleOutward_date"), "DD/MM/YY"), 8, " ")
                  Print #a,
                  Print #a, Space(24) + Padr(Trim(Rs("SLNAME")), 70, " ")
                  Print #a,
                  Print #a,
                  Print #a, Space(24) + Padr((Mid(PRO, 1, Len(PRO) - 1)) & " (" & Format(Rs("total_kgs"), "#.000") & " Kgs) Bags=> " & Rs("packs"), 70, " ")
                  Print #a,
                  Print #a, Space(24) + Padr(Rs("vehicleno") & " / Inv. No : " & Mid(inv1, 1, Len(inv1) - 1), 60, " ")
                  Print #a,
                  Print #a, Space(24) + Padr(Format(Rs("outtime"), "hh:mm AM/PM"), 8, " ")
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Print #a,
                  Close #a
'                  Open "c:\Vehicle_Outwardsales.bat" For Output As #a
'                  Print #a, "c:"
'                  Print #a, "cd\"
'                  Print #a, "type Vehicle_Outwardsales.txt>prn"
'                  RPTV.txtfile = "c:\Vehicle_Outwardsales.txt"
'                  RPTV.Batfile = "c:\Vehicle_Outwardsales.bat"
                 a = FreeFile
                 Call KALBATPROCESS("Vehicle_Outwardsales")
        Else
            MsgBox "No Records Found"
            Exit Sub
        End If
Else
    Me.MousePointer = vbHourglass
    
    Set rep = New Report.ReportView
    a = FreeFile
    Dim pg As Integer
    Dim co As Integer
    Dim pl As Integer
    Dim stwinvno As String
    pl = 60
    pg = 1
    co = 0
    'Open "c:\SCRAPOutPreprint.txt" For Output As #a
     Open KALFOLDERDATA & "\SCRAPOutPreprint.TXT" For Output As #a
    
    Print #a,
    Print #a, Space(55) + Chr(27) + "E" + "SL. NO.  : " & Padl(txtfields(18).Text, 12, "") + Chr(27) + "F"
    Print #a, Space(55) + Chr(27) + "E" + "DATE     : " & Padl(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "") + Chr(27) + "F"
    Print #a,
    Print #a, Space(55) + Chr(27) + "E" + "SCARP SALES OUT PASS" + Chr(27) + "F"
    Print #a,
    Print #a, Space(55) + "IN TIME  : " & Space(10) & "OUT TIME :"
    Print #a,
    Print #a, Space(5) + "SL.NO." & Space(3) & "DESCRIPTION" & Space(35) & "UOM" & Space(10) & "QTY"
    Print #a, Space(5) + Padr("", 80, "-")
    
    Set Rs = New Recordset
    Rs.Open "Select a.Sno, b.scrdesc, a.Uom, a.KGS, a.Inv_No from ig_woutpassdt a, ig_scraptype b Where a.Divcode = b.Divcode And A.PRODuct_CODE=B.scrtyp  And a.Divcode = '" & Divcode & "' And a.Doc_no = '" & txtfields(18).Text & "' And a.Doc_date = '" & Format(MaskEdBox1(0).Text, "yyyy-mm-dd") & "'", DB, adOpenStatic, adLockBatchOptimistic
    Do While Not Rs.EOF
        Print #a, Space(5) + Padl(Rs("Sno"), 2, "") & Space(7) & Padr(Rs(1), 40, "") & Space(5) & Padr(Rs(2), 5, "") & Space(2) & Padl(Rs(3), 10, "")
        stwinvno = stwinvno & Rs(4) & ","
        co = co + 1
        Rs.MoveNext
    Loop
    
    For I = co To 12
        Print #a,
    Next
    
    stwinvNo1 = Trim(Mid(stwinvno, 1, Len(stwinvno) - 1))
    stwinvNo2 = Mid(stwinvNo1, 1, 54)
    stwinvNo3 = Mid(stwinvNo1, 55, 53)
        
    Print #a, Space(5) + "Invoice No.       : " & Trim(Mid(stwinvNo2, 1, Len(stwinvno) - 1))
    If stwinvNo3 <> "" Then
        Print #a, Space(5) + "                  : " & stwinvNo3
        Print #a, Space(5) + "Dated             : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "")
    Else
        Print #a, Space(5) + "Dated             : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "")
        Print #a,
    End If
    
'    Print #a, Space(5) + "Invoice No.       : " & Trim(Mid(stwinvno, 1, Len(stwinvno) - 1)) & Space(5) & "Dated  : " & Padr(Format(MaskEdBox1(0).Text, "dd/mm/yyyy"), 12, "")
'    Print #a,
    
    Print #a, Space(5) + "Cash Receipt No.  : " & Space(10) & "Dated : " & Space(10) & "Amount   : "
    Print #a,
    Print #a, Space(5) + Chr(27) + "E" + "Total......   " & Space(52) & Padl(txtfields(3).Text, 5, "") + Chr(27) + "F"
    Print #a, Space(5) + Padr("", 80, "=")
    Print #a, Space(5) + "Destination Place     : " & Padr(txtfields(1).Text, 50, "")
    Print #a, Space(5) + "Lorry No              : " & Padr(txtfields(2).Text, 50, "")
    Print #a, Space(5) + "Removal Time          : " & Padr(txtfields(16).Text, 10, "")
    
    Print #a, Chr(12)
    Close #a
'    Open "c:\SCRAPOutPreprint.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type SCRAPOutPreprint.txt > prn"
'    Close #a
'    REP.txtfile = "c:\SCRAPOutPreprint.txt"
'    REP.Batfile = "c:\SCRAPOutPreprint.bat"
     a = FreeFile
     Call KALBATPROCESS("SCRAPOutPreprint")
    Me.MousePointer = vbNormal
End If

End Sub

Private Sub Option2_Click()
Frame2.Visible = True
UserFooter1.Load
End Sub

Private Sub txtfields_Change(Index As Integer)

    Dim dGrossWt As Double
    Dim dNetWt   As Double
    Dim dDiff    As Double


    
    
If Index = 0 Then
 Set rs1 = New Recordset
        rs1.Open "select name from IG_CARRIER where CARRIER_CODE='" & txtfields(Index).Text & "'", DB
        If Not rs1.EOF Then
            txtfields(4).Text = rs1(0)
        Else
            txtfields(4).Text = ""
            txtfields(0).Text = ""
        End If
ElseIf Index = 6 Then
 Set rs1 = New Recordset
        rs1.Open "select name from IG_Area where Area_CODE='" & txtfields(Index).Text & "'", DB
        If Not rs1.EOF Then
            txtfields(1).Text = rs1(0)
        Else
            txtfields(1).Text = ""
            txtfields(6).Text = ""
        End If
End If

If Opt = "add" Or Opt = "mod" Then
        ' Silent calc — no MsgBox here, just live update
    If IsNumeric(txtfields(5).Text) And _
       IsNumeric(txtfields(9).Text) Then

        dGrossWt = Val(txtfields(5).Text)
        dNetWt = Val(txtfields(9).Text)
        dDiff = dGrossWt - dNetWt

        ' Show difference — highlight negative in red
        If dDiff < 0 Then
            txtfields(10).Text = Format(dDiff, "0.000")
            txtfields(10).ForeColor = vbRed       ' Visual warning
        Else
            txtfields(10).Text = Format(dDiff, "0.000")
            txtfields(10).ForeColor = vbBlack
        End If

    Else
        txtfields(10).Text = ""
    End If
End If

End Sub

Private Sub txtFields_GotFocus(Index As Integer)
If Opt = "add" Or Opt = "mod" Then
    Select Case Index
    Case 1
    Me.stbar.Panels(2).Text = "Enter Destination Maximum of 30 Characters"
    Case 0
        If txtfields(6).Text = " " Or Len(txtfields(6).Text) = 0 Then
        txtfields(6).SetFocus
        Exit Sub
        End If
    Me.stbar.Panels(2).Text = "Select Carrier Code form the List"
    Case 2
    If txtfields(0).Text = " " Or Len(txtfields(0).Text) = 0 Then
        txtfields(0).SetFocus
        Exit Sub
        End If
    Me.stbar.Panels(2).Text = "Enter Vehicle No Maximun of 15 Characters"
    Case 6
    Me.stbar.Panels(2).Text = "Select Area Code form the List"
End Select
End If

End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
If Opt = "add" Or Opt = "mod" Then
Select Case Index
Case 3, 5
    Call ToNum(txtfields(Index), 12, KeyAscii)
Case 2
    Call ToAlphanum(txtfields(Index), 15, KeyAscii)
    Call ToUpCase(txtfields(Index), KeyAscii)
Case 0, 6
    Call ToAlphanum(txtfields(Index), 5, KeyAscii)
End Select
End If

End Sub

Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
Select Case Index
    Case 6
        If Record_Exists("ig_Area", "Area Name Not Found") = False Then Exit Sub
        If Opt = "add" Or Opt = "mod" Then
              LookUp.clear = True
              LookUp.query = "select Area_code""Area Code"",Name  from ig_Area"
              LookUp.DefCol = "Name"
              LookUp.Caption = "Area Listing"
              LookUp.ALIGN = "2000,4500"
              LookUp.Show vbModal
              If LookUp.Cancel = False Then
                    txtfields(6).Text = LookUp.Fields(0)
                    txtfields(1).Text = LookUp.Fields(1)
                    LookUp.clear = True
                    txtfields(0).SetFocus
                    Exit Sub
              Else
                    txtfields(6).Text = ""
                    txtfields(1).Text = ""
                    txtfields(6).SetFocus
                    Exit Sub
              End If
        End If
    Case 0
        If Record_Exists("ig_Carrier", "Area Name Not Found") = False Then Exit Sub
        If Opt = "add" Or Opt = "mod" Then
              LookUp.clear = True
              LookUp.query = "select Carrier_Code""Carrier Code"",Name  from ig_Carrier"
              LookUp.DefCol = "Name"
              LookUp.Caption = "Carrier Listing"
              LookUp.ALIGN = "2000,4500"
              LookUp.Show vbModal
              If LookUp.Cancel = False Then
                    txtfields(0).Text = LookUp.Fields(0)
                    txtfields(4).Text = LookUp.Fields(1)
                    LookUp.clear = True
                    txtfields(2).SetFocus
                    Exit Sub
              Else
                    txtfields(0).Text = ""
                    txtfields(4).Text = ""
                    txtfields(2).SetFocus
              End If
        End If
End Select
End Sub
