VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{93E07915-5FBB-11D5-87AB-00C0A8562C82}#1.0#0"; "KSLDESC.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form Producttype 
   Caption         =   "Product Type"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11595
   KeyPreview      =   -1  'True
   LinkTopic       =   "form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6810
   ScaleWidth      =   11595
   WindowState     =   2  'Maximized
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   840
      Top             =   4680
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3735
      Left            =   1440
      TabIndex        =   33
      Top             =   1440
      Width           =   8910
      _ExtentX        =   15716
      _ExtentY        =   6588
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "General Details"
      TabPicture(0)   =   "Producttype.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   3240
         Left            =   120
         TabIndex        =   34
         Top             =   345
         Width           =   8655
         Begin VB.TextBox txtfields 
            DataField       =   "description"
            Height          =   360
            Index           =   1
            Left            =   2205
            MaxLength       =   45
            TabIndex        =   13
            Top             =   300
            Width           =   6000
         End
         Begin VB.TextBox txtfields 
            DataField       =   "notify_code"
            Height          =   360
            Index           =   5
            Left            =   1545
            MaxLength       =   2
            TabIndex        =   23
            Top             =   2482
            Width           =   600
         End
         Begin VB.TextBox txtfields 
            Height          =   360
            Index           =   24
            Left            =   2205
            MaxLength       =   35
            TabIndex        =   48
            Top             =   2482
            Width           =   3615
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "TCS_PER"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Height          =   360
            Index           =   29
            Left            =   1545
            MaxLength       =   6
            TabIndex        =   20
            Top             =   1942
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "ECONTCS_PER"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   28
            Left            =   4845
            MaxLength       =   6
            TabIndex        =   21
            Top             =   1942
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "HSONTCS_PER"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   27
            Left            =   7410
            MaxLength       =   6
            TabIndex        =   22
            Top             =   1942
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "HsCess_Per"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   26
            Left            =   7410
            MaxLength       =   6
            TabIndex        =   19
            Top             =   1402
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "edUcess_per"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   25
            Left            =   4845
            MaxLength       =   6
            TabIndex        =   18
            Top             =   1402
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "cess_per"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   4
            Left            =   1545
            MaxLength       =   6
            TabIndex        =   17
            Top             =   1402
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "aed_per"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   3
            Left            =   7410
            MaxLength       =   6
            TabIndex        =   16
            Top             =   862
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            Alignment       =   1  'Right Justify
            DataField       =   "bed_per"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2057
               SubFormatType   =   1
            EndProperty
            Enabled         =   0   'False
            Height          =   360
            Index           =   2
            Left            =   4845
            MaxLength       =   6
            TabIndex        =   15
            Top             =   862
            Width           =   945
         End
         Begin VB.TextBox txtfields 
            DataField       =   "product_type"
            Height          =   360
            Index           =   0
            Left            =   1545
            MaxLength       =   2
            TabIndex        =   12
            Top             =   300
            Width           =   615
         End
         Begin VB.ComboBox Combo1 
            DataField       =   "product_cat"
            Height          =   315
            ItemData        =   "Producttype.frx":001C
            Left            =   1545
            List            =   "Producttype.frx":0029
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   870
            Width           =   1620
         End
         Begin VB.ComboBox Combo2 
            DataField       =   "blended"
            Height          =   315
            ItemData        =   "Producttype.frx":0055
            Left            =   6960
            List            =   "Producttype.frx":005F
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   2490
            Width           =   1380
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "TCS %"
            Height          =   195
            Index           =   20
            Left            =   210
            TabIndex        =   47
            Top             =   2010
            Width           =   480
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "EC ON TCS %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   19
            Left            =   3465
            TabIndex        =   46
            Top             =   2010
            Width           =   1020
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "HSc ON TCS %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   18
            Left            =   6120
            TabIndex        =   45
            Top             =   2010
            Width           =   1125
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "HSc CESS %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   17
            Left            =   6090
            TabIndex        =   44
            Top             =   1470
            Width           =   945
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Edu.CESS %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   13
            Left            =   3465
            TabIndex        =   43
            Top             =   1470
            Width           =   915
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Product Type"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   210
            TabIndex        =   41
            Top             =   390
            Width           =   960
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Product Category"
            Height          =   195
            Index           =   1
            Left            =   210
            TabIndex        =   40
            Top             =   930
            Width           =   1230
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "B.E.D %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   2
            Left            =   3465
            TabIndex        =   39
            Top             =   930
            Width           =   585
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "A.E.D %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   3
            Left            =   6090
            TabIndex        =   38
            Top             =   930
            Width           =   585
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "CESS %"
            Enabled         =   0   'False
            Height          =   195
            Index           =   4
            Left            =   210
            TabIndex        =   37
            Top             =   1470
            Width           =   585
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Notify "
            DataField       =   "Notify_code"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   5
            Left            =   210
            TabIndex        =   36
            Top             =   2550
            Width           =   450
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Blended"
            DataField       =   "Blended"
            Height          =   195
            Index           =   6
            Left            =   6090
            TabIndex        =   35
            Top             =   2550
            Width           =   585
         End
      End
   End
   Begin VB.Frame Buttonframe 
      Height          =   705
      Left            =   -30
      TabIndex        =   10
      Top             =   -120
      Width           =   11850
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   4
         Left            =   4875
         Picture         =   "Producttype.frx":0070
         Style           =   1  'Graphical
         TabIndex        =   77
         ToolTipText     =   "GST Transaction Invoice"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":04B2
         Height          =   550
         Index           =   8
         Left            =   3240
         Picture         =   "Producttype.frx":08FC
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Last Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Cancel          =   -1  'True
         CausesValidation=   0   'False
         DownPicture     =   "Producttype.frx":0C5E
         Height          =   550
         Index           =   10
         Left            =   4290
         Picture         =   "Producttype.frx":0F68
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancel "
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":12E4
         Height          =   550
         Index           =   9
         Left            =   3750
         Picture         =   "Producttype.frx":15EE
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Save"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":1990
         Height          =   550
         Index           =   11
         Left            =   5400
         Picture         =   "Producttype.frx":1DDA
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Exit"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":216F
         Height          =   550
         Index           =   7
         Left            =   2715
         Picture         =   "Producttype.frx":25B9
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Previous Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         Height          =   550
         Index           =   3
         Left            =   11100
         Picture         =   "Producttype.frx":2909
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "List"
         Top             =   120
         Visible         =   0   'False
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":2CA0
         Height          =   550
         Index           =   1
         Left            =   570
         Picture         =   "Producttype.frx":2FAA
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Modify"
         Top             =   135
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":3324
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
         Picture         =   "Producttype.frx":362E
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Delete"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":39CA
         Height          =   550
         Index           =   5
         Left            =   1665
         Picture         =   "Producttype.frx":3E14
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "First Record"
         Top             =   120
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":4179
         Height          =   550
         Index           =   0
         Left            =   45
         Picture         =   "Producttype.frx":4483
         Style           =   1  'Graphical
         TabIndex        =   0
         ToolTipText     =   "Add"
         Top             =   120
         UseMaskColor    =   -1  'True
         Width           =   520
      End
      Begin VB.CommandButton BUTTON 
         DownPicture     =   "Producttype.frx":4816
         Height          =   550
         Index           =   6
         Left            =   2190
         Picture         =   "Producttype.frx":4C60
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
         Left            =   7320
         TabIndex        =   26
         Top             =   255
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
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   9105
         TabIndex        =   25
         Top             =   255
         Width           =   630
      End
   End
   Begin MSComctlLib.StatusBar stbar 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   42
      Top             =   6510
      Width           =   11595
      _ExtentX        =   20452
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
            TextSave        =   "25/12/2025"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "06:05 PM"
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
   Begin VB.Frame Frame3 
      Height          =   4500
      Left            =   1560
      TabIndex        =   27
      Top             =   1440
      Visible         =   0   'False
      Width           =   8940
      Begin VB.CommandButton lovok 
         Caption         =   "&OK"
         Default         =   -1  'True
         DownPicture     =   "Producttype.frx":4FAD
         Height          =   660
         Left            =   3120
         Picture         =   "Producttype.frx":5393
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   3735
         Width           =   1185
      End
      Begin VB.CommandButton lovcancel 
         Caption         =   "&Cancel"
         DownPicture     =   "Producttype.frx":5759
         Height          =   660
         Left            =   4815
         Picture         =   "Producttype.frx":5B3B
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   3735
         Width           =   1185
      End
      Begin KSLDESCOCX.Ksldesc Ksldesc1 
         Height          =   3180
         Left            =   885
         TabIndex        =   30
         Top             =   450
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   5609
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
         TabIndex        =   31
         Top             =   120
         Width           =   8865
      End
   End
   Begin VB.Frame Frame2 
      Height          =   3255
      Left            =   1710
      TabIndex        =   49
      Top             =   1740
      Visible         =   0   'False
      Width           =   8655
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   15
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   67
         Top             =   165
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   16
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   66
         Top             =   504
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   17
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   65
         Top             =   843
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   18
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   64
         Top             =   1174
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "tax_ac_l"
         Height          =   300
         Index           =   6
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   63
         Top             =   150
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "tax_ac_is"
         Height          =   300
         Index           =   7
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   62
         Top             =   504
         Width           =   1155
      End
      Begin VB.TextBox txtfields 
         DataField       =   "sale_ac_l"
         Height          =   300
         Index           =   8
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   61
         Top             =   843
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "sale_ac_is"
         Height          =   285
         Index           =   9
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   60
         Top             =   1182
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "aed_ac_is"
         Height          =   300
         Index           =   14
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   59
         Top             =   2865
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   23
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   58
         Top             =   2865
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   22
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   57
         Top             =   2523
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   21
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   56
         Top             =   2184
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   20
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   55
         Top             =   1845
         Width           =   5160
      End
      Begin VB.TextBox txtfields 
         DataField       =   "aed_ac_l"
         Height          =   300
         Index           =   13
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   54
         Top             =   2184
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "bed_ac_is"
         Height          =   300
         Index           =   12
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   53
         Top             =   2523
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "bed_ac_l"
         Height          =   300
         Index           =   11
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   52
         Top             =   1845
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "sale_ac_ex"
         Height          =   300
         Index           =   10
         Left            =   2145
         MaxLength       =   6
         TabIndex        =   51
         Top             =   1506
         Width           =   1170
      End
      Begin VB.TextBox txtfields 
         DataField       =   "glhead"
         Height          =   300
         Index           =   19
         Left            =   3390
         MaxLength       =   35
         TabIndex        =   50
         Top             =   1506
         Width           =   5160
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "AED A/c Inter State"
         DataField       =   "AED_AC_IS"
         Height          =   195
         Index           =   16
         Left            =   210
         TabIndex        =   76
         Top             =   2925
         Width           =   1425
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "AED A/c Local"
         DataField       =   "AED_AC_L"
         Height          =   195
         Index           =   15
         Left            =   210
         TabIndex        =   75
         Top             =   2235
         Width           =   1080
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "BED A/c Inter state"
         DataField       =   "BED_AC_IS"
         Height          =   195
         Index           =   14
         Left            =   210
         TabIndex        =   74
         Top             =   2580
         Width           =   1395
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "BED A/c Local"
         DataField       =   "BED_AC_L"
         Height          =   195
         Index           =   12
         Left            =   210
         TabIndex        =   73
         Top             =   1905
         Width           =   1080
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Sales A/c Excess"
         DataField       =   "SALE_AC_EX"
         Height          =   195
         Index           =   11
         Left            =   210
         TabIndex        =   72
         Top             =   1560
         Width           =   1260
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Sales A/c  Inter State"
         DataField       =   "SALE_AC_IS"
         Height          =   195
         Index           =   10
         Left            =   210
         TabIndex        =   71
         Top             =   1230
         Width           =   1530
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Sales A/c Local"
         DataField       =   "SALE_AC_L"
         Height          =   195
         Index           =   9
         Left            =   210
         TabIndex        =   70
         Top             =   900
         Width           =   1140
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tax A/c Inter State"
         DataField       =   "TAX_AC_IS"
         Height          =   195
         Index           =   8
         Left            =   210
         TabIndex        =   69
         Top             =   555
         Width           =   1365
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tax A/c Local"
         DataField       =   "TAX_AC_L"
         Height          =   195
         Index           =   7
         Left            =   210
         TabIndex        =   68
         Top             =   225
         Width           =   1020
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Product Type"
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
      Left            =   1530
      TabIndex        =   32
      Top             =   885
      Width           =   1725
   End
End
Attribute VB_Name = "Producttype"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim Rs As Recordset
Dim rs1 As Recordset
Dim DB As Connection
Dim Opt As String
Dim sl, i_auto, KeyAscii As Integer
Dim rep As Report.ReportView
Dim found1, found2, found3 As Boolean
Dim a As Integer
Dim f As Integer
Dim co As Integer
Dim I As Integer
Dim pg As Integer
Dim Str As String
Dim FLG As String
Dim rec As Recordset
Public Sub bindcontls()
On Error Resume Next
Dim otext As TextBox
  'Binding  the text boxes to the data source
For Each otext In Me.txtfields
    Set otext.DataSource = adoPrimaryRS
Next
End Sub
Private Sub BUTTON_Click(Index As Integer)
On Error GoTo BUTTON_Click_Error

Select Case Index
Case 4
    Dim clsCryRptProdtyp As New clsCrystal
      Set clsCryRptProdtyp.cryRept = Cry_setup_prductyp
      clsCryRptProdtyp.CrystalPrint
                    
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
    Screen.MousePointer = 11
    desc.Caption = "Addition"
    Set Rs = New Recordset
    Rs.Open "SELECT cOUNT(*) FROM ig_param where fa_link='Y' and divcode = '" & divcode & "'", DB, adOpenStatic
    If Rs(0) = 0 Then
       FLG = "u"
      ' SSTab1.TabEnabled(1) = False
       Frame2.Enabled = False
    Else
       Frame2.Enabled = True
       FLG = ""
       If Record_Exists1("ig_param where tax_transfer='P'") = False Then 'Local Function that avoids the Message "No Records Found"
          txtfields(6).Enabled = False
          txtfields(7).Enabled = False
          txtfields(15).Enabled = False
          txtfields(16).Enabled = False
       Else
          txtfields(6).Enabled = True
          txtfields(7).Enabled = True
          txtfields(15).Enabled = True
          txtfields(16).Enabled = True
      End If
      If Record_Exists1("ig_param where SALE_transfer='P'") = False Then
         txtfields(8).Enabled = False
         txtfields(9).Enabled = False
         txtfields(10).Enabled = False
         txtfields(17).Enabled = False
         txtfields(18).Enabled = False
         txtfields(19).Enabled = False
      Else
         txtfields(8).Enabled = True
         txtfields(9).Enabled = True
         txtfields(10).Enabled = True
         txtfields(17).Enabled = True
         txtfields(18).Enabled = True
         txtfields(19).Enabled = True
      End If
      If Record_Exists1("ig_param where duty_transfer='P'") = False Then
         txtfields(11).Enabled = False
         txtfields(12).Enabled = False
         txtfields(13).Enabled = False
         txtfields(14).Enabled = False
         txtfields(20).Enabled = False
         txtfields(21).Enabled = False
         txtfields(22).Enabled = False
         txtfields(23).Enabled = False
      Else
         txtfields(11).Enabled = True
         txtfields(12).Enabled = True
         txtfields(13).Enabled = True
         txtfields(14).Enabled = True
         txtfields(20).Enabled = True
         txtfields(21).Enabled = True
         txtfields(22).Enabled = True
         txtfields(23).Enabled = True
      End If
    End If
    
    Opt = "add"
    stbar.Panels(2).Text = "Addition"
    Frame3.Visible = False
    Set adoPrimaryRS = New Recordset
'    adoPrimaryRS.Open "select PRODUCT_TYPE,DESCRIPTION,PRODUCT_CAT,BED_PER,AED_PER,CESS_PER,NOTIFY_CODE,entdate,user_id,BLENDED,TAX_AC_L,TAX_AC_IS,SALE_AC_L,SALE_AC_IS,SALE_AC_EX,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS from ig_producttype WHERE divcode = '" & divcode & "' and 1=2", db, adOpenStatic, adLockOptimistic
    adoPrimaryRS.Open "select PRODUCT_TYPE,DESCRIPTION,PRODUCT_CAT,BED_PER,AED_PER,CESS_PER,NOTIFY_CODE,entdate,user_id,BLENDED,TAX_AC_L,TAX_AC_IS,SALE_AC_L,SALE_AC_IS,SALE_AC_EX,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS,EDUCESS_PER,HSCESS_PER,ECONTCS_PER,HSONTCS_PER,TCS_PER from ig_producttype WHERE 1=2", DB, adOpenStatic, adLockOptimistic
    Call bindcontls
    Call ENABLCONTLS
    adoPrimaryRS.AddNew
    SSTab1.TabEnabled(0) = True
    Frame1.Enabled = True
    DB.BeginTrans
    txtfields(25).Text = ""
    txtfields(26).Text = ""
    txtfields(15).Text = ""
    txtfields(16).Text = ""
    txtfields(17).Text = ""
    txtfields(18).Text = ""
    txtfields(19).Text = ""
    txtfields(20).Text = ""
    txtfields(21).Text = ""
    txtfields(22).Text = ""
    txtfields(23).Text = ""
    txtfields(3).Text = 0
    txtfields(4).Text = 0
    txtfields(2).Text = 0
    txtfields(25).Text = 0
    txtfields(26).Text = 0
    txtfields(27).Text = 0
    txtfields(28).Text = 0
    txtfields(29).Text = 0
    Call adddelmod(BUTTON)
    Screen.MousePointer = 0
    SSTab1.TabVisible(0) = True
    txtfields(0).Enabled = True
    txtfields(0).SetFocus
       
    
Case 1

    If Record_Exists("ig_producttype") = False Then Exit Sub
    Opt = "mod"
    'Screen.MousePointer = 11
    desc.Caption = "Modification"
    'Frame1.Enabled = True
    'Frame2.Enabled = True
'    stbar.Panels(2).Text = "Modification"
'    Ksldesc1.conn = connectstring
'    listlb.Caption = "Product Listing"
'    Ksldesc1.Table = "IG_producttype"
'    Ksldesc1.listfield1 = "product_type"
'    'Ksldesc1.listfield2 = "isnull(description,'  ')"
'    Ksldesc1.listfield2 = "description"
'    Frame3.Visible = True
'    SSTab1.Visible = False
    Call ENABLCONTLS
    Call bindcontls
    DB.BeginTrans
    'calling addmoddel procedure from module
    Call adddelmod(BUTTON)
    Call MODLOOKUP
    
    Screen.MousePointer = 0
Case 2
    'Deletion
    If Record_Exists("ig_producttype") = False Then Exit Sub
    Opt = "del"
    'Screen.MousePointer = 11
    desc.Caption = "Deletion"
    stbar.Panels(2).Text = "Deletion"
'    SSTab1.Visible = False
'    Frame3.Visible = True
'    listlb.Caption = "Product Listing"
'    Ksldesc1.conn = connectstring
'    Ksldesc1.Table = "IG_producttype"
'    Ksldesc1.listfield1 = "product_type"
'    Ksldesc1.listfield2 = "description"
    DB.BeginTrans
    Call adddelmod(BUTTON)
    Call MODLOOKUP
    'calling addmoddel procedure from module
    
   
    Screen.MousePointer = 0

Case 3
If Record_Exists("ig_producttype") = False Then Exit Sub
    Set rep = New Report.ReportView
    a = FreeFile
    pg = 1
    co = 0
    
          Call header(pg, co)
          Set Rs = New Recordset
          
          Rs.Open "select PRODUCT_TYPE,isnull(DESCRIPTION,' '),case PRODUCT_CAT when 'S' then 'CSY YARN' WHEN 'C'THEN 'COTTON YARN' WHEN 'N'then 'NCSY YARN' END PRODUCT_CAT,BED_PER,AED_PER,CESS_PER,isnull(NOTIFY_CODE,' '),isnull(BLENDED,' ')  from ig_producttype ", DB
          If Rs.BOF Then
          MsgBox "No records found.", vbInformation, head
          Close #f
          Exit Sub
          End If
          Print #a, Space(5) + String(122, "-")
          Print #a, Space(5) + "PRODUCTTYPE  DESCRIPTION                                   PRODUCTCAT    BED%     AED%   CESS%    NOTIFYCODE  BLENDED "
          Print #a, Space(5) + String(122, "-")
          For I = 1 To Rs.RecordCount
          Print #a, Space(5) + Padr(CStr(Rs(0)), 13, " "); Padr(CStr(Rs(1)), 46, " "); Padr(CStr(Rs(2)), 12, " ") + Padl(CStr(Format(Rs(3), "#0.00")), 6, " "); Padl(CStr(Format(Rs(4), "#0.00")), 9, " "); Padl(CStr(Format(Rs(5), "#0.00")), 8, " "); Space(4); Padr(CStr(Rs(6)), 12, " "); Padr(CStr(Rs(7)), 8, " ")
          
          co = co + 1
          
          If co > 53 Then
          pg = pg + 1
          co = 0
          Print #a, Chr(12)
          Call header(pg, co)
          End If
          
          Rs.MoveNext
          Next
            Print #a, Space(5) + String(122, "-")
            Print #a, Chr(12)
         Close #a
'          Open "c:\cust.bat" For Output As #a
'      Print #a, "cd\"
'      Print #a, "c:"
'      Print #a, "cd\"
'      Print #a, "type cust.txt > prn"

'    REP.txtfile = "c:\cust.txt"
'    REP.Batfile = "c:\cust.bat"

    a = FreeFile
    Call KALBATPROCESS("cust")
Case 4
    'Query
    Opt = "query"
    desc.Caption = "Query"
    stbar.Panels(2).Text = "Query"
    BUTTON(5).Enabled = True
    BUTTON(7).Enabled = True
    BUTTON(6).Enabled = True
    BUTTON(8).Enabled = True
         'calling query procedure from module
    'Call query(BUTTON)
Case 5
     'first
     desc.Caption = "Query"
   
     On Error GoTo GoFirstError
     adoPrimaryRS.MoveFirst
     BUTTON(5).Enabled = False
     BUTTON(7).Enabled = False
     BUTTON(6).Enabled = True
     BUTTON(8).Enabled = True
       stbar.Panels(2).Text = "First Record"
     Exit Sub
GoFirstError:

    
Case 6
     'next
      desc.Caption = "Query"
      On Error GoTo GoNextError
      If Not adoPrimaryRS.EOF Then
            adoPrimaryRS.MoveNext
            'Call bindcontls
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
         'moved off the end so go back
          adoPrimaryRS.MoveLast
         ' Call bindcontls
      End If
      'show the current record
      Exit Sub
GoNextError:
Case 7
    'Previous
     desc.Caption = "Query"
     On Error GoTo GoPrevError
     If Not adoPrimaryRS.BOF Then
        adoPrimaryRS.MovePrevious
        BUTTON(5).Enabled = True
        BUTTON(7).Enabled = True
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
    End If
    If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
        Beep
        'moved off the end so go back
        BUTTON(5).Enabled = False
        BUTTON(7).Enabled = False
        BUTTON(6).Enabled = True
        BUTTON(8).Enabled = True
        adoPrimaryRS.MoveFirst
        End If
    'show the current record
  
   Exit Sub

GoPrevError:

       
Case 8
     'last
     desc.Caption = "Query"
     stbar.Panels(2).Text = "Last Record"
     On Error GoTo GoLastError
     adoPrimaryRS.MoveLast
     BUTTON(5).Enabled = True
     BUTTON(7).Enabled = True
     BUTTON(6).Enabled = False
     BUTTON(8).Enabled = False
     stbar.Panels(2).Text = "Last Record"
     Exit Sub

GoLastError:

  
Case 9
     'Save
     'desc.Caption = "Save"
      Screen.MousePointer = vbHourglass
      If Opt = "mod" Or Opt = "add" Or Opt = "" Then
      If Combo1.Text = "" Then
        MsgBox "Please Enter Product category", vbInformation, head
        Combo1.SetFocus
        Exit Sub
     End If
     If Combo2.Text = "" Then
        MsgBox "Please Enter Blended", vbInformation, head
        Combo2.SetFocus
        Exit Sub
     End If
      
      If txtfields(0).Text = "" Then
      MsgBox "Please Enter Product type", vbInformation, head
      txtfields(0).SetFocus
      Exit Sub
      End If
      If txtfields(1).Text = "" Then
      MsgBox "Please Enter Product name", vbInformation, head
       txtfields(1).SetFocus
       Exit Sub
     End If
     If txtfields(2).Text = "" Then
     MsgBox "Please Enter Bed Percentage", vbInformation, head
      txtfields(2).SetFocus
      Exit Sub
     End If
     If txtfields(25).Text = "" Then
        MsgBox "Please Enter Edu Cess Percentage", vbInformation, head
        txtfields(25).SetFocus
        Exit Sub
     End If
     If txtfields(26).Text = "" Then
        MsgBox "Please Enter HS CESS PERCENTAGE", vbInformation, head
        txtfields(26).SetFocus
        Exit Sub
     End If
    If txtfields(29).Text = "" Then
     MsgBox "Please Enter TCS Percantage ", vbInformation, head
      txtfields(29).SetFocus
      Exit Sub
     End If
     If txtfields(25).Text = "" Then
        MsgBox "Please Enter EC ON TCS Percentage", vbInformation, head
        txtfields(25).SetFocus
        Exit Sub
     End If
     If txtfields(26).Text = "" Then
        MsgBox "Please Enter HSC on tcs Percentage", vbInformation, head
        txtfields(26).SetFocus
        Exit Sub
     End If
     If txtfields(3).Text = "" Then
     MsgBox "Please Enter Aed Percentage", vbInformation, head
      txtfields(3).SetFocus
      Exit Sub
     End If
    If txtfields(4).Text = "" Then
        MsgBox "Please Enter Cess Percentage", vbInformation, head
          txtfields(4).SetFocus
          Exit Sub
      End If
    If txtfields(5).Text = "" Then
     MsgBox "Please Enter Notify Code", vbInformation, head
    txtfields(5).SetFocus
    Exit Sub
End If
End If
     If Opt = "add" Then
         adoPrimaryRS("product_type") = txtfields(0).Text
         If Trim(txtfields(1).Text <> "") Then
            adoPrimaryRS("description") = txtfields(1).Text
          End If
         adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
         adoPrimaryRS("user_id") = usrid
         adoPrimaryRS("PRODUCT_CAT") = Left(Combo1.Text, 1)
         adoPrimaryRS("bed_per") = Val(txtfields(2).Text)
         adoPrimaryRS("aed_per") = Val(txtfields(3).Text)
         adoPrimaryRS("cess_per") = Val(txtfields(4).Text)
         adoPrimaryRS("blended") = Left(Combo2.Text, 1)
         adoPrimaryRS("notify_code") = txtfields(5).Text
         adoPrimaryRS("EDUCESS_PER") = Val(txtfields(25).Text)
         adoPrimaryRS("HSCESS_PER") = Val(txtfields(26).Text)
         adoPrimaryRS("ECONTCS_PER") = Val(txtfields(28).Text)
         adoPrimaryRS("HSONTCS_PER") = Val(txtfields(27).Text)
         adoPrimaryRS("TCS_PER") = Val(txtfields(29).Text)
         adoPrimaryRS.UpdateBatch adAffectAllChapters
         DB.CommitTrans
         MsgBox "Record Saved Successfully", vbInformation, head
         Screen.MousePointer = 0
         BUTTON(0).Enabled = True
        BUTTON(0).SetFocus
         GoTo SEND
       End If
      If Opt = "mod" Then
        adoPrimaryRS("entdate") = Format(Date, "yyyy-mm-dd")
        adoPrimaryRS("user_id") = usrid
        adoPrimaryRS("PRODUCT_CAT") = Left(Combo1.Text, 1)
        adoPrimaryRS("blended") = Left(Combo2.Text, 1)
        adoPrimaryRS("EDUCESS_PER") = Val(txtfields(25).Text)
        adoPrimaryRS("HSCESS_PER") = Val(txtfields(26).Text)
        adoPrimaryRS.UpdateBatch adAffectAllChapters
        DB.CommitTrans
        MsgBox "Record Modified Successfully", vbInformation, head
        GoTo SEND
        BUTTON(0).Enabled = True
        BUTTON(0).SetFocus
      End If

    If Opt = "del" Then
    On Error GoTo delerr
        a = MsgBox("Do you want to Delete the Record?", vbYesNo, head)
        
        If a = vbYes Then
            Dim chk As Recordset
            Set chk = New Recordset
            chk.Open "select count(distinct PRODUCT_TYPE) from ig_product where divcode='" & divcode & "' and PRODUCT_TYPE='" & txtfields(0).Text & "'", DB
            If chk(0) = 1 Then
                MsgBox "This product type Cannot be deleted as dependencies exist.", vbInformation, head
                Call BUTTON_Click(10)
            End If
            
            DB.Execute ("delete from ig_producttype where product_type='" & txtfields(0).Text & "'")
            DB.CommitTrans
            Screen.MousePointer = 0
            stbar.Panels(2).Text = "Record Deleted Successfully"
            MsgBox "Record Deleted Successfully", vbInformation, head
         Else
            DB.RollbackTrans
            Screen.MousePointer = 0
            stbar.Panels(2).Text = "Operation Cancelled"
          End If
        Opt = " "
        Call QUERY_MODE
        Screen.MousePointer = vbArrow
        BUTTON(0).SetFocus
    End If
delerr:
    If err.Number = -21472119500# Then
    MsgBox "This product Cannot be deleted as dependencies exist.", vbInformation, head
        Opt = "del"
        BUTTON_Click (10)
    End If
    If err.Number = -2147217900 Then
        MsgBox "This product Cannot be deleted as dependencies exist.", vbInformation, head
        DB.RollbackTrans
        Call QUERY_MODE
        Buttonframe.Enabled = True
        Screen.MousePointer = vbArrow
    End If
    

SEND:
    Opt = "qry"
    Call QUERY_MODE
    Call NEWFORM(BUTTON, GSNO)
    Screen.MousePointer = 0
    BUTTON(0).Enabled = True
    BUTTON(0).SetFocus
    SSTab1.Tab = 0
    SSTab1.TabVisible(0) = True
    Exit Sub
DELERR6:
        If CStr(Mid$(err.Description, InStr(err.Description, "ORA") + 4, 5)) = "02292" Then
            MsgBox "This product Cannot be deleted as dependencies exist.", vbOKOnly + vbCritical, head & "Deletion Message"
            Opt = "del"
            BUTTON_Click (10)
        End If
        SSTab1.TabVisible(1) = False
        SSTab1.TabVisible(0) = True
    SSTab1.TabVisible(1) = True
    
    
Case 10
    
    Frame3.Visible = False
    SSTab1.Visible = True
    desc.Caption = "Query"
     stbar.Panels(2).Text = "Cancel"
    Screen.MousePointer = 11
    Select Case Opt
    Case "mod"
        DB.RollbackTrans
    Case "add"
        DB.RollbackTrans
    Case "del"
        DB.RollbackTrans
    End Select
    If Opt <> "qry" Then
        Opt = "qry"
        Call QUERY_MODE
        Call NEWFORM(BUTTON, GSNO)
    End If
    Screen.MousePointer = 0
Case 11
    'EXIT
    Reset
    Unload Me
    
End Select

Exit Sub
BUTTON_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_Click of Form Producttype", vbInformation, head
End Sub

Private Sub BUTTON_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
   On Error GoTo BUTTON_KeyDown_Error

    If KeyCode = vbKeyAdd And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeySubtract And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyR And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyN And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyO And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyE And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyZ And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    End If

   On Error GoTo 0
   Exit Sub

BUTTON_KeyDown_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure BUTTON_KeyDown of Form Producttype", vbInformation, head

End Sub

Private Sub Combo1_Validate(Cancel As Boolean)
On Error GoTo Combo1_Validate_Error

If Combo1.Text = "" Then
   MsgBox "Please Enter Product category", vbInformation, head
   Cancel = True
End If

Exit Sub
Combo1_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_Validate of Form Producttype", vbInformation, head
End Sub

Private Sub Combo2_LostFocus()
On Error GoTo Combo2_LostFocus_Error

If Frame2.Enabled = True Then
   SSTab1.TabVisible(0) = False
   SSTab1.TabVisible(0) = True
End If

Exit Sub
Combo2_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo2_LostFocus of Form Producttype", vbInformation, head
End Sub

Private Sub Combo2_Validate(Cancel As Boolean)
On Error GoTo Combo2_Validate_Error

If Combo2.Text = "" Then
   MsgBox "Please Enter Blended", vbInformation, head
   Cancel = True
End If

Exit Sub
Combo2_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo2_Validate of Form Producttype", vbInformation, head
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error Resume Next

  If KeyCode = vbKeyA And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeyD And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        Call BUTTON_Click(3)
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
        ''Call BUTTON_Click(12)
    ElseIf KeyCode = vbKeyY And Shift = 2 Then
    ''    Call BUTTON_Click(13)
    End If


Exit Sub
Form_KeyDown_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_KeyDown ", vbInformation, head

End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error
    BUTTON(0).ToolTipText = "Add (Ctrl A)"
    BUTTON(1).ToolTipText = "Add (Ctrl M)"
    BUTTON(2).ToolTipText = "Add (Ctrl D)"
    BUTTON(3).ToolTipText = "Add (Ctrl L)"
    BUTTON(5).ToolTipText = "Add (Ctrl Left)"
    BUTTON(6).ToolTipText = "Add (Ctrl Down)"
    BUTTON(7).ToolTipText = "Add (Ctrl Up)"
    BUTTON(8).ToolTipText = "Add (Ctrl Right)"
    BUTTON(9).ToolTipText = "Add (Ctrl S)"
    BUTTON(10).ToolTipText = "Add (Ctrl BackSpace)"
    BUTTON(11).ToolTipText = "Add (Ctrl Q)"

Set DB = New Connection
DB.CursorLocation = adUseClient
DB.Open connectstring
Opt = "qry"
DATLAB.Caption = pdate
desc.Caption = "Query"
stbar.Panels(1).Text = head
SSTab1.TabVisible(0) = True
SSTab1.Tab = 0
Call QUERY_MODE

Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form Producttype", vbInformation, head
End Sub

Private Sub Form_Resize()
On Error Resume Next
stbar.Panels(2).Width = Me.Width - (stbar.Panels(1).Width + stbar.Panels(3).Width + stbar.Panels(4).Width)
End Sub

Private Sub lovcancel_Click()
On Error GoTo lovcancel_Click_Error

If Ksldesc1.listfield1 = "glcode" Then
   Frame3.Visible = False
   SSTab1.Visible = True
   Exit Sub
End If
SSTab1.Visible = True
Frame3.Visible = False
Opt = " "
DB.RollbackTrans
Call QUERY_MODE
BUTTON(0).Enabled = True
BUTTON(0).SetFocus

Exit Sub
lovcancel_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovcancel_Click of Form Producttype", vbInformation, head
End Sub

Private Sub lovok_Click()
On Error GoTo lovok_Click_Error

Select Case Ksldesc1.listfield1
Case "product_type"
   txtfields(0).Text = Ksldesc1.Code
   txtfields(1).Text = Ksldesc1.Description
   Call QUERY_MODE
Case "notify_code"
   txtfields(5).Text = Ksldesc1.Code
   txtfields(24).Text = Ksldesc1.Description
   SSTab1.Visible = True
   Combo2.SetFocus
Case "glcode"
   If FLG = "s" Then
      txtfields(6).Text = Ksldesc1.Code
      txtfields(15).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "se" Then
      txtfields(7).Text = Ksldesc1.Code
      txtfields(16).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "e" Then
      txtfields(8).Text = Ksldesc1.Code
      txtfields(17).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "n" Then
      txtfields(9).Text = Ksldesc1.Code
      txtfields(18).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "t" Then
      txtfields(10).Text = Ksldesc1.Code
      txtfields(19).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "el" Then
      txtfields(11).Text = Ksldesc1.Code
      txtfields(20).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "tw" Then
      txtfields(12).Text = Ksldesc1.Code
      txtfields(21).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "th" Then
      txtfields(13).Text = Ksldesc1.Code
      txtfields(22).Text = Ksldesc1.Description
      FLG = ""
   ElseIf FLG = "f" Then
      txtfields(14).Text = Ksldesc1.Code
      txtfields(23).Text = Ksldesc1.Description
      FLG = ""
   End If
End Select
SSTab1.Visible = True
Frame3.Visible = False
If Opt = "mod" Then
   SSTab1.Enabled = True
   txtfields(0).Enabled = False
   txtfields(1).Enabled = True
   txtfields(1).SetFocus
End If

Exit Sub
lovok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure lovok_Click of Form Producttype", vbInformation, head
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo adoPrimaryRS_MoveComplete_Error

If Opt = "qry" Or Opt = " " Or Opt = "mod" And Not adoPrimaryRS.EOF And Not adoPrimaryRS.BOF Then
   stbar.Panels(2).Text = "Record " & CStr(adoPrimaryRS.AbsolutePosition) & " to " & CStr(adoPrimaryRS.RecordCount)
   On Error GoTo err
   If adoPrimaryRS("blended") = "Y" Then
      Combo2.Text = "Y-yes"
   Else
      Combo2.Text = "N-No"
   End If
   If adoPrimaryRS("product_cat") = "C" Then
      Combo1.Text = "C-COTTON YARN"
   ElseIf adoPrimaryRS("product_cat") = "N" Then
      Combo1.Text = "N-NCSY YARN"
   ElseIf adoPrimaryRS("product_cat") = "S" Then
      Combo1.Text = "S-CSY YARN"
   End If
End If
Exit Sub
err:

Exit Sub
adoPrimaryRS_MoveComplete_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure adoPrimaryRS_MoveComplete of Form Producttype", vbInformation, head
End Sub

Public Sub ENABLCONTLS()
Dim X As TextBox
On Error GoTo ENABLCONTLS_Error

Frame1.Enabled = True
Frame2.Enabled = True
For Each X In Me.txtfields
    X.Locked = False
Next
Combo1.Locked = False
Combo2.Locked = False
txtfields(24).Locked = True
If Opt <> "add" Then
    txtfields(0).Locked = True
    txtfields(1).Locked = True
End If
Exit Sub
ENABLCONTLS_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure ENABLCONTLS of Form Producttype", vbInformation, head
End Sub

Public Sub disablcontls()
Dim tb As TextBox
On Error GoTo disablcontls_Error

Frame1.Enabled = False
Frame2.Enabled = False
For Each tb In Me.txtfields
    tb.Locked = True
Next
Combo1.Locked = True
Combo2.Locked = True

Exit Sub
disablcontls_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure disablcontls of Form Producttype", vbInformation, head
End Sub

Private Sub txtfields_Change(Index As Integer)
Dim rec As Recordset
On Error GoTo txtfields_Change_Error

On Error GoTo err
Select Case Index
Case 5
    Set rec = New Recordset
    On Error GoTo err
    rec.Open "select * from  ig_notify where notify_code='" & Trim(txtfields(5).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(5).Text <> "") Then
        txtfields(5).Text = rec(0)
        txtfields(24).Text = rec(1)
    Else
        txtfields(5).Text = ""
        txtfields(24).Text = ""
    End If

Case 6
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(6).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(6).Text <> "") Then
        txtfields(6).Text = rec(0)
        txtfields(15).Text = rec(1)
    Else
        txtfields(6).Text = ""
        txtfields(15).Text = ""
    End If

Case 7
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(7).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(7).Text <> "") Then
        txtfields(7).Text = rec(0)
        txtfields(16).Text = rec(1)
    Else
        txtfields(7).Text = ""
        txtfields(16).Text = ""
    End If

Case 8
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(8).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(8).Text <> "") Then
        txtfields(8).Text = rec(0)
        txtfields(17).Text = rec(1)
    Else
        txtfields(8).Text = ""
        txtfields(17).Text = ""
    End If

Case 9
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(9).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(9).Text <> "") Then
        txtfields(9).Text = rec(0)
        txtfields(18).Text = rec(1)
    Else
        txtfields(9).Text = ""
        txtfields(18).Text = ""
    End If

Case 10
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(10).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(10).Text <> "") Then
        txtfields(10).Text = rec(0)
        txtfields(19).Text = rec(1)
    Else
        txtfields(10).Text = ""
        txtfields(19).Text = ""
    End If

Case 11
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(11).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(11).Text <> "") Then
        txtfields(11).Text = rec(0)
        txtfields(20).Text = rec(1)
    Else
        txtfields(11).Text = ""
        txtfields(20).Text = ""
    End If

Case 12
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(12).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(12).Text <> "") Then
        txtfields(12).Text = rec(0)
        txtfields(21).Text = rec(1)
    Else
        txtfields(12).Text = ""
        txtfields(21).Text = ""
    End If

Case 13
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(13).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(13).Text <> "") Then
        txtfields(13).Text = rec(0)
        txtfields(22).Text = rec(1)
    Else
        txtfields(13).Text = ""
        txtfields(22).Text = ""
    End If
        
Case 14
    On Error GoTo err
    Set rec = New Recordset
    rec.Open "select * from  fa_glmas where glcode='" & Trim(txtfields(14).Text) & "'", DB, adOpenDynamic, adLockOptimistic
    If (txtfields(14).Text <> "") Then
        txtfields(14).Text = rec(0)
        txtfields(23).Text = rec(1)
    Else
        txtfields(14).Text = ""
        txtfields(23).Text = ""
    End If
End Select
Exit Sub
err:

Exit Sub
txtfields_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_Change of Form Producttype", vbInformation, head
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo txtFields_GotFocus_Error

If Opt = "add" Or Opt = "mod" Then
   Select Case Index
   Case 0
        stbar.Panels(2).Text = "Enter Maximum of 2 Characters"
   Case 1
        stbar.Panels(2).Text = "Enter Maximum of 45 Characters"
   Case 2, 3, 4
        stbar.Panels(2).Text = "Enter Maximum 3 Numbers with 2 Decimals "
   Case 11
        stbar.Panels(2).Text = "Enter Maximum 5 Numbers with 3 Decimals "
   Case 7
        stbar.Panels(2).Text = "Enter Maximum of 14 Characters"
   End Select
End If

Select Case Index

Case 6
    If Opt = "add" Or Opt = "mod" Then
       If Record_Exists("fa_glmas") = False Then Exit Sub
       Screen.MousePointer = 11
       FLG = "s"
       SSTab1.Visible = False
       Frame3.Visible = True
       listlb.Caption = "General Ledger Listing"
       Ksldesc1.conn = connectstring
       Ksldesc1.table = "fa_glmas"
       Ksldesc1.listfield1 = "glcode"
       Ksldesc1.listfield2 = "glhead"
       Ksldesc1.SetFocus
       stbar.Panels(2).Text = "Select General Ledger from the List"
    End If
    
Case 7
    If Opt = "add" Or Opt = "mod" Then
       If Record_Exists("fa_glmas") = False Then Exit Sub
       Screen.MousePointer = 11
       FLG = "se"
       SSTab1.Visible = False
       Frame3.Visible = True
       listlb.Caption = "General Ledger Listing"
       Ksldesc1.conn = connectstring
       Ksldesc1.table = "fa_glmas"
       Ksldesc1.listfield1 = "glcode"
       Ksldesc1.listfield2 = "glhead"
       Ksldesc1.SetFocus
       stbar.Panels(2).Text = "Select General Ledger from the List"
    End If

Case 8
    If Opt = "add" Or Opt = "mod" Then
       If Record_Exists("fa_glmas") = False Then Exit Sub
       Screen.MousePointer = 11
       FLG = "e"
       SSTab1.Visible = False
       Frame3.Visible = True
       listlb.Caption = "General Ledger Listing"
       Ksldesc1.conn = connectstring
       Ksldesc1.table = "fa_glmas"
       Ksldesc1.listfield1 = "glcode"
       Ksldesc1.listfield2 = "glhead"
       Ksldesc1.SetFocus
       stbar.Panels(2).Text = "Select General Ledger from the List"
    End If

Case 9
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
      Screen.MousePointer = 11
      FLG = "n"
      SSTab1.Visible = False
      Frame3.Visible = True
      listlb.Caption = "General Ledger Listing"
      Ksldesc1.conn = connectstring
      Ksldesc1.table = "fa_glmas"
      Ksldesc1.listfield1 = "glcode"
      Ksldesc1.listfield2 = "glhead"
      Ksldesc1.SetFocus
      stbar.Panels(2).Text = "Select General Ledger from the List"
   End If

Case 10
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
         Screen.MousePointer = 11
         FLG = "t"
         SSTab1.Visible = False
         Frame3.Visible = True
         listlb.Caption = "General Ledger Listing"
         Ksldesc1.conn = connectstring
         Ksldesc1.table = "fa_glmas"
         Ksldesc1.listfield1 = "glcode"
         Ksldesc1.listfield2 = "glhead"
         Ksldesc1.SetFocus
         stbar.Panels(2).Text = "Select General Ledger from the List"
   End If

Case 11
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
      Screen.MousePointer = 11
      FLG = "el"
      SSTab1.Visible = False
      Frame3.Visible = True
      listlb.Caption = "General Ledger Listing"
      Ksldesc1.conn = connectstring
      Ksldesc1.table = "fa_glmas"
       
      Ksldesc1.listfield1 = "glcode"
      Ksldesc1.listfield2 = "glhead"
      Ksldesc1.SetFocus
      stbar.Panels(2).Text = "Select General Ledger from the List"
   End If

Case 12
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
      Screen.MousePointer = 11
      FLG = "tw"
      SSTab1.Visible = False
      Frame3.Visible = True
      listlb.Caption = "General Ledger Listing"
      Ksldesc1.conn = connectstring
      Ksldesc1.table = "fa_glmas"
        
      Ksldesc1.listfield1 = "glcode"
      Ksldesc1.listfield2 = "glhead"
      Ksldesc1.SetFocus
      stbar.Panels(2).Text = "Select General Ledger from the List"
   End If

Case 13
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
      Screen.MousePointer = 11
      FLG = "th"
      SSTab1.Visible = False
      Frame3.Visible = True
      listlb.Caption = "General Ledger Listing"
      Ksldesc1.conn = connectstring
      Ksldesc1.table = "fa_glmas"
       
      Ksldesc1.listfield1 = "glcode"
      Ksldesc1.listfield2 = "glhead"
      Ksldesc1.SetFocus
      stbar.Panels(2).Text = "Select General Ledger from the List"
   End If

Case 14
   If Opt = "add" Or Opt = "mod" Then
      If Record_Exists("fa_glmas") = False Then Exit Sub
      Screen.MousePointer = 11
      FLG = "f"
      SSTab1.Visible = False
      Frame3.Visible = True
      listlb.Caption = "General Ledger Listing"
      Ksldesc1.conn = connectstring
      Ksldesc1.table = "fa_glmas"
        
      Ksldesc1.listfield1 = "glcode"
      Ksldesc1.listfield2 = "glhead"
      Ksldesc1.SetFocus
      stbar.Panels(2).Text = "Select General Ledger from the List"
   End If
End Select
Screen.MousePointer = 0

Exit Sub
txtFields_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtFields_GotFocus of Form Producttype", vbInformation, head
End Sub

Private Sub txtfields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
   On Error GoTo txtfields_KeyDown_Error

    If KeyCode = vbKeyAdd And Shift = 2 Then
        Call BUTTON_Click(0)
    ElseIf KeyCode = vbKeyM And Shift = 2 Then
        Call BUTTON_Click(1)
    ElseIf KeyCode = vbKeySubtract And Shift = 2 Then
        Call BUTTON_Click(2)
    ElseIf KeyCode = vbKeyL And Shift = 2 Then
        Call BUTTON_Click(3)
    ElseIf KeyCode = vbKeyR And Shift = 2 Then
        Call BUTTON_Click(4)
    ElseIf KeyCode = vbKeyF And Shift = 2 Then
        Call BUTTON_Click(5)
    ElseIf KeyCode = vbKeyN And Shift = 2 Then
        Call BUTTON_Click(6)
    ElseIf KeyCode = vbKeyO And Shift = 2 Then
        Call BUTTON_Click(7)
     ElseIf KeyCode = vbKeyE And Shift = 2 Then
        Call BUTTON_Click(8)
    ElseIf KeyCode = vbKeyS And Shift = 2 Then
        Call BUTTON_Click(9)
    ElseIf KeyCode = vbKeyZ And Shift = 2 Then
        Call BUTTON_Click(10)
    ElseIf KeyCode = vbKeyQ And Shift = 2 Then
        Call BUTTON_Click(11)
    End If

   On Error GoTo 0
   Exit Sub

txtfields_KeyDown_Error:

    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyDown of Form Producttype", vbInformation, head

End Sub

Private Sub TXTFIELDS_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo TXTFIELDS_KeyPress_Error

Select Case Index
Case 0
 ToAlphanum txtfields(Index), 2, KeyAscii
 ToUpCase txtfields, KeyAscii, 2
 Case 1
 'ToAlphaNumber txtfields(Index), 45, KeyAscii
 ToUpCase txtfields, KeyAscii, 45
 Case 2
 Call ToNum(txtfields(Index), 3, KeyAscii)
 Case 3
 Call ToNum(txtfields(Index), 3, KeyAscii)
 Case 4
 Call ToNum(txtfields(Index), 3, KeyAscii)
 
 Case 6, 7, 8, 9, 10, 11, 12, 13, 14
 ToAlpha txtfields(Index), 6, KeyAscii
 ToUpCase txtfields, KeyAscii, 6
 
 End Select

Exit Sub
TXTFIELDS_KeyPress_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_KeyPress of Form Producttype", vbInformation, head
End Sub

Public Sub QUERY_MODE()
On Error GoTo query_mode_Error

If Opt = "del" Then
   Set adoPrimaryRS = New Recordset
   adoPrimaryRS.Open "select PRODUCT_TYPE,DESCRIPTION,PRODUCT_CAT,BED_PER,AED_PER,CESS_PER,NOTIFY_CODE,BLENDED,TAX_AC_L,TAX_AC_IS,SALE_AC_L,SALE_AC_IS,SALE_AC_EX,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS,EDUCESS_PER,HSCESS_PER,ECONTCS_PER,HSONTCS_PER,TCS_PER from ig_producttype where product_type = '" & Trim(LookUp.Fields(0)) & "'", DB, adOpenStatic, adLockOptimistic
   Call bindcontls
   Call disablcontls
   Call adddelmod(BUTTON)
   BUTTON(9).SetFocus
   Exit Sub
End If
If Opt = "mod" Then
   Set adoPrimaryRS = New Recordset
   adoPrimaryRS.Open "select PRODUCT_TYPE,DESCRIPTION,entdate,user_id,PRODUCT_CAT,BED_PER,AED_PER,CESS_PER,NOTIFY_CODE,BLENDED,TAX_AC_L,TAX_AC_IS,SALE_AC_L,SALE_AC_IS,SALE_AC_EX,BED_AC_L,BED_AC_IS,AED_AC_L,AED_AC_IS,EDUCESS_PER,HSCESS_PER,ECONTCS_PER,HSONTCS_PER,TCS_PER from ig_producttype where product_type = '" & LookUp.Fields(0) & "'", DB, adOpenStatic, adLockOptimistic
   Call bindcontls
   Call ENABLCONTLS
   Call adddelmod(BUTTON)
   Exit Sub
End If
If Opt = "qry" Or Opt = " " Then
   Set adoPrimaryRS = New Recordset
   adoPrimaryRS.Open "select a.PRODUCT_TYPE,a.DESCRIPTION,a.PRODUCT_CAT,a.BED_PER,a.AED_PER,a.CESS_PER,a.NOTIFY_CODE,a.BLENDED,a.TAX_AC_L,a.TAX_AC_IS,a.SALE_AC_L,a.SALE_AC_IS,a.SALE_AC_EX,a.BED_AC_L,a.BED_AC_IS,a.AED_AC_L,a.AED_AC_IS,A.EDUCESS_PER,A.HSCESS_PER,ECONTCS_PER,HSONTCS_PER,TCS_PER from ig_producttype a order by product_type", DB, adOpenStatic, adLockOptimistic
   Call bindcontls
   If adoPrimaryRS.RecordCount > 0 Then
      If adoPrimaryRS("tax_ac_l") = "" Then
         txtfields(15).Text = ""
      End If
   End If
   Call disablcontls
   
   desc.Caption = "Query"
   If adoPrimaryRS.RecordCount > 0 Then
   Call NEWFORM(BUTTON, GSNO)
   Else
''   Call norecfound(BUTTON, 78)
   End If
   Frame1.Enabled = False
   Frame2.Enabled = False
End If
   
Screen.MousePointer = 0
Exit Sub

Exit Sub
query_mode_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure query_mode of Form Producttype", vbInformation, head
End Sub

Private Sub txtfields_LostFocus(Index As Integer)
On Error GoTo txtfields_LostFocus_Error

Select Case Index
Case 5
    If Opt = "add" Or Opt = "mod" Then
       If Record_Exists("ig_notify") = False Then Exit Sub
       Screen.MousePointer = 11
       stbar.Panels(2).Text = "Select a Notify Code"
       Set Rs = New Recordset
       Rs.Open "select * from ig_notify where notify_code='" & txtfields(5).Text & "'", DB
       If Rs.RecordCount = 0 Then
       LookUp.clear = True
       LookUp.query = "Select Notify_code,Description from ig_notify"
       LookUp.Caption = "Notify Listing"
       LookUp.ALIGN = "1500,2500"
       LookUp.DefCol = "Description"
       LookUp.Show vbModal
       If LookUp.Cancel = False Then
            txtfields(5).Text = LookUp.Fields(0)
            txtfields(24).Text = LookUp.Fields(1)
            Exit Sub
       Else
            txtfields(5).Text = ""
            txtfields(24).Text = ""
       End If
       End If
       Exit Sub
    End If
Case 0
If Opt = "add" Then
   Set rec = New Recordset
   rec.Open "SELECT PRODUCT_TYPE from ig_producttype where PRODUCT_TYPE='" & txtfields(0).Text & "' ", DB, adOpenStatic, adLockOptimistic
   If rec.RecordCount > 0 Then
      MsgBox "Product Type is already exists", vbInformation, head
      txtfields(0).Text = ""
      txtfields(0).SetFocus
      Exit Sub
   End If
End If

Case 2
If txtfields(2).Text <> "" And IsNull(txtfields(2).Text) = False Then
   If txtfields(2).Text > 99.99 Then
      MsgBox "Entry must be less than 100", vbInformation, head

      txtfields(2).Text = " "
      txtfields(2).SetFocus
      Exit Sub
   Else
      If txtfields(2).Text = "" Then
         MsgBox "Please Enter AED Percentage", vbInformation, head
         Exit Sub
      Else
         txtfields(3).SetFocus
         Exit Sub
      End If
      Exit Sub
   End If
End If

Case 3
If txtfields(3).Text <> "" And IsNull(txtfields(3).Text) = False Then
   If txtfields(3).Text > 100 Then
      MsgBox "Entry must be less than 100", vbInformation, head
      txtfields(3).Text = " "
      txtfields(3).SetFocus
      Exit Sub
   Else
      If txtfields(3).Text = "" Then
         MsgBox "Please Enter AED Percentage", vbInformation, head
         Exit Sub
      Else
      End If
      Exit Sub
   End If
End If

Case 4
If Trim(txtfields(4).Text) <> "" And IsNull(txtfields(4).Text) = False Then
   If txtfields(4).Text > 99.99 Then
      MsgBox "Entry must be Less than 100", vbInformation, head
      txtfields(4).Text = " "
      txtfields(4).SetFocus
      Exit Sub
   Else
      If txtfields(4).Text = "" Then
         MsgBox "Please Enter CESS Percnetage", vbInformation, head
         Exit Sub
      End If
      Exit Sub
   End If
End If
End Select

Exit Sub
txtfields_LostFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_LostFocus of Form Producttype", vbInformation, head
End Sub

Private Sub txtFields_Validate(Index As Integer, Cancel As Boolean)
On Error GoTo txtFields_Validate_Error

If Opt = "add" Or Opt = "mod" Then
Select Case Index
Case 0
     If txtfields(0).Text = "" Then
        MsgBox "Please Enter Product Type", vbInformation, head
        Cancel = True
     End If
    
Case 1
     If txtfields(1).Text = "" Then
        MsgBox "Please Enter Product name", vbInformation, head
        Cancel = True
     End If

Case 2
     If txtfields(2).Text = "" Then
        MsgBox "Please Enter Bed Percentage", vbInformation, head
        Cancel = True
     End If

Case 3
     If txtfields(3).Text = "" Then
        MsgBox "Please Enter Aed Percentage", vbInformation, head
        Cancel = True
     End If

Case 4
     If txtfields(4).Text = "" Then
        MsgBox "Please Enter Cess Percentage", vbInformation, head
        Cancel = True
     End If
 
End Select
End If

Exit Sub
txtFields_Validate_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure txtfields_Validate of Form Producttype", vbInformation, head
End Sub

Public Sub header(pg As Integer, co As Integer)
On Error GoTo header_Error

'Open "c:\cust.txt" For Output As #a
 Open KALFOLDERDATA & "\cust.TXT" For Output As #a
Print #a,
Print #a, Space(10) + Space(Round((122 - 2 * Len(divname)) / 2)) + Chr(14) + divname + Space(2) + Chr(14) + Space(Round((122 - 2 * Len(divname)) / 2))
Print #a, Space(122)
Str = CStr(pdate) + Space(2)
Print #a, Space(5) + "PRODUCT TYPE LISTING" + Space(79) + Str + "Pg.No :" + Space(1) + CStr(pg)

Exit Sub
header_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure header of Form Producttype", vbInformation, head
End Sub

Private Sub Combo1_GotFocus()
On Error GoTo Combo1_GotFocus_Error

stbar.Panels(2).Text = "Select C,N,S From the Drop Down List"

Exit Sub
Combo1_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo1_GotFocus of Form Producttype", vbInformation, head
End Sub

Private Sub Combo2_GotFocus()
On Error GoTo Combo2_GotFocus_Error

stbar.Panels(2).Text = "Select Y,N From the Drop Down List"
If txtfields(0).Text <> "" And FLG <> "u" And txtfields(1).Text <> "" And txtfields(2).Text <> "" And txtfields(3).Text <> "" And txtfields(4).Text <> "" And txtfields(5).Text <> "" Then

End If

Exit Sub
Combo2_GotFocus_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Combo2_GotFocus of Form Producttype", vbInformation, head
End Sub

Public Function Record_Exists1(tname As String) As Boolean
On Error Resume Next
'Set cn2 = New Connection
'cn2.Open connectstring
Set Rs = New Recordset
Rs.Open "select count(*) from " & tname & "", DB
If Rs(0) = 0 Then
   Screen.MousePointer = 0
   Opt = ""
   Record_Exists1 = False
   Exit Function
End If
Record_Exists1 = True
End Function
Sub MODLOOKUP()
On Error GoTo MODLOOKUP_Error
    

    LookUp.clear = True
    LookUp.query = "SELECT Product_Type""Type"",Description  FROM ig_producttype"
    LookUp.DefCol = "Description"
    LookUp.ALIGN = "1500,4000"
    LookUp.Caption = "PRODUCT LISTING"
    
    LookUp.Show vbModal
    If LookUp.Cancel = False Then
        txtfields(0).Text = LookUp.Fields(0)
        txtfields(1).Text = LookUp.Fields(1)
        Call QUERY_MODE
    Else
        Call BUTTON_Click(10)
            'BUTTON(0).SetFocus
    End If

Exit Sub
MODLOOKUP_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure MODLOOKUP of Form WHMaster", vbInformation, head
End Sub

